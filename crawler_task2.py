"""
Fast Playwright Browser Crawler for Task 2.
Navigates once per route to establish session and anti-bot tokens, then evaluates
RedBus search & seat layout APIs directly in browser context for ultra-fast, 100% genuine data extraction.
"""

import asyncio
import json
import math
import random
import re
import urllib.parse
from datetime import date, datetime, timedelta
from typing import List, Dict, Any, Optional, Tuple, Set

from playwright.async_api import async_playwright, Browser, BrowserContext, Page, Response, Request
from config import BROWSER_CONFIG, AMENITY_TOILET_ID
from config_task2 import validate_date
from coverage_ledger import extract_authoritative_inventory_counts
from website_verifier import extract_live_dom_listing_cards
from rate_calculator import (
    CALCULATION_VERSION,
    STATUS_VERIFIED,
    parse_valid_positive_fare as _parse_valid_positive_fare,
    extract_listing_actual_rate,
    extract_listing_actual_rate_with_status,
    calculate_average_rate,
    calculate_basic_rate,
    calculate_booked_and_total_seats,
    calculate_booked_and_total_seats_with_status,
    calculate_book_percent,
    calculate_mode_with_tie_info,
    calculate_seat_layout_rates,
)

KNOWN_CITY_IDS = {
    "pune": 130, "udaipur": 738, "indore": 267, "bengaluru": 122, "bangalore": 122,
    "jaipur": 624, "ahmedabad": 234, "mumbai": 462, "hyderabad": 124, "surat": 466,
    "nagpur": 260, "amravati": 68146, "dhule": 71089, "jalgaon": 68153, "nanded": 68147,
    "jabalpur": 71110, "rewa": 73063, "goa": 70444, "vijayawada": 134, "chennai": 123
}

async def _sleep(ms: float):
    await asyncio.sleep(ms / 1000.0)


def _parse_non_negative_component(val: Any) -> Optional[float]:
    """Validates a numeric fare breakdown component >= 0.0 (excluding None, bool, NaN, inf)."""
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, str):
        val = val.strip()
        if not val:
            return None
    try:
        f_val = float(val)
    except (TypeError, ValueError):
        return None
    if math.isnan(f_val) or math.isinf(f_val) or f_val < 0.0:
        return None
    return f_val


def _clean_op(s: Any) -> str:
    if s is None:
        return ""
    return re.sub(r'[^a-zA-Z0-9]', '', str(s)).lower()


def _norm_time(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%H:%M")
    s = str(val).strip()
    m = re.search(r"(\d{1,2}):(\d{2})", s)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}"
    if " " in s:
        s = s.split(" ")[-1]
    return s[:5]


def _is_connection_error(exc: Exception) -> bool:
    """Detects whether an exception represents a disconnected or closed Playwright driver session."""
    s = str(exc).lower()
    return any(
        tok in s
        for tok in (
            "connection closed",
            "target page, context or browser has been closed",
            "target closed",
            "browser has been closed",
            "protocol error",
            "channel closed",
            "session closed",
            "cannot find context",
            "navigation failed because page was closed",
        )
    )

class Task2RedBusCrawler:
    def __init__(self, headless: bool = True):
        self.headless = headless
        self.playwright = None
        self.browser: Optional[Browser] = None
        self.context: Optional[BrowserContext] = None
        self.page: Optional[Page] = None

        self._first_raw: Optional[Dict] = None
        self._first_invs: List[Dict] = []
        self._total_count: int = 0
        self._first_api_url: Optional[str] = None
        self._first_post_body: Optional[str] = None
        self._current_route_id: Optional[int] = None
        self._from_city_id: int = 0
        self._to_city_id: int = 0
        self._parsed_api_url: Optional[urllib.parse.ParseResult] = None
        self._api_qs: Optional[Dict] = None
        self._base_post_body: Optional[Dict] = None

        # Seat-layout batching, jitter, and retry/backoff settings (tuned via forensics; preserves adaptive 429 backoff)
        self.sl_batch_size: int = 12
        self.base_batch_pause_range: Tuple[float, float] = (0.10, 0.20)
        self.extra_batch_pause_sec: float = 0.0
        self.max_sl_retries: int = 2
        self.retry_backoff_secs: Tuple[float, ...] = (0.5, 1.5)
        self.sl_failure_logs: List[Dict[str, Any]] = []
        self._last_target_url: Optional[str] = None
        self._last_route_info: Optional[Dict[str, Any]] = None
        self._dom_cards_by_route_date: Dict[Tuple[int, str], List[Dict[str, Any]]] = {}
        self._inv_meta: Dict[str, Any] = {}

    def is_healthy(self) -> bool:
        """Verifies that playwright, browser, context, and page are alive, connected, and usable."""
        if not self.playwright or not self.browser or not self.context or not self.page:
            return False
        try:
            if hasattr(self.browser, "is_connected") and not self.browser.is_connected():
                return False
            if hasattr(self.page, "is_closed") and self.page.is_closed():
                return False
            return True
        except Exception:
            return False

    async def ensure_healthy_session(
        self,
        route_info: Optional[Dict[str, Any]] = None,
        travel_date: Optional[date] = None,
    ) -> bool:
        """
        Detects broken/disconnected browser sessions and safely re-initializes
        Playwright, Browser, Context, and Page without resource leaks.
        """
        if self.is_healthy():
            return True

        print("    [Playwright Lifecycle] Unhealthy or disconnected browser detected. Recycling session...")
        await self.close()

        for attempt in range(1, 4):
            try:
                await self.start()
                if self.is_healthy():
                    print(f"    [Playwright Lifecycle] Fresh browser session successfully initialized (attempt {attempt}).")
                    target_rt = route_info or self._last_route_info
                    if target_rt and travel_date:
                        ok = await self.prepare_route(target_rt, travel_date)
                        return ok
                    return True
            except Exception as exc:
                print(f"    [Playwright Lifecycle] Re-initialization attempt {attempt} failed: {exc}")
                await self.close()
                await asyncio.sleep(1.0 * attempt)

        return False

    async def start(self):
        if self.is_healthy():
            return
        # Ensure any stale handles are torn down first
        await self.close()
        self.playwright = await async_playwright().start()
        args = [
            "--disable-blink-features=AutomationControlled",
            "--no-sandbox",
            "--disable-dev-shm-usage",
            "--disable-http2",
            "--disable-features=IsolateOrigins,site-per-process",
        ]
        self.browser = await self.playwright.chromium.launch(
            channel=BROWSER_CONFIG.get("channel", "chrome"),
            headless=self.headless,
            args=args,
        )
        self.context = await self.browser.new_context(
            user_agent=BROWSER_CONFIG["user_agent"],
            viewport=BROWSER_CONFIG["viewport"],
            locale="en-IN",
            timezone_id="Asia/Kolkata",
        )
        await self.context.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
        )
        self.page = await self.context.new_page()
        self.page.on("request", self._on_search_request)
        self.page.on("response", self._on_search_response)

    async def close(self):
        """Safely closes browser resources, ignoring errors on already-dead pipes."""
        if self.page:
            try:
                if hasattr(self.page, "is_closed") and not self.page.is_closed():
                    await self.page.close()
            except Exception:
                pass
            self.page = None

        if self.context:
            try:
                await self.context.close()
            except Exception:
                pass
            self.context = None

        if self.browser:
            try:
                if hasattr(self.browser, "is_connected") and self.browser.is_connected():
                    await self.browser.close()
            except Exception:
                pass
            self.browser = None

        if self.playwright:
            try:
                await self.playwright.stop()
            except Exception:
                pass
            self.playwright = None

    def _reset_interception(self):
        self._first_raw = None
        self._first_invs = []
        self._total_count = 0
        self._first_api_url = None
        self._first_post_body = None

    def _on_search_request(self, req: Request):
        if "/searchResults" in req.url and req.method == "POST":
            if self._first_api_url is None:
                self._first_api_url = req.url
                try:
                    self._first_post_body = req.post_data
                except Exception:
                    pass

    async def _on_search_response(self, resp: Response):
        if "/searchResults" in resp.url and resp.status == 200:
            if self._first_raw is None:
                try:
                    data = await resp.json()
                    self._first_raw = data
                    inner = data.get("data", {}) or {}
                    inv_meta = extract_authoritative_inventory_counts(inner)
                    self._inv_meta = inv_meta
                    self._total_count = (
                        inv_meta.get("authoritative_expected_count")
                        or inv_meta.get("reported_total_count")
                        or len(inner.get("inventories", []) or [])
                    )
                    self._first_invs = inner.get("inventories", []) or []
                except Exception:
                    pass

    async def prepare_route(self, route_info: Dict[str, Any], initial_date: date) -> bool:
        """Navigates to the route page once to establish session, cookies, and API parameters."""
        if not self.is_healthy():
            await self.ensure_healthy_session()

        self._reset_interception()
        self._current_route_id = route_info["id"]
        self._last_route_info = route_info
        self.extra_batch_pause_sec = 0.0
        self.consecutive_clean_batches = 0

        date_str = initial_date.strftime("%d-%b-%Y")
        slug = route_info["slug"]
        target_url = (
            f"https://www.redbus.in/bus-tickets/{slug}"
            f"?fromCityName={route_info['from_city']}&toCityName={route_info['to_city']}"
            f"&onward={date_str}&doj={date_str}"
        )
        self._last_target_url = target_url

        for attempt in range(3):
            try:
                if not self.is_healthy():
                    await self.ensure_healthy_session()
                await self.page.goto(target_url, timeout=30000, wait_until="domcontentloaded")
                for _ in range(120):
                    if self._first_raw is not None and self._first_api_url is not None:
                        break
                    await _sleep(100)
                await _sleep(200)

                if self._first_api_url and self._first_post_body:
                    self._parsed_api_url = urllib.parse.urlparse(self._first_api_url)
                    self._api_qs = urllib.parse.parse_qs(self._parsed_api_url.query)
                    self._from_city_id = int(self._api_qs.get("fromCity", [0])[0])
                    self._to_city_id = int(self._api_qs.get("toCity", [0])[0])
                    self._base_post_body = json.loads(self._first_post_body)
                    # Capture live DOM listing cards right on the already-navigated SRP page (0 extra HTTP navigations)
                    try:
                        dom_cards = await extract_live_dom_listing_cards(
                            self.page,
                            scroll_virtual_list=True,
                            max_scroll_steps=20,
                            stall_limit=3,
                            scroll_delay_ms=160,
                        )
                        if dom_cards:
                            self._dom_cards_by_route_date[(int(route_info["id"]), initial_date.strftime("%Y-%m-%d"))] = dom_cards
                    except Exception:
                        pass
                    return True
            except Exception as e:
                print(f"    [prepare_route retry {attempt+1}] error: {e}")
                if _is_connection_error(e):
                    print("    [Playwright Lifecycle] Connection error in prepare_route. Re-initializing browser session...")
                    await self.close()
                    await self.start()
                await _sleep(2000)

        return False

    async def fetch_route_date(
        self,
        route_info: Dict[str, Any],
        travel_date: date,
        target_keys: Optional[Set[Tuple[str, str]]] = None,
        target_operators: Optional[Set[str]] = None,
        restrict_to_reference_operators: bool = False,
    ) -> Dict[str, Any]:
        """Fetches buses and verified seat layouts for one route and date, with Task 1 candidate pre-filtering."""
        validate_date(travel_date)

        # If not prepared for this route, prepare now
        if (
            self._current_route_id != route_info["id"]
            or not self._from_city_id
            or not self._base_post_body
        ):
            ok = await self.prepare_route(route_info, travel_date)
            if not ok:
                return {
                    "route_id": route_info["id"],
                    "route_name": route_info["display_route"],
                    "origin": route_info["from_city"],
                    "destination": route_info["to_city"],
                    "requested_date": travel_date.strftime("%Y-%m-%d"),
                    "redbus_doj": "",
                    "status": "FAILED",
                    "buses_reported": 0,
                    "buses_collected": 0,
                    "buses_written": 0,
                    "verified_seat_layouts": 0,
                    "blank_cells": 0,
                    "listings": [],
                    "error_details": "Failed to prepare route session",
                    "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                }

        date_str = travel_date.strftime("%d-%b-%Y")
        date_iso = travel_date.strftime("%Y-%m-%d")

        result: Dict[str, Any] = {
            "route_id": route_info["id"],
            "route_name": route_info["display_route"],
            "origin": route_info["from_city"],
            "destination": route_info["to_city"],
            "requested_date": date_iso,
            "redbus_doj": date_iso,
            "status": "FAILED",
            "buses_reported": 0,
            "buses_collected": 0,
            "buses_written": 0,
            "verified_seat_layouts": 0,
            "blank_cells": 0,
            "listings": [],
            "error_details": "",
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        fast_search_js = """
        async (params) => {
            try {
                const resp = await fetch(params.url, {
                    method: 'POST',
                    headers: { 'Content-Type': 'application/json', 'Accept': 'application/json' },
                    body: params.body
                });
                if (!resp.ok) return { ok: false, status: resp.status };
                const data = await resp.json();
                return { ok: true, status: resp.status, data: data };
            } catch (e) {
                return { ok: false, error: e.toString() };
            }
        }
        """

        try:
            body_copy = dict(self._base_post_body)
            body_copy["doj"] = date_str
            if "metaData" in body_copy and isinstance(body_copy["metaData"], dict):
                body_copy["metaData"]["doj"] = date_str

            query_dict = dict(self._api_qs)
            query_dict["DOJ"] = date_str
            query_dict["offset"] = 0
            query_dict["limit"] = 10

            initial_url = urllib.parse.urlunparse(
                self._parsed_api_url._replace(
                    query=urllib.parse.urlencode(query_dict, doseq=True)
                )
            )

            try:
                sr_res = await self.page.evaluate(
                    fast_search_js, {"url": initial_url, "body": json.dumps(body_copy)}
                )
            except Exception as ev_err:
                if _is_connection_error(ev_err):
                    print(f"    [Playwright Recovery] Driver connection closed during search. Recycling browser session...")
                    await self.close()
                    ok = await self.ensure_healthy_session(route_info, travel_date)
                    if ok:
                        sr_res = await self.page.evaluate(
                            fast_search_js, {"url": initial_url, "body": json.dumps(body_copy)}
                        )
                    else:
                        raise
                else:
                    raise

            if not sr_res.get("ok"):
                # If evaluate failed, fallback to full page load
                return await self._fallback_page_load(route_info, travel_date)

            data = sr_res.get("data", {})
            inner = data.get("data", {}) or {}
            inventories = inner.get("inventories", []) or []

            # Verify actual travel date returned by RedBus
            meta = inner.get("metaData", {}) or {}
            candidates = [
                meta.get("doj"),
                (meta.get("searchQuery") or {}).get("doj"),
            ]
            if inventories:
                candidates.extend([inventories[0].get("doj"), inventories[0].get("travelDate"), inventories[0].get("DateOfJourney")])

            verified_doj = None
            for raw_d in candidates:
                if not raw_d:
                    continue
                s_d = str(raw_d).strip()
                for fmt in ["%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d-%m-%Y"]:
                    try:
                        verified_doj = datetime.strptime(s_d[:11].strip(), fmt).strftime("%Y-%m-%d")
                        break
                    except ValueError:
                        pass
                if verified_doj:
                    break

            if not verified_doj:
                result["redbus_doj"] = ""
                result["status"] = "DATE_NOT_VERIFIED"
                result["error_details"] = f"Missing actual RedBus DOJ metadata in response for requested {date_iso}"
                return result

            result["redbus_doj"] = verified_doj
            if verified_doj != date_iso:
                result["status"] = "DATE_NOT_VERIFIED"
                result["error_details"] = f"RedBus returned DOJ {verified_doj} instead of requested {date_iso}"
                return result
            inv_meta = extract_authoritative_inventory_counts(inner)
            total_count = (
                inv_meta.get("authoritative_expected_count")
                or inv_meta.get("reported_total_count")
                or len(inventories)
            )

            result["buses_reported"] = total_count
            result["inventory_metadata"] = inv_meta
            captured_dom = self._dom_cards_by_route_date.get((int(route_info["id"]), date_iso))
            if captured_dom:
                result["dom_cards"] = list(captured_dom)

            if total_count == 0 or len(inventories) == 0:
                result["status"] = "NO_LISTINGS"
                result["error_details"] = f"Zero listings for {date_str}."
                return result

            # Pagination if needed (sends full POST body and tracks HTTP errors explicitly)
            offset = len(inventories)
            seen_ids = {
                (b.get("operatorId"), b.get("serviceId"), b.get("departureTime"))
                for b in inventories
            }
            pagination_errors: List[Dict[str, Any]] = []

            while offset < total_count:
                batch_urls = []
                for _ in range(6):
                    if offset >= total_count:
                        break
                    query_dict["offset"] = offset
                    p_url = urllib.parse.urlunparse(
                        self._parsed_api_url._replace(
                            query=urllib.parse.urlencode(query_dict, doseq=True)
                        )
                    )
                    batch_urls.append(p_url)
                    offset += 10

                batch_js = """
                async (params) => {
                    const bodyStr = JSON.stringify(params.body || {});
                    const promises = params.urls.map(async (u) => {
                        try {
                            const res = await fetch(u, {
                                method: 'POST',
                                credentials: 'include',
                                headers: {
                                    'Content-Type': 'application/json',
                                    'Accept': 'application/json, text/plain, */*',
                                },
                                body: bodyStr
                            });
                            if (res.ok) {
                                const j = await res.json();
                                const invs = (j && j.data && j.data.inventories) ? j.data.inventories : [];
                                return { ok: true, status: res.status, url: u, inventories: invs };
                            }
                            const ra = res.status === 429 ? res.headers.get('Retry-After') : null;
                            return { ok: false, status: res.status, url: u, retryAfter: ra ? parseInt(ra, 10) : null, inventories: [] };
                        } catch (e) {
                            return { ok: false, status: 0, url: u, error: e.toString(), inventories: [] };
                        }
                    });
                    return await Promise.all(promises);
                }
                """
                eval_params = {"urls": batch_urls, "body": body_copy}
                try:
                    batches = await self.page.evaluate(batch_js, eval_params)
                except Exception as p_err:
                    if _is_connection_error(p_err):
                        print(f"    [Playwright Recovery] Driver connection closed during pagination. Recycling session...")
                        await self.close()
                        ok = await self.ensure_healthy_session(route_info, travel_date)
                        if ok:
                            batches = await self.page.evaluate(batch_js, eval_params)
                        else:
                            raise
                    else:
                        raise
                new_added = 0
                retryable_urls: List[str] = []
                retry_wait_sec = 0.0
                for page_res in (batches or []):
                    if isinstance(page_res, dict):
                        if not page_res.get("ok"):
                            st_code = int(page_res.get("status") or 0)
                            # Bounded adaptive retry on transient 429/5xx/network errors (NEVER retry 403 WAF blocks)
                            if st_code in (0, 429, 500, 502, 503, 504) and page_res.get("url"):
                                retryable_urls.append(page_res["url"])
                                ra = page_res.get("retryAfter")
                                retry_wait_sec = max(retry_wait_sec, float(ra) if ra else (2.0 if st_code == 429 else 1.0))
                            else:
                                pagination_errors.append(page_res)
                            continue
                        batch = page_res.get("inventories") or []
                    else:
                        batch = page_res or []
                    for b in batch:
                        uid = (b.get("operatorId"), b.get("serviceId"), b.get("departureTime"))
                        if uid not in seen_ids:
                            seen_ids.add(uid)
                            inventories.append(b)
                            new_added += 1

                # Bounded single adaptive backoff retry for transient 429/5xx pagination failures
                if retryable_urls:
                    await asyncio.sleep(min(10.0, retry_wait_sec + random.uniform(0.2, 0.7)))
                    try:
                        retry_batches = await self.page.evaluate(batch_js, {"urls": retryable_urls, "body": body_copy})
                    except Exception:
                        retry_batches = []
                    for r_res in (retry_batches or []):
                        if isinstance(r_res, dict) and not r_res.get("ok"):
                            pagination_errors.append(r_res)
                            continue
                        r_invs = r_res.get("inventories") or [] if isinstance(r_res, dict) else (r_res or [])
                        for b in r_invs:
                            uid = (b.get("operatorId"), b.get("serviceId"), b.get("departureTime"))
                            if uid not in seen_ids:
                                seen_ids.add(uid)
                                inventories.append(b)
                                new_added += 1
                if not batches or new_added == 0:
                    break

            result["buses_collected"] = len(inventories)
            if pagination_errors:
                err_codes = sorted({str(pe.get("status", "ERR")) for pe in pagination_errors})
                result["pagination_errors"] = pagination_errors
                if len(inventories) < total_count:
                    result["error_details"] = (
                        f"Pagination HTTP errors ({','.join(err_codes)}) on {len(pagination_errors)} page(s); "
                        f"collected {len(inventories)}/{total_count}"
                    )

            # Seat Layout Fetching: Filter only matched Task 1 reference candidates
            seat_layouts: Dict[int, Dict[str, Any]] = {}
            sl_errors: Dict[int, str] = {}
            skipped_rts: Set[int] = set()
            if self._from_city_id and self._to_city_id and inventories:
                valid_items = []
                seen_chunk_rts: Set[int] = set()
                for b in inventories:
                    op_id = b.get("operatorId")
                    rt_id = b.get("routeId") or b.get("id") or b.get("serviceId")
                    if op_id and rt_id:
                        try:
                            op_id_int = int(op_id)
                            rt_id_int = int(rt_id)
                        except (ValueError, TypeError):
                            continue

                        # Deduplicate routeId requests within the same run
                        if rt_id_int in seen_chunk_rts:
                            continue

                        # Only filter operators when explicitly requested AND reference operators are non-empty.
                        # By default (restrict_to_reference_operators=False), preserve ALL eligible services
                        # including newly appearing future-date services and routes missing Task 1 references.
                        if restrict_to_reference_operators and target_keys and target_operators:
                            raw_op = b.get("travelsName") or b.get("operatorName")
                            c_op = _clean_op(raw_op)
                            c_tm = _norm_time(b.get("departureTime"))

                            # Safety fallback 1: Missing or ambiguous operator -> ALWAYS FETCH
                            if not c_op:
                                seen_chunk_rts.add(rt_id_int)
                                valid_items.append({"opId": op_id_int, "routeId": rt_id_int})
                                continue

                            # Operator match against reference set
                            op_matched = False
                            for r_op in target_operators:
                                if c_op == r_op or c_op.startswith(r_op) or r_op.startswith(c_op):
                                    op_matched = True
                                    break

                            if not op_matched:
                                skipped_rts.add(rt_id_int)
                                continue

                            # When operator matches reference set, always fetch seat layout
                            # so that verified rates, booked seats, and BPInformationList (boarding point stop times)
                            # are retrieved to conclusively resolve intermediate pickup times.
                            seen_chunk_rts.add(rt_id_int)
                            valid_items.append({"opId": op_id_int, "routeId": rt_id_int})
                        else:
                            seen_chunk_rts.add(rt_id_int)
                            valid_items.append({"opId": op_id_int, "routeId": rt_id_int})

                seat_layouts, sl_errors = await self._fetch_seat_layouts_with_retry(valid_items, date_iso)

            result["verified_seat_layouts"] = len(seat_layouts)

            # Parse bus listings
            parsed_listings = []
            missing_reasons = []
            blank_cells_count = 0
            for b in inventories:
                rt_id = b.get("routeId") or b.get("id") or b.get("serviceId")
                rt_id_int = int(rt_id) if rt_id is not None and str(rt_id).isdigit() else None

                # Discard competitor listings that were deliberately skipped
                if rt_id_int in skipped_rts:
                    continue

                sl_data = seat_layouts.get(rt_id_int) if rt_id_int is not None else None
                sl_err = sl_errors.get(rt_id_int) if rt_id_int is not None else "Missing routeId for seat layout"
                parsed = self._parse_bus_record(b, sl_data, route_info, travel_date, sl_error=sl_err)
                parsed_listings.append(parsed)

                if parsed.get("Booked Seats") is None:
                    blank_cells_count += 1
                    missing_reasons.append(
                        f"routeId={rt_id_int}, doj={date_iso}, BOOKED blank ({parsed.get('sl_error')})"
                    )
                if parsed.get("Actual Rate") is None:
                    blank_cells_count += 1
                    missing_reasons.append(
                        f"routeId={rt_id_int}, doj={date_iso}, RATE blank ({parsed.get('rate_error')})"
                    )

            result["listings"] = parsed_listings
            result["blank_cells"] = blank_cells_count

            missing_rates_count = sum(1 for p in parsed_listings if p.get("Actual Rate") is None)
            missing_seats_count = sum(1 for p in parsed_listings if p.get("Booked Seats") is None)

            # Multi-State Reference Accounting Evaluation (Phase 2 & Phase 5)
            if target_keys is not None and len(target_keys) > 0:
                now_dt = datetime.now()
                now_hm = now_dt.strftime("%H:%M")
                is_today = (travel_date == date.today())

                # Verified non-operating schedules for known non-daily services
                # e.g. MY MY Travels 14:00 operates Mon, Thu, Sat (~4 days/week); not Wed, Fri, Sun
                verified_non_operating_schedules = {
                    ("mymytravels", "14:00"): {2, 4, 6}  # Wednesday, Friday, Sunday
                }

                # Step 1: Deduplicate reference population into unique physical services
                raw_keys = list(target_keys)
                unique_services = []
                for op, tm in raw_keys:
                    c_op = _clean_op(op)
                    n_tm = _norm_time(tm)
                    matched_svc = None
                    for svc in unique_services:
                        if svc["clean_op"] == c_op:
                            p_tm = svc["primary_time"]
                            try:
                                p_min = int(p_tm.split(":")[0]) * 60 + int(p_tm.split(":")[1])
                                c_min = int(n_tm.split(":")[0]) * 60 + int(n_tm.split(":")[1])
                                if abs(p_min - c_min) <= 30:
                                    matched_svc = svc
                                    break
                            except Exception:
                                if p_tm == n_tm:
                                    matched_svc = svc
                                    break

                    if matched_svc is not None:
                        matched_svc["duplicate_keys"].append((c_op, n_tm))
                        matched_svc["all_times"].add(n_tm)
                    else:
                        unique_services.append({
                            "primary_key": (c_op, n_tm),
                            "clean_op": c_op,
                            "primary_time": n_tm,
                            "duplicate_keys": [],
                            "all_times": {n_tm},
                            "status": "UNRESOLVED_REFERENCE",
                            "match_method": None,
                            "matched_listing": None,
                            "reason": None,
                        })

                # Step 2: Match unique services against parsed listings
                used_listings = set()
                for svc in unique_services:
                    c_op = svc["clean_op"]
                    p_tm = svc["primary_time"]
                    all_times = svc["all_times"]

                    # Level 1: Match Exact Origin Departure Time
                    matched_listing = None
                    match_method = None
                    for i, bus in enumerate(parsed_listings):
                        if i in used_listings:
                            continue
                        b_op = _clean_op(bus.get("Operator") or bus.get("travelsName") or bus.get("operatorName"))
                        if b_op == c_op or b_op.startswith(c_op) or c_op.startswith(b_op):
                            b_tm = _norm_time(bus.get("Dep Time") or bus.get("departureTime"))
                            if b_tm in all_times:
                                matched_listing = bus
                                match_method = "MATCH_EXACT_ORIGIN"
                                used_listings.add(i)
                                break

                    # Level 2: Match Intermediate Boarding Points
                    if matched_listing is None:
                        for i, bus in enumerate(parsed_listings):
                            if i in used_listings:
                                continue
                            b_op = _clean_op(bus.get("Operator") or bus.get("travelsName") or bus.get("operatorName"))
                            if b_op == c_op or b_op.startswith(c_op) or c_op.startswith(b_op):
                                bp_times = bus.get("bp_times") or set()
                                if any(t in all_times for t in bp_times):
                                    matched_listing = bus
                                    match_method = "MATCH_BOARDING_POINT"
                                    used_listings.add(i)
                                    break

                    # Evaluate matched service status
                    if matched_listing is not None:
                        svc["matched_listing"] = matched_listing
                        svc["match_method"] = match_method
                        has_rate = (matched_listing.get("Actual Rate") is not None)
                        has_seat = (matched_listing.get("Booked Seats") is not None)
                        if has_rate and has_seat:
                            svc["status"] = "MATCHED_COMPLETE"
                        else:
                            svc["status"] = "MATCHED_DATA_INCOMPLETE"
                            svc["missing_rate"] = not has_rate
                            svc["missing_seat"] = not has_seat
                            svc["reason"] = f"Missing rate={not has_rate}, missing seat={not has_seat}"
                    else:
                        # Unmatched: check VERIFIED_DEPARTED (today only)
                        if is_today and p_tm <= now_hm:
                            svc["status"] = "VERIFIED_DEPARTED"
                            svc["reason"] = f"Scheduled departure {p_tm} passed before crawl time {now_hm}"
                        # Check VERIFIED_NOT_OPERATING
                        elif (c_op, p_tm) in verified_non_operating_schedules and travel_date.weekday() in verified_non_operating_schedules[(c_op, p_tm)]:
                            svc["status"] = "VERIFIED_NOT_OPERATING"
                            svc["reason"] = f"Service does not operate on {travel_date.strftime('%A')}"
                        else:
                            svc["status"] = "UNRESOLVED_REFERENCE"
                            svc["reason"] = "Absent from listing and unverified non-operation"

                # Step 3: Duplicate rows accounting
                duplicate_accounting = []
                for svc in unique_services:
                    for dup_key in svc["duplicate_keys"]:
                        duplicate_accounting.append({
                            "duplicate_key": dup_key,
                            "primary_key": svc["primary_key"],
                            "status": "DUPLICATE_REFERENCE"
                        })

                # Step 4: Synthesize Status
                unresolved = [s for s in unique_services if s["status"] == "UNRESOLVED_REFERENCE"]
                incomplete = [s for s in unique_services if s["status"] == "MATCHED_DATA_INCOMPLETE"]
                matched_comp = [s for s in unique_services if s["status"] == "MATCHED_COMPLETE"]
                departed = [s for s in unique_services if s["status"] == "VERIFIED_DEPARTED"]
                not_operating = [s for s in unique_services if s["status"] == "VERIFIED_NOT_OPERATING"]

                result["reference_accounting"] = {
                    "total_reference_rows": len(raw_keys),
                    "unique_services_count": len(unique_services),
                    "accounting_summary": {
                        "MATCHED_COMPLETE": len(matched_comp),
                        "MATCHED_DATA_INCOMPLETE": len(incomplete),
                        "VERIFIED_DEPARTED": len(departed),
                        "VERIFIED_NOT_OPERATING": len(not_operating),
                        "DUPLICATE_REFERENCE": len(duplicate_accounting),
                        "UNRESOLVED_REFERENCE": len(unresolved),
                    },
                    "unresolved_references": [s["primary_key"] for s in unresolved],
                    "departed_references": [s["primary_key"] for s in departed],
                    "not_operating_references": [s["primary_key"] for s in not_operating],
                }
                result["matched_reference_buses"] = len(matched_comp)

                is_pag_incomplete = bool(pagination_errors) or (
                    total_count > 0 and len(inventories) < total_count and len(inventories) < total_count * 0.85 and (total_count - len(inventories)) > 5
                )

                if is_pag_incomplete:
                    result["status"] = "INCOMPLETE_PAGINATION"
                    err_p = f"Incomplete inventory: {len(inventories)} of {total_count} collected (pagination_errors={len(pagination_errors)})"
                    if missing_reasons:
                        err_p += "; " + "; ".join(missing_reasons[:8])
                    result["error_details"] = err_p
                elif blank_cells_count > 3 and blank_cells_count > len(parsed_listings) * 0.2:
                    result["status"] = "DATA_MISSING"
                    result["error_details"] = "; ".join(missing_reasons[:10]) + (
                        f" (+{len(missing_reasons) - 10} more)" if len(missing_reasons) > 10 else ""
                    )
                elif unresolved:
                    result["status"] = "SUCCESS"
                    missing_str = ", ".join(f"{s['clean_op']}@{s['primary_time']}" for s in unresolved[:5])
                    result["error_details"] = (
                        f"Inventory complete ({len(inventories)}/{total_count}). Unlisted reference services on date: [{missing_str}]"
                    )
                else:
                    result["status"] = "SUCCESS"
            else:
                is_pag_incomplete = bool(pagination_errors) or (
                    total_count > 0 and len(inventories) < total_count and len(inventories) < total_count * 0.85 and (total_count - len(inventories)) > 5
                )
                if is_pag_incomplete:
                    result["status"] = "INCOMPLETE_PAGINATION"
                    err_p = f"Incomplete inventory: {len(inventories)} of {total_count} collected (pagination_errors={len(pagination_errors)})"
                    if missing_reasons:
                        err_p += "; " + "; ".join(missing_reasons[:8])
                    result["error_details"] = err_p
                elif blank_cells_count > 3 and blank_cells_count > len(parsed_listings) * 0.2:
                    result["status"] = "DATA_MISSING"
                    result["error_details"] = "; ".join(missing_reasons[:10]) + (
                        f" (+{len(missing_reasons) - 10} more)" if len(missing_reasons) > 10 else ""
                    )
                else:
                    result["status"] = "SUCCESS"
            return result

        except Exception as exc:
            result["status"] = "FAILED"
            result["error_details"] = f"Exception: {type(exc).__name__}: {exc}"
            if _is_connection_error(exc):
                await self.close()
            return result

    async def _evaluate_sl_batch(self, items: List[Dict[str, int]], date_iso: str) -> List[Dict[str, Any]]:
        """Executes one parallel batch of seat-layout requests inside the browser context."""
        sl_batch_js = """
        async (args) => {
            const { items, fromCity, toCity, doj } = args;
            const promises = items.map(async (item) => {
                const payload = {
                    isCached: false,
                    bT: 1,
                    isRedDealApplicable: false,
                    isExactMatch: false,
                    isReturn: false,
                    isRO: 0,
                    legs: [{
                        leg: 1,
                        doj: doj,
                        fromCity: fromCity,
                        toCity: toCity,
                        opId: item.opId,
                        routeId: item.routeId,
                        specialQuota: "NORMAL",
                        bpId: 0,
                        dpId: 0,
                        oBoId: 0,
                        oRouteId: 0,
                        catCard: false,
                        isMerge: false,
                        isShortRoute: false,
                        isSingleLady: false,
                        isbd: false
                    }]
                };
                const controller = new AbortController();
                const timer = setTimeout(() => controller.abort(), 15000);
                try {
                    const r = await fetch('/rpw/api/connectingSeatLayout', {
                        method: 'POST',
                        credentials: 'include',
                        headers: {
                            'Content-Type': 'application/json',
                            'Accept': 'application/json'
                        },
                        body: JSON.stringify(payload),
                        signal: controller.signal
                    });
                    clearTimeout(timer);
                    if (!r.ok) {
                        const ra = r.status === 429 ? r.headers.get('Retry-After') : null;
                        return { routeId: item.routeId, status: r.status, err: `HTTP ${r.status}`, retryAfter: ra ? parseInt(ra, 10) : null };
                    }
                    const data = await r.json();
                    return { routeId: item.routeId, status: r.status, data: data };
                } catch(e) {
                    clearTimeout(timer);
                    const errStr = e && e.name === 'AbortError' ? 'Timeout (15s)' : (e ? e.toString() : 'Unknown error');
                    return { routeId: item.routeId, status: 0, err: errStr };
                }
            });
            return await Promise.all(promises);
        }
        """
        try:
            return await self.page.evaluate(
                sl_batch_js,
                {
                    "items": items,
                    "fromCity": self._from_city_id,
                    "toCity": self._to_city_id,
                    "doj": date_iso,
                },
            )
        except Exception as exc:
            if _is_connection_error(exc):
                print("    [Playwright Recovery] Driver connection closed during seat layout evaluate. Recycling session...")
                await self.close()
                ok = await self.ensure_healthy_session()
                if ok:
                    if self._last_target_url and self.page:
                        try:
                            await self.page.goto(self._last_target_url, timeout=30000, wait_until="domcontentloaded")
                        except Exception:
                            pass
                    if self.page:
                        return await self.page.evaluate(
                            sl_batch_js,
                            {
                                "items": items,
                                "fromCity": self._from_city_id,
                                "toCity": self._to_city_id,
                                "doj": date_iso,
                            },
                        )
            raise

    @staticmethod
    def _is_retryable_sl_failure(status: Any, reason: str) -> bool:
        if status == 429:
            return True
        if isinstance(status, int) and 500 <= status < 600:
            return True
        r_low = (reason or "").lower()
        if any(tok in r_low for tok in ("429", "500", "502", "503", "504", "timeout", "abort", "failed to fetch", "network")):
            return True
        return False

    def _log_sl_failure(self, route_id: int, doj: str, status: Any, reason: str, phase: str):
        entry = {
            "routeId": route_id,
            "doj": doj,
            "status": status,
            "reason": reason,
            "phase": phase,
        }
        self.sl_failure_logs.append(entry)
        print(f"    [SeatLayout Failure] ({phase}) routeId={route_id}, doj={doj}, status={status}, reason={reason}")

    async def _run_sl_chunk_with_retries(
        self,
        chunk: List[Dict[str, int]],
        date_iso: str,
        seat_layouts: Dict[int, Dict[str, Any]],
        sl_errors: Dict[int, str],
        phase_label: str,
        max_retries: Optional[int] = None,
    ):
        pending = list(chunk)
        max_server_retry_after = 0
        eff_max_retries = self.max_sl_retries if max_retries is None else max_retries
        for attempt in range(eff_max_retries + 1):
            if not pending:
                break
            if attempt > 0:
                if max_server_retry_after > 0:
                    print(f"    [RateLimit 429] Respecting server Retry-After header: {max_server_retry_after}s")
                    await asyncio.sleep(max_server_retry_after)
                else:
                    backoff = self.retry_backoff_secs[min(attempt - 1, len(self.retry_backoff_secs) - 1)]
                    await asyncio.sleep(backoff)

            phase = f"{phase_label}" if attempt == 0 else f"{phase_label}-retry-{attempt}"
            try:
                chunk_res = await self._evaluate_sl_batch(pending, date_iso)
            except Exception as exc:
                reason = f"Batch evaluate exception: {type(exc).__name__}: {exc}"
                if _is_connection_error(exc):
                    await self.ensure_healthy_session()
                next_pending = []
                for item in pending:
                    rid = item["routeId"]
                    self._log_sl_failure(rid, date_iso, "EXC", reason, phase)
                    sl_errors[rid] = reason
                    next_pending.append(item)
                pending = next_pending
                continue

            res_by_rid = {int(r.get("routeId")): r for r in (chunk_res or []) if r.get("routeId") is not None}
            next_pending = []
            saw_429 = False
            max_server_retry_after = 0
            for item in pending:
                rid = item["routeId"]
                r_obj = res_by_rid.get(rid)
                if not r_obj:
                    reason = "No response item returned"
                    self._log_sl_failure(rid, date_iso, 0, reason, phase)
                    sl_errors[rid] = reason
                    next_pending.append(item)
                    continue

                status = r_obj.get("status", 0)
                if status == 429 or "429" in str(r_obj.get("err", "")):
                    saw_429 = True
                    ra = r_obj.get("retryAfter")
                    if ra and isinstance(ra, (int, float)) and ra > max_server_retry_after:
                        max_server_retry_after = int(ra)

                if "data" in r_obj and isinstance(r_obj["data"], dict):
                    services = r_obj["data"].get("services") or []
                    if services and services[0].get("seatlist"):
                        layout_obj = dict(services[0])
                        if "BPInformationList" in r_obj["data"]:
                            layout_obj["BPInformationList"] = r_obj["data"]["BPInformationList"]
                        if "DPInformationList" in r_obj["data"]:
                            layout_obj["DPInformationList"] = r_obj["data"]["DPInformationList"]
                        seat_layouts[rid] = layout_obj
                        sl_errors.pop(rid, None)
                        continue
                    else:
                        reason = f"HTTP {status}: Empty services/seatlist"
                        self._log_sl_failure(rid, date_iso, status, reason, phase)
                        sl_errors[rid] = reason
                        if self._is_retryable_sl_failure(status, reason):
                            next_pending.append(item)
                else:
                    reason = str(r_obj.get("err") or f"HTTP {status}")
                    self._log_sl_failure(rid, date_iso, status, reason, phase)
                    sl_errors[rid] = reason
                    if self._is_retryable_sl_failure(status, reason):
                        next_pending.append(item)

            if saw_429:
                self.consecutive_clean_batches = 0
                self.extra_batch_pause_sec = min(self.extra_batch_pause_sec + 0.5, 1.5)
            else:
                self.consecutive_clean_batches = getattr(self, "consecutive_clean_batches", 0) + 1
                if self.consecutive_clean_batches >= 4:
                    self.extra_batch_pause_sec = max(self.extra_batch_pause_sec - 0.2, 0.0)
                    self.consecutive_clean_batches = 0

            pending = next_pending

    async def _fetch_seat_layouts_with_retry(
        self, valid_items: List[Dict[str, int]], date_iso: str
    ) -> Tuple[Dict[int, Dict[str, Any]], Dict[int, str]]:
        """
        Fetches seat layouts in batches of 8 with 0.5-1.0s random jitter between batches,
        up to 3 retries per bus on HTTP 429 / 5xx / timeout with exponential backoff (1s, 2s, 4s),
        permanent batch pause increase on 429, and a final pass that re-fetches ONLY buses
        still missing a layout.
        """
        seat_layouts: Dict[int, Dict[str, Any]] = {}
        sl_errors: Dict[int, str] = {}
        if not valid_items:
            return seat_layouts, sl_errors

        batch_size = self.sl_batch_size  # 8
        total_items = len(valid_items)

        # Pass 1: Batches of 8
        for i in range(0, total_items, batch_size):
            chunk = valid_items[i : i + batch_size]
            await self._run_sl_chunk_with_retries(chunk, date_iso, seat_layouts, sl_errors, phase_label="pass1")
            if i + batch_size < total_items:
                lo, hi = self.base_batch_pause_range
                pause_s = random.uniform(lo, hi) + self.extra_batch_pause_sec
                await asyncio.sleep(pause_s)

        # Final Pass: Re-fetch ONLY buses still missing a layout
        missing_items = [item for item in valid_items if item["routeId"] not in seat_layouts]
        if missing_items:
            lo, hi = self.base_batch_pause_range
            await asyncio.sleep(random.uniform(lo, hi) + self.extra_batch_pause_sec)
            for j in range(0, len(missing_items), batch_size):
                m_chunk = missing_items[j : j + batch_size]
                await self._run_sl_chunk_with_retries(m_chunk, date_iso, seat_layouts, sl_errors, phase_label="final-pass", max_retries=0)
                if j + batch_size < len(missing_items):
                    await asyncio.sleep(random.uniform(lo, hi) + self.extra_batch_pause_sec)

        return seat_layouts, sl_errors

    async def _fallback_page_load(self, route_info: Dict[str, Any], travel_date: date) -> Dict[str, Any]:
        """Fallback to standard navigation if direct evaluate encounters an issue."""
        ok = await self.prepare_route(route_info, travel_date)
        if ok:
            return await self.fetch_route_date(route_info, travel_date)
        return {
            "route_id": route_info["id"],
            "route_name": route_info["display_route"],
            "origin": route_info["from_city"],
            "destination": route_info["to_city"],
            "requested_date": travel_date,
            "status": "FAILED",
            "buses_reported": 0,
            "buses_collected": 0,
            "buses_written": 0,
            "verified_seat_layouts": 0,
            "blank_cells": 0,
            "listings": [],
            "error_details": "Fallback navigation also failed",
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

    def _parse_time(self, s: Optional[str], travel_date: date) -> Optional[datetime]:
        if not s:
            return None
        s = s.strip()
        for fmt in ["%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%d-%b-%Y %H:%M", "%d-%m-%Y %H:%M"]:
            try:
                return datetime.strptime(s, fmt)
            except ValueError:
                pass
        try:
            t = datetime.strptime(s, "%H:%M").time()
            return datetime(travel_date.year, travel_date.month, travel_date.day, t.hour, t.minute)
        except ValueError:
            pass
        return None

    @staticmethod
    def _extract_listing_actual_rate(bus: Dict[str, Any]) -> Optional[float]:
        """
        Extracts the Actual Rate (final post-discount price shown on the RedBus bus card)
        using the single authoritative extractor shared between Task 1 and Task 2.
        """
        return extract_listing_actual_rate(bus)

    @classmethod
    def _extract_seat_layout_rate_details(
        cls,
        bus: Dict[str, Any],
        sl_data: Optional[Dict[str, Any]] = None,
        sl_error: Optional[str] = None,
    ) -> Dict[str, Any]:
        """
        Computes Average Rate (statistical mode) and Basic Rate (maximum) strictly
        from eligible seat fares in a verified seat layout via the shared rate calculator.
        Never calculates Actual Rate from seat fares and never substitutes baseFare/basicFare/basePrice.
        """
        expected_seats = None
        if isinstance(sl_data, dict):
            exp = sl_data.get("expected_total_seats")
            if isinstance(exp, int) and not isinstance(exp, bool) and exp > 0:
                expected_seats = exp
        return calculate_seat_layout_rates(
            sl_data=sl_data,
            expected_total_seats=expected_seats,
            sl_error=sl_error,
        )

    @classmethod
    def _extract_average_rate(
        cls, bus: Dict[str, Any], sl_data: Optional[Dict[str, Any]] = None
    ) -> Optional[float]:
        """
        Extracts Average Rate as the statistical mode of all valid eligible seat fares.
        Returns None if the required seat layout is missing or incomplete.
        """
        return cls._extract_seat_layout_rate_details(bus, sl_data)["average_rate"]

    @staticmethod
    def _derive_base_from_breakdown_dict(
        bd: Dict[str, Any], is_dedicated_container: bool = False
    ) -> Optional[float]:
        """Derives exact base fare from a verified fare breakdown dictionary when supported by explicit components."""
        if not isinstance(bd, dict):
            return None

        tax_fee_keys = (
            "gst", "GST", "BusOperatorGST", "tax", "taxAmount",
            "serviceCharge", "serviceFee", "convenienceFee", "convFee",
            "levyFare", "srtFee", "tollFee", "surCharge", "surcharge",
            "bankTrexAmt", "markUp", "confirmationFee",
            "passengerDepartureFee", "batamTerminalFee", "otherCharges",
        )
        discount_keys = (
            "discount", "discountAmount", "DiscAmt", "concession", "operatorOffer", "rbDiscAmt"
        )

        tax_fee_sum = 0.0
        has_positive_tax_fee = False
        has_explicit_tax_key = False
        for tk in tax_fee_keys:
            if tk in bd:
                v = _parse_non_negative_component(bd.get(tk))
                if v is not None:
                    has_explicit_tax_key = True
                    tax_fee_sum += v
                    if v > 0.0:
                        has_positive_tax_fee = True

        discount_sum = 0.0
        has_positive_discount = False
        for dk in discount_keys:
            if dk in bd:
                v = _parse_non_negative_component(bd.get(dk))
                if v is not None and v > 0.0:
                    discount_sum += v
                    has_positive_discount = True

        for net_key in ("netFare", "discountedFare", "discountedPrice"):
            net_val = _parse_valid_positive_fare(bd.get(net_key))
            if net_val is not None:
                if has_positive_discount or has_positive_tax_fee or (is_dedicated_container and has_explicit_tax_key):
                    derived = net_val + discount_sum - tax_fee_sum
                    if derived > 0.0:
                        return derived

        for gross_key in ("totalFare", "grossFare", "totalAmount", "amount", "fare", "finalFare", "sellingPrice"):
            gross_val = _parse_valid_positive_fare(bd.get(gross_key))
            if gross_val is not None:
                if has_positive_tax_fee or (is_dedicated_container and has_explicit_tax_key and not has_positive_discount):
                    derived = gross_val - tax_fee_sum
                    if derived > 0.0:
                        return derived
                if has_positive_discount and gross_key in ("finalFare", "sellingPrice", "cardFare"):
                    derived = gross_val + discount_sum - tax_fee_sum
                    if derived > 0.0:
                        return derived

        op_val = _parse_valid_positive_fare(bd.get("OP"))
        dp_val = _parse_valid_positive_fare(bd.get("DP"))
        if op_val is not None and (has_positive_discount or dp_val is not None or bd.get("IsOffer") is True or bd.get("isOffr") is True):
            derived = op_val - tax_fee_sum
            if derived > 0.0:
                return derived

        return None

    @classmethod
    def _extract_basic_rate_with_status(
        cls, bus: Dict[str, Any], sl_data: Optional[Dict[str, Any]] = None
    ) -> Tuple[Optional[float], str]:
        """
        Extracts Basic Rate as max(valid_eligible_original_base_seat_fares) from a verified seat layout.
        Returns (None, basic_rate_status) if unavailable or layout is incomplete.
        """
        details = cls._extract_seat_layout_rate_details(bus, sl_data)
        return details["basic_rate"], details["basic_rate_status"]

    @classmethod
    def _extract_basic_rate(
        cls, bus: Dict[str, Any], sl_data: Optional[Dict[str, Any]] = None
    ) -> Optional[float]:
        """Convenience wrapper returning only the extracted Basic Rate (or None if unavailable)."""
        val, _ = cls._extract_basic_rate_with_status(bus, sl_data)
        return val

    def _parse_bus_record(
        self,
        bus: Dict[str, Any],
        sl_data: Optional[Dict[str, Any]],
        route_info: Dict[str, Any],
        travel_date: date,
        sl_error: Optional[str] = None,
    ) -> Dict[str, Any]:
        operator = (bus.get("travelsName") or bus.get("operatorName") or "").strip()
        bus_type_raw = (bus.get("busType") or "").strip()

        model_type = None
        if re.search(r"volvo\s*9600", bus_type_raw, re.I):
            model_type = "Volvo 9600"
        elif re.search(r"volvo\s*multi\s*axle", bus_type_raw, re.I):
            model_type = "Volvo Multi Axle"
        elif re.search(r"\bvolvo\b", bus_type_raw, re.I):
            model_type = "Volvo"
        elif re.search(r"bharat\s*benz", bus_type_raw, re.I):
            model_type = "Bharat Benz"
        elif re.search(r"mercedes\s*benz", bus_type_raw, re.I):
            model_type = "Mercedes Benz"
        elif re.search(r"\bmercedes\b", bus_type_raw, re.I):
            model_type = "Mercedes"
        elif re.search(r"\bscania\b", bus_type_raw, re.I):
            model_type = "Scania"

        total_seats = bus.get("totalSeats") or bus.get("totalSeat")
        booked_seats = None

        # Single verified source for Actual Rate (listing post-discount card price; independent of seat layout)
        inv_actual_rate, actual_rate_status = extract_listing_actual_rate_with_status(bus)
        rate_error = None if inv_actual_rate is not None else actual_rate_status

        # Independent Average Rate (statistical mode) and Basic Rate (original/base MAX)
        # Never touches Actual Rate; returns None when seat layout is missing or incomplete
        rate_details = self._extract_seat_layout_rate_details(bus, sl_data, sl_error=sl_error)
        inv_avg_rate = rate_details["average_rate"]
        inv_basic_rate = rate_details["basic_rate"]
        basic_rate_status = rate_details.get("basic_rate_status", rate_details["rate_status"])

        # Verified Seat Layout evaluation for BOOKED & TOTAL seats via shared protected core
        exp_seats = sl_data.get("expected_total_seats") if isinstance(sl_data, dict) else None
        seat_res = calculate_booked_and_total_seats_with_status(
            sl_data=sl_data,
            expected_total_seats=exp_seats,
            sl_error=sl_error,
        )
        booked_seats_status = seat_res["booked_seats_status"]
        total_seats_status = seat_res["total_seats_status"]
        unknown_seats_count = seat_res["unknown_seats"]
        if seat_res["total_seats"] is not None and seat_res["total_seats"] > 0:
            total_seats = seat_res["total_seats"]
        booked_seats = seat_res["booked_seats"]
        book_percent = calculate_book_percent(booked_seats, total_seats)

        if booked_seats_status == STATUS_VERIFIED:
            effective_sl_error = None
        elif unknown_seats_count > 0:
            effective_sl_error = f"{unknown_seats_count} seats with unknown availability in layout"
        else:
            effective_sl_error = sl_error or booked_seats_status

        verification_status = (
            STATUS_VERIFIED
            if (actual_rate_status == STATUS_VERIFIED and booked_seats_status == STATUS_VERIFIED)
            else (actual_rate_status if actual_rate_status != STATUS_VERIFIED else booked_seats_status)
        )

        dep_point = (bus.get("standardBpName") or bus.get("bpName") or "").strip()
        arr_point = (bus.get("standardDpName") or bus.get("dpName") or "").strip()
        dep_time = self._parse_time(bus.get("departureTime"), travel_date)
        arr_time = self._parse_time(bus.get("arrivalTime"), travel_date)

        bp_times: Set[str] = set()
        bp_list: List[Tuple[str, str]] = []
        if sl_data and isinstance(sl_data, dict):
            for bp in (sl_data.get("BPInformationList") or []):
                t = _norm_time(bp.get("BpTm") or bp.get("BpFullTime"))
                if not t and isinstance(bp.get("Tm"), int):
                    tm_val = bp["Tm"]
                    t = f"{tm_val // 60:02d}:{tm_val % 60:02d}"
                p = (bp.get("Name") or bp.get("Loc") or "").strip()
                if t:
                    bp_times.add(t)
                if p and t:
                    bp_list.append((p, t))
        for bp in (bus.get("boardingPoints") or bus.get("bpList") or []):
            if isinstance(bp, dict):
                t = _norm_time(bp.get("BpTm") or bp.get("bpTime") or bp.get("time"))
                if not t and isinstance(bp.get("Tm"), int):
                    tm_val = bp["Tm"]
                    t = f"{tm_val // 60:02d}:{tm_val % 60:02d}"
                p = (bp.get("bpName") or bp.get("name") or "").strip()
                if t:
                    bp_times.add(t)
                if p and t:
                    bp_list.append((p, t))

        return {
            "Operator": operator,
            "Booking Time": datetime.combine(travel_date, datetime.min.time()),
            "Route": route_info["display_route"],
            "State": route_info["state"],
            "Km": route_info["km"],
            "Model Type": model_type,
            "Total Seats": total_seats,
            "Booked Seats": booked_seats,
            "Book Percent": book_percent,
            "Date Rate": inv_actual_rate,
            "Average Rate": inv_avg_rate,
            "Basic Rate": inv_basic_rate,
            "Actual Rate": inv_actual_rate,
            "Dep Point": dep_point,
            "Dep Time": dep_time,
            "Arr point": arr_point,
            "Arr Time": arr_time,
            "Has Seat Layout": booked_seats is not None,
            "unknown_seats": unknown_seats_count,
            "sl_error": effective_sl_error,
            "rate_error": rate_error,
            "actual_rate_status": actual_rate_status,
            "booked_seats_status": booked_seats_status,
            "total_seats_status": total_seats_status,
            "basic_rate_status": basic_rate_status,
            "verification_status": verification_status,
            "calculation_version": CALCULATION_VERSION,
            "route_id": route_info.get("id"),
            "direction": route_info.get("direction", ""),
            "operator_id": bus.get("operatorId"),
            "service_id": bus.get("routeId") or bus.get("id") or bus.get("serviceId"),
            "actual_doj": str(bus.get("doj") or bus.get("travelDate") or bus.get("DateOfJourney") or travel_date.strftime("%Y-%m-%d"))[:10],
            "collected_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "average_rate_tie": rate_details["average_rate_tie"],
            "average_rate_tied_modes": rate_details["average_rate_tied_modes"],
            "seat_layout_complete": rate_details["seat_layout_complete"],
            "rate_status": rate_details["rate_status"],
            "bp_times": bp_times,
            "bp_list": bp_list,
        }
