"""
High-Performance Crawler for RedBus Automation (Task 1 - 24 October 2026).
Supports full pagination via browser evaluation and batch seat layout extraction
via /rpw/api/connectingSeatLayout in concurrent chunks of 15.
"""

import asyncio
import json
import math
import re
import urllib.parse
from collections import Counter
from datetime import date, datetime, timedelta
from typing import List, Dict, Any, Optional, Tuple

from playwright.async_api import async_playwright, Browser, BrowserContext, Page, Response, Request
from config_task1 import BROWSER_CONFIG, AMENITY_TOILET_ID, BUS_MODELS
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


def calculate_mode_fare(fares: List[float]) -> Optional[float]:
    """
    Column J — Average Rate:
    Calculate statistical MODE of all eligible seat fares (counting repeated fares).
    If two fares have equal frequency, deterministically selects the lower fare.
    """
    return calculate_average_rate(fares)


class RedBusTask1Crawler:
    """Manages browser session, pagination, and batch seat layout extraction."""

    def __init__(self, headless: bool = True):
        self.headless = headless
        self.playwright = None
        self.browser: Optional[Browser] = None
        self.context: Optional[BrowserContext] = None
        self.page: Optional[Page] = None

        # Per-route state
        self._first_raw: Optional[Dict] = None
        self._first_invs: List[Dict] = []
        self._total_count: int = 0
        self._first_api_url: Optional[str] = None
        self._first_post_body: Optional[str] = None

    async def start(self):
        self.playwright = await async_playwright().start()
        args = [
            "--disable-blink-features=AutomationControlled",
            "--no-sandbox",
            "--disable-dev-shm-usage",
            "--disable-http2",
        ]
        try:
            self.browser = await self.playwright.chromium.launch(
                channel=BROWSER_CONFIG.get("channel", "chrome"),
                headless=self.headless,
                args=args,
            )
        except Exception:
            self.browser = await self.playwright.chromium.launch(
                headless=self.headless,
                args=args,
            )

        self.context = await self.browser.new_context(
            user_agent=BROWSER_CONFIG.get("user_agent"),
            viewport=BROWSER_CONFIG.get("viewport", {"width": 1400, "height": 900}),
            locale="en-IN",
            timezone_id="Asia/Kolkata",
        )
        await self.context.add_init_script(
            "Object.defineProperty(navigator,'webdriver',{get:()=>undefined})"
        )
        self.page = await self.context.new_page()
        self.page.on("request", self._on_search_request)
        self.page.on("response", self._on_search_response)

    async def close(self):
        try:
            if self.browser:
                await self.browser.close()
            if self.playwright:
                await self.playwright.stop()
        except Exception:
            pass

    async def _on_search_request(self, request: Request):
        if "searchResults" not in request.url:
            return
        if self._first_post_body is not None:
            return
        try:
            body = request.post_data
            if body:
                self._first_post_body = body
        except Exception:
            pass

    async def _on_search_response(self, response: Response):
        if "searchResults" not in response.url or response.status != 200:
            return
        if "json" not in response.headers.get("content-type", ""):
            return
        if self._first_raw is not None:
            return
        try:
            data = await response.json()
            inner = data.get("data", {}) or {}
            self._first_raw = data
            self._first_invs = list(inner.get("inventories", []) or [])
            inv_meta = extract_authoritative_inventory_counts(inner)
            self._inv_meta = inv_meta
            self._total_count = inv_meta.get("authoritative_expected_count") or inv_meta.get("reported_total_count") or 0
            self._first_api_url = response.url
            if getattr(self, "_first_response_event", None) is not None:
                self._first_response_event.set()
        except Exception:
            pass

    def _reset(self):
        self._first_raw = None
        self._first_invs = []
        self._total_count = 0
        self._inv_meta = {}
        self._first_api_url = None
        self._first_post_body = None
        self._first_response_event = asyncio.Event()

    def _build_page_url(self, offset: int, limit: int = 10) -> Optional[str]:
        if not self._first_api_url:
            return None
        parsed = urllib.parse.urlparse(self._first_api_url)
        params = urllib.parse.parse_qs(parsed.query, keep_blank_values=True)
        params["offset"] = [str(offset)]
        params["limit"] = [str(limit)]
        params["from"] = [str(offset)]
        params["meta"] = ["false"]
        new_query = urllib.parse.urlencode(params, doseq=True)
        return urllib.parse.urlunparse(parsed._replace(query=new_query))

    async def _fetch_pages_batch_via_browser(self, urls: List[str]) -> List[Dict[str, Any]]:
        """Fetches multiple pagination pages concurrently inside browser context with full POST body and status reporting."""
        post_body = self._first_post_body or "{}"
        js = """
        async (args) => {
            const promises = args.urls.map(async (u) => {
                try {
                    const r = await fetch(u, {
                        method: 'POST',
                        credentials: 'include',
                        headers: {
                            'Content-Type': 'application/json',
                            'Accept': 'application/json, text/plain, */*',
                            'Accept-Language': 'en-IN,en;q=0.9',
                            'Referer': window.location.href,
                        },
                        body: args.body
                    });
                    if (!r.ok) return {ok: false, status: r.status, inventories: []};
                    const j = await r.json();
                    const invs = (j && j.data && j.data.inventories) ? j.data.inventories : [];
                    return {ok: true, status: r.status, inventories: invs};
                } catch (e) {
                    return {ok: false, status: 0, error: e.toString(), inventories: []};
                }
            });
            return await Promise.all(promises);
        }
        """
        try:
            res = await self.page.evaluate(js, {"urls": urls, "body": post_body})
            return res if isinstance(res, list) else []
        except Exception as e:
            return [{"ok": False, "status": 0, "error": str(e), "inventories": []}]

    async def _fetch_batch_via_browser(self, url: str) -> List[Dict]:
        pages = await self._fetch_pages_batch_via_browser([url])
        if pages and pages[0].get("ok"):
            return list(pages[0].get("inventories") or [])
        return []

    async def _fetch_seat_layouts_batch(
        self,
        buses: List[Dict],
        from_city_id: int,
        to_city_id: int,
        doj_str: str,
    ) -> Dict[int, Dict]:
        """
        Concurrently queries /rpw/api/connectingSeatLayout in batches of 15.
        Returns a dict mapping routeId (int) -> service details dict.
        """
        if not buses or not self.page:
            return {}

        results_map = {}
        batch_size = 15

        batch_js = """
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
                try {
                    const r = await fetch('/rpw/api/connectingSeatLayout', {
                        method: 'POST',
                        credentials: 'include',
                        headers: {
                            'Content-Type': 'application/json',
                            'Accept': 'application/json'
                        },
                        body: JSON.stringify(payload)
                    });
                    if (!r.ok) return { routeId: item.routeId, err: r.status };
                    const data = await r.json();
                    return { routeId: item.routeId, data: data };
                } catch(e) {
                    return { routeId: item.routeId, err: e.toString() };
                }
            });
            return await Promise.all(promises);
        }
        """

        # Prepare items with valid opId and routeId
        valid_items = []
        for b in buses:
            op_id = b.get("operatorId")
            rt_id = b.get("routeId") or b.get("id") or b.get("serviceId")
            if op_id and rt_id:
                try:
                    valid_items.append({"opId": int(op_id), "routeId": int(rt_id)})
                except (ValueError, TypeError):
                    pass

        for i in range(0, len(valid_items), batch_size):
            chunk = valid_items[i : i + batch_size]
            try:
                chunk_res = await self.page.evaluate(
                    batch_js,
                    {
                        "items": chunk,
                        "fromCity": from_city_id,
                        "toCity": to_city_id,
                        "doj": doj_str,
                    },
                )
                for item in chunk_res:
                    rid = item.get("routeId")
                    if rid and "data" in item:
                        services = item["data"].get("services") or []
                        if services:
                            srv = services[0]
                            # Strict Date Isolation: verify DateOfJourney on the returned layout
                            srv_doj = str(srv.get("DateOfJourney") or "")[:10]
                            if srv_doj and srv_doj != doj_str:
                                continue
                            results_map[rid] = srv
            except Exception:
                pass
            await _sleep(200)

        return results_map

    async def _dismiss_popup(self):
        if not self.page:
            return
        try:
            for sel in ["i.icon-close", "button[aria-label='Close']", ".close"]:
                loc = self.page.locator(sel).first
                if await loc.count() > 0:
                    await loc.click(timeout=1500)
                    await _sleep(300)
                    break
        except Exception:
            pass

    async def fetch_route(
        self, route_info: Dict[str, Any], travel_date: date
    ) -> Dict[str, Any]:
        """Fetches all buses and seat layouts for one route on the specified date."""
        max_retries = BROWSER_CONFIG.get("retries_per_combination", 2)
        res = None
        for attempt in range(max_retries + 1):
            res = await self._fetch_route_once(route_info, travel_date, attempt)
            if res["status"] in (
                "SUCCESS",
                "NO_LISTINGS",
                "SOURCE_ACCESS_BLOCKED",
                "PARTIAL_SEAT_LAYOUT_MISSING",
                "PARTIAL_RATE_UNVERIFIED",
            ):
                break
            if attempt < max_retries:
                print(f"    [Retry {attempt+1}] {res['notes'][:80]}")
                await _sleep(3000)
        return res

    async def _fetch_route_once(
        self, route_info: Dict[str, Any], travel_date: date, attempt: int
    ) -> Dict[str, Any]:
        if not self.page:
            await self.start()

        self._reset()

        date_str = travel_date.strftime("%d-%b-%Y")
        slug = route_info["slug"]
        target_iso = travel_date.strftime("%Y-%m-%d")

        target_url = (
            f"https://www.redbus.in/bus-tickets/{slug}"
            f"?fromCityName={route_info['from_city']}&toCityName={route_info['to_city']}"
            f"&onward={date_str}&doj={date_str}"
        )

        result: Dict[str, Any] = {
            "route_id": route_info["id"],
            "route_name": route_info["display_route"],
            "origin": route_info["from_city"],
            "destination": route_info["to_city"],
            "requested_date": travel_date,
            "redbus_doj": "",
            "status": "FAILED",
            "buses_reported": 0,
            "buses_collected": 0,
            "verified_seat_layouts": 0,
            "listings": [],
            "error_details": "",
            "notes": "",
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        try:
            await self.page.goto(
                target_url,
                timeout=BROWSER_CONFIG["timeout_ms"],
                wait_until="domcontentloaded",
            )
            # Event-driven readiness: wait for searchResults API interception instead of unconditional 4s sleep
            try:
                await asyncio.wait_for(self._first_response_event.wait(), timeout=10.0)
                await _sleep(200)  # Brief settle for request post_data capture
            except asyncio.TimeoutError:
                pass
            await self._dismiss_popup()

            # Check blocked (explicit source access denial — do not retry or hammer)
            title = await self.page.title()
            if any(x in title for x in ["Access Denied", "403", "captcha", "Forbidden"]):
                result["status"] = "SOURCE_ACCESS_BLOCKED"
                result["error_details"] = f"Blocked by RedBus bot detection. Title: {title}"
                return result

            if self._first_raw is None:
                result["status"] = "RETRYABLE_FAILURE"
                result["error_details"] = f"No search response intercepted for {date_str} (timeout or blocked)."
                result["notes"] = result["error_details"]
                return result

            # DOJ verification
            doj_from_api = self._extract_doj()
            if not doj_from_api:
                result["redbus_doj"] = ""
                result["status"] = "DATE_NOT_VERIFIED"
                result["error_details"] = f"Missing actual RedBus DOJ metadata in response for requested {target_iso}."
                return result

            result["redbus_doj"] = doj_from_api
            if doj_from_api != target_iso:
                result["status"] = "DATE_NOT_VERIFIED"
                result["error_details"] = (
                    f"RedBus served DOJ {doj_from_api} instead of {target_iso}."
                )
                return result

            total_count = self._total_count or len(self._first_invs)
            result["buses_reported"] = total_count
            result["inventory_metadata"] = dict(getattr(self, "_inv_meta", {}) or {})

            if total_count == 0 or len(self._first_invs) == 0:
                result["status"] = "NO_LISTINGS"
                result["notes"] = f"Zero listings for {date_str}."
                return result

            # Capture live rendered DOM listing cards from already-loaded SRP page (0 extra HTTP navigations)
            dom_cards: List[Dict[str, Any]] = []
            try:
                dom_cards = await extract_live_dom_listing_cards(
                    self.page,
                    scroll_virtual_list=True,
                    max_scroll_steps=25,
                    stall_limit=3,
                    scroll_delay_ms=160,
                )
            except Exception as dom_exc:
                result["dom_capture_error"] = f"{type(dom_exc).__name__}: {dom_exc}"
            result["dom_cards"] = dom_cards

            # Extract city IDs from API URL
            from_city_id = 0
            to_city_id = 0
            if self._first_api_url:
                parsed_url = urllib.parse.urlparse(self._first_api_url)
                qs = urllib.parse.parse_qs(parsed_url.query)
                from_city_id = int(qs.get("fromCity", [0])[0])
                to_city_id = int(qs.get("toCity", [0])[0])

            # Paginate through remaining listings in concurrent batches of 5 pages
            page_size = 10
            all_inventories: List[Dict] = list(self._first_invs)
            seen_ids = {
                (b.get("operatorId"), b.get("serviceId"), b.get("departureTime"))
                for b in all_inventories
            }
            offset = len(all_inventories)
            consecutive_empty = 0
            pagination_errors = []

            while offset < total_count and consecutive_empty < 2:
                batch_urls = []
                for _ in range(5):
                    if offset >= total_count:
                        break
                    page_url = self._build_page_url(offset, page_size)
                    if not page_url:
                        break
                    batch_urls.append(page_url)
                    offset += page_size
                if not batch_urls:
                    break

                page_results = await self._fetch_pages_batch_via_browser(batch_urls)
                new_added = 0
                for pr in page_results:
                    if not pr.get("ok"):
                        pagination_errors.append(pr)
                        continue
                    for bus in pr.get("inventories") or []:
                        uid = (
                            bus.get("operatorId"),
                            bus.get("serviceId"),
                            bus.get("departureTime"),
                        )
                        if uid not in seen_ids:
                            seen_ids.add(uid)
                            all_inventories.append(bus)
                            new_added += 1

                if new_added == 0:
                    consecutive_empty += 1
                else:
                    consecutive_empty = 0
                if offset < total_count:
                    await _sleep(120)

            result["buses_collected"] = len(all_inventories)
            if pagination_errors:
                result["error_details"] = (
                    f"Pagination errors on {len(pagination_errors)} page(s); "
                    f"collected {len(all_inventories)}/{total_count}"
                )

            # Concurrent batch query for seat layouts (15 per batch)
            seat_layouts = {}
            if from_city_id and to_city_id and all_inventories:
                seat_layouts = await self._fetch_seat_layouts_batch(
                    all_inventories, from_city_id, to_city_id, target_iso
                )

            result["verified_seat_layouts"] = len(seat_layouts)

            # Parse each bus into standard 21-column schema and retain raw verification maps
            parsed_listings = []
            raw_buses_by_id: Dict[str, Dict[str, Any]] = {}
            seat_layouts_by_id: Dict[str, Dict[str, Any]] = {}
            for b in all_inventories:
                rt_id = b.get("routeId") or b.get("id") or b.get("serviceId")
                sl_data = seat_layouts.get(int(rt_id)) if rt_id else None
                parsed = self._parse_bus_record(b, sl_data, route_info, travel_date)
                parsed_listings.append(parsed)
                svc_key = str(parsed.get("service_id") or rt_id or "")
                if svc_key:
                    raw_buses_by_id[svc_key] = b
                    if sl_data is not None:
                        seat_layouts_by_id[svc_key] = sl_data

            result["listings"] = parsed_listings
            result["raw_buses_by_id"] = raw_buses_by_id
            result["seat_layouts_by_id"] = seat_layouts_by_id
            missing_sl_count = sum(1 for p in parsed_listings if not p.get("seat_layout_complete"))
            missing_actual_count = sum(1 for p in parsed_listings if p.get("Actual Rate") is None)
            if pagination_errors or len(all_inventories) < total_count:
                result["status"] = "INCOMPLETE_PAGINATION" if pagination_errors else "RETRYABLE_FAILURE"
                result["notes"] = (
                    f"Incomplete: Collected {len(parsed_listings)} of {total_count} reported "
                    f"(pagination_errors={len(pagination_errors)}). "
                    f"Seat layouts verified: {len(seat_layouts)}."
                )
                result["error_details"] = (
                    result.get("error_details")
                    or f"Incomplete collection: {len(parsed_listings)} of {total_count} reported"
                )
            elif missing_sl_count > 0:
                result["status"] = "PARTIAL_SEAT_LAYOUT_MISSING"
                result["notes"] = (
                    f"Partial: Collected {len(parsed_listings)}/{total_count}, "
                    f"verified seat layouts {len(seat_layouts)}/{len(parsed_listings)} "
                    f"({missing_sl_count} missing)."
                )
                result["error_details"] = (
                    f"Missing seat layouts for {missing_sl_count}/{len(parsed_listings)} buses"
                )
            elif missing_actual_count > 0:
                result["status"] = "PARTIAL_RATE_UNVERIFIED"
                result["notes"] = (
                    f"Partial: {missing_actual_count}/{len(parsed_listings)} buses missing verified Actual Rate."
                )
                result["error_details"] = (
                    f"Unverified Actual Rate for {missing_actual_count}/{len(parsed_listings)} buses"
                )
            else:
                result["status"] = "SUCCESS"
                result["notes"] = (
                    f"Collected {len(parsed_listings)} of {total_count} reported. "
                    f"Seat layouts verified: {len(seat_layouts)}."
                )
            return result

        except Exception as exc:
            result["status"] = "FAILED"
            result["error_details"] = f"Exception(attempt={attempt}): {type(exc).__name__}: {exc!s}"
            return result

    def _extract_doj(self) -> Optional[str]:
        if not self._first_raw:
            return None
        try:
            inner = self._first_raw.get("data", {}) or {}
            meta = inner.get("metaData", {}) or {}
            candidates = [
                meta.get("doj"),
                (meta.get("searchQuery") or {}).get("doj"),
            ]
            invs = inner.get("inventories", []) or []
            if invs:
                for inv in invs[:5]:
                    candidates.extend([inv.get("doj"), inv.get("travelDate"), inv.get("DateOfJourney")])

            for raw in candidates:
                if not raw:
                    continue
                s = str(raw).strip()
                for fmt in ["%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d-%m-%Y"]:
                    try:
                        return datetime.strptime(s[:11].strip(), fmt).strftime("%Y-%m-%d")
                    except ValueError:
                        pass
                if len(s) >= 10 and s[4] == "-" and s[7] == "-":
                    return s[:10]
        except Exception:
            pass
        return None

    def _parse_time(self, s: Optional[str], travel_date: date) -> Optional[datetime]:
        if not s:
            return None
        s = s.strip()
        for fmt in [
            "%Y-%m-%d %H:%M:%S",
            "%Y-%m-%dT%H:%M:%S",
            "%d-%b-%Y %H:%M",
            "%d-%m-%Y %H:%M",
        ]:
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
        Extracts the Actual Rate (final customer-facing fare displayed on the RedBus search-results card)
        using the single authoritative extractor shared between Task 1 and Task 2.
        """
        return extract_listing_actual_rate(bus)

    @staticmethod
    def _get_comparable_real_seats(sl_data: Optional[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """
        Returns available real physical seats from a seat-layout dict:
        - Excludes pseudo-seats whose Id/id/seat_id starts with 'RB_'.
        - Excludes already-booked/blocked seats (IsAvailable/isAvailable is False), which in RedBus
          connectingSeatLayout carry historical early-bird fares or CRS block placeholder prices.
        """
        if not isinstance(sl_data, dict):
            return []
        seatlist = sl_data.get("seatlist") or []
        real_seats = [
            s
            for s in seatlist
            if isinstance(s, dict)
            and not str(s.get("Id") or s.get("id") or s.get("seat_id") or "").startswith("RB_")
        ]
        if not real_seats:
            return []
        avail_seats = [
            s
            for s in real_seats
            if not (s.get("IsAvailable") is False or s.get("isAvailable") is False)
        ]
        return avail_seats

    @staticmethod
    def _filter_comparable_seat_fares(fares: List[float]) -> List[float]:
        """
        Filters out extreme CRS block-placeholder seat fares (> 3.0x the minimum valid seat fare on the same bus)
        when normal comparable seat fares exist on the bus.
        """
        if len(fares) < 2:
            return fares
        min_f = min(fares)
        if min_f <= 0:
            return fares
        filtered = [f for f in fares if f <= min_f * 3.0]
        return filtered if filtered else fares

    @staticmethod
    def _normalize_task1_seat_layout_for_rates(
        sl_data: Optional[Dict[str, Any]],
    ) -> Optional[Dict[str, Any]]:
        """
        Task 1-specific pre-GST seat-fare adapter (leaves shared rate_calculator.py untouched).
        In RedBus connectingSeatLayout, fares.amount includes BusOperatorGST/GST while listing
        fareList and visible seat-map fares are pre-GST (and discounted fares.DP/seat.DP is
        already pre-GST). When explicit tax components > 0 are present on fares.amount,
        subtracts them without ever substituting basicFare/baseFare/basePrice.
        """
        if not isinstance(sl_data, dict):
            return sl_data
        seatlist = sl_data.get("seatlist")
        if not isinstance(seatlist, list):
            return sl_data

        tax_keys = ("BusOperatorGST", "GST", "gst", "tax", "taxAmount")
        norm_seats = []
        for s in seatlist:
            if not isinstance(s, dict):
                norm_seats.append(s)
                continue
            f_obj = s.get("fares")
            if not isinstance(f_obj, dict):
                norm_seats.append(s)
                continue

            tax_sum = sum(
                _parse_non_negative_component(f_obj.get(tk)) or 0.0
                for tk in tax_keys
                if tk in f_obj
            )
            if tax_sum <= 0.0:
                norm_seats.append(s)
                continue

            amt = _parse_valid_positive_fare(f_obj.get("amount"))
            dp = _parse_valid_positive_fare(f_obj.get("DP")) or _parse_valid_positive_fare(s.get("DP"))

            if dp is None and amt is not None and amt > tax_sum:
                s_copy = dict(s)
                f_copy = dict(f_obj)
                f_copy["amount"] = round(amt - tax_sum, 2)
                s_copy["fares"] = f_copy
                norm_seats.append(s_copy)
            elif dp is not None and amt is not None and abs(dp - amt) < 0.05 and dp > tax_sum:
                s_copy = dict(s)
                f_copy = dict(f_obj)
                f_copy["DP"] = round(dp - tax_sum, 2)
                if "DP" in s_copy:
                    s_copy["DP"] = f_copy["DP"]
                s_copy["fares"] = f_copy
                norm_seats.append(s_copy)
            else:
                norm_seats.append(s)

        sl_copy = dict(sl_data)
        sl_copy["seatlist"] = norm_seats
        return sl_copy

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

        # 1. Post-discount / net fare key with explicit discount or tax breakdown
        for net_key in ("netFare", "discountedFare", "discountedPrice"):
            net_val = _parse_valid_positive_fare(bd.get(net_key))
            if net_val is not None:
                if has_positive_discount or has_positive_tax_fee or (is_dedicated_container and has_explicit_tax_key):
                    derived = net_val + discount_sum - tax_fee_sum
                    if derived > 0.0:
                        return derived

        # 2. Gross / total fare key minus verified tax/fee components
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

        # 3. Seat-level offer breakdown where OP > 0 and explicit offer/discount is active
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
    ) -> Dict[str, Any]:
        """Combines inventory and verified seat layout data into standard 20 columns."""
        operator = (bus.get("travelsName") or bus.get("operatorName") or "").strip()

        bus_type_raw = (bus.get("busType") or "").strip()
        model_type = None
        for model in BUS_MODELS:
            if re.search(r"\b" + re.escape(model) + r"\b", bus_type_raw, re.IGNORECASE):
                model_type = model
                break

        # Defaults from inventory
        total_seats = bus.get("totalSeats") or bus.get("totalSeat")
        booked_seats = None
        booked_seats_status = "PARTIAL_SEAT_LAYOUT_MISSING"
        total_seats_status = STATUS_VERIFIED if (isinstance(total_seats, int) and total_seats > 0) else "TOTAL_SEATS_UNVERIFIED"

        # Extract verified Customer-Facing Actual Rate from search results card ONLY
        # Never blindly use min(fareList); never let seat layout overwrite Actual Rate
        actual_rate, actual_rate_status = extract_listing_actual_rate_with_status(bus)

        # Independent Average Rate (statistical mode) and Basic Rate (original/base MAX)
        # Never touches Actual Rate; returns None when seat layout is missing or incomplete
        rate_details = self._extract_seat_layout_rate_details(bus, sl_data)
        avg_rate = rate_details["average_rate"]
        avg_rate_status = rate_details.get("average_rate_status", rate_details["rate_status"])
        basic_rate = rate_details["basic_rate"]
        basic_rate_status = rate_details.get("basic_rate_status", rate_details["rate_status"])

        # Amenities / Washroom from inventory
        amenities = bus.get("amenities") or []
        amenity_ids = []
        for a in (amenities if isinstance(amenities, list) else []):
            if isinstance(a, int):
                amenity_ids.append(a)
            elif isinstance(a, dict):
                amenity_ids.append(a.get("id") or a.get("amenityId") or 0)
        has_washroom = (
            AMENITY_TOILET_ID in amenity_ids
            or bool(re.search(r"\btoilet\b|\bwashroom\b", bus_type_raw, re.I))
        )
        washroom = "Yes" if has_washroom else "No"

        # OVERRIDE WITH VERIFIED SEAT LAYOUT DATA IF AVAILABLE (deduplicated passenger seats)
        if sl_data:
            exp_seats = sl_data.get("expected_total_seats") if isinstance(sl_data, dict) else None
            seat_res = calculate_booked_and_total_seats_with_status(sl_data, expected_total_seats=exp_seats)
            booked_seats_status = seat_res["booked_seats_status"]
            total_seats_status = seat_res["total_seats_status"]
            if seat_res["total_seats"] is not None and seat_res["total_seats"] > 0:
                total_seats = seat_res["total_seats"]
            booked_seats = seat_res["booked_seats"]
            # Note: Actual Rate is NEVER overwritten by seat layout!

            sl_amenities = (
                sl_data.get("amenities")
                or sl_data.get("amenityList")
                or sl_data.get("Amenities")
                or []
            )
            if sl_amenities:
                if any(
                    "toilet" in str(a).lower()
                    or "washroom" in str(a).lower()
                    or (isinstance(a, dict) and a.get("Id") == AMENITY_TOILET_ID)
                    for a in sl_amenities
                ):
                    washroom = "Yes"

        book_percent = calculate_book_percent(booked_seats, total_seats)
        all_verified = (
            actual_rate_status == STATUS_VERIFIED
            and avg_rate_status == STATUS_VERIFIED
            and basic_rate_status == STATUS_VERIFIED
            and booked_seats_status == STATUS_VERIFIED
            and total_seats_status == STATUS_VERIFIED
        )
        verification_status = STATUS_VERIFIED if all_verified else (
            actual_rate_status if actual_rate_status != STATUS_VERIFIED
            else booked_seats_status if booked_seats_status != STATUS_VERIFIED
            else avg_rate_status if avg_rate_status != STATUS_VERIFIED
            else basic_rate_status
        )

        dep_dt = self._parse_time(
            bus.get("departureTime") or bus.get("firstBpTime"), travel_date
        )
        arr_dt = self._parse_time(bus.get("arrivalTime"), travel_date)
        if dep_dt and arr_dt and arr_dt < dep_dt:
            arr_dt += timedelta(days=1)

        dep_point = (
            bus.get("standardBpName")
            or bus.get("boardingPointName")
            or (bus.get("locationSearchParams") or {}).get("sourceBp")
            or ""
        ).strip() or None

        arr_point = (
            bus.get("standardDpName")
            or bus.get("droppingPointName")
            or (bus.get("locationSearchParams") or {}).get("destinationDp")
            or ""
        ).strip() or None

        routes_list = bus.get("routes") or bus.get("stops") or []
        bus_routes = None
        if isinstance(routes_list, list) and routes_list:
            parts = []
            for r in routes_list:
                p = r if isinstance(r, str) else (r.get("cityName") or r.get("name") or "")
                if p:
                    parts.append(p)
            bus_routes = " > ".join(parts) if parts else None

        # Strict Date Provenance & Verification
        raw_doj = bus.get("doj") or bus.get("travelDate") or bus.get("DateOfJourney")
        actual_doj = str(raw_doj)[:10] if raw_doj else travel_date.strftime("%Y-%m-%d")
        doj_mismatch = (actual_doj != travel_date.strftime("%Y-%m-%d"))

        return {
            "Operator": operator,
            "Booking Time": datetime(travel_date.year, travel_date.month, travel_date.day),
            "Route": route_info["display_route"],
            "State": route_info["state"],
            "Km": route_info["km"],
            "Model Type": model_type,
            "Booked Seats": booked_seats,
            "Total Seats": total_seats,
            "Book Percent": book_percent,
            "Average Rate": avg_rate,
            "Basic Rate": basic_rate,
            "Actual Rate": actual_rate,
            "Dep Point": dep_point,
            "Dep Time": dep_dt,
            "Arr Point": arr_point,
            "Arr Time": arr_dt,
            "Washroom": washroom,
            "Bus Routes": bus_routes,
            "actual_rate_status": actual_rate_status,
            "average_rate_status": avg_rate_status,
            "basic_rate_status": basic_rate_status,
            "booked_seats_status": booked_seats_status,
            "total_seats_status": total_seats_status,
            "verification_status": verification_status,
            "calculation_version": CALCULATION_VERSION,
            "average_rate_tie": rate_details["average_rate_tie"],
            "average_rate_tied_modes": rate_details["average_rate_tied_modes"],
            "seat_layout_complete": rate_details["seat_layout_complete"],
            "rate_status": rate_details["rate_status"],
            "route_id": route_info["id"],
            "direction": route_info.get("direction", ""),
            "actual_doj": actual_doj,
            "doj_mismatch": doj_mismatch,
            "operator_id": bus.get("operatorId"),
            "service_id": bus.get("routeId") or bus.get("id") or bus.get("serviceId"),
            "collected_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
