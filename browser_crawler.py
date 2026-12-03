"""
Browser Crawler for RedBus Automation using Playwright.
Supports complete pagination via browser evaluation and batch seat layout extraction
via /rpw/api/connectingSeatLayout in concurrent batches of 15.
Excludes pseudo-seats ('RB_*') and computes accurate Booked Seats and minimum Real Rate.
"""

import asyncio
import json
import re
import urllib.parse
from datetime import date, datetime, timedelta
from typing import List, Dict, Any, Optional

from playwright.async_api import async_playwright, Browser, BrowserContext, Page, Response, Request
from config import BROWSER_CONFIG, AMENITY_TOILET_ID, BUS_MODELS, validate_date
from crawler_task1 import calculate_mode_fare, RedBusTask1Crawler


async def _sleep(ms: float):
    await asyncio.sleep(ms / 1000.0)


class RedBusCrawler:
    """Manages browser session, complete pagination, and batch seat layout extraction."""

    def __init__(self, headless: bool = True):
        self.headless = headless
        self.playwright = None
        self.browser: Optional[Browser] = None
        self.context: Optional[BrowserContext] = None
        self.page: Optional[Page] = None

        # Per-route-date interception state
        self._first_raw: Optional[Dict] = None
        self._first_invs: List[Dict] = []
        self._total_count: int = 0
        self._first_api_url: Optional[str] = None
        self._first_post_body: Optional[str] = None

    async def start(self):
        if self.browser:
            return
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
        try:
            if self.page:
                await self.page.close()
        except Exception:
            pass
        try:
            if self.context:
                await self.context.close()
        except Exception:
            pass
        try:
            if self.browser:
                await self.browser.close()
        except Exception:
            pass
        try:
            if self.playwright:
                await self.playwright.stop()
        except Exception:
            pass
        self.page = None
        self.context = None
        self.browser = None
        self.playwright = None

    def _reset(self):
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
                    self._total_count = (
                        inner.get("totalCount")
                        or (inner.get("metaData", {}) or {}).get("totalCount")
                        or len(inner.get("inventories", []))
                    )
                    self._first_invs = inner.get("inventories", []) or []
                except Exception:
                    pass

    def _build_page_url(self, offset: int, limit: int = 10) -> Optional[str]:
        if not self._first_api_url:
            return None
        parsed = urllib.parse.urlparse(self._first_api_url)
        qs = urllib.parse.parse_qs(parsed.query)
        qs["offset"] = [str(offset)]
        qs["limit"] = [str(limit)]
        qs["from"] = [str(offset)]
        qs["meta"] = ["false"]
        new_query = urllib.parse.urlencode(qs, doseq=True)
        return urllib.parse.urlunparse(parsed._replace(query=new_query))

    async def _fetch_batches_via_browser(self, page_urls: List[str]) -> List[List[Dict]]:
        if not self.page or not page_urls:
            return []
        eval_js = """
        async ([urls, bodyStr]) => {
            const promises = urls.map(async (url) => {
                try {
                    const resp = await fetch(url, {
                        method: 'POST',
                        credentials: 'include',
                        headers: {
                            'Content-Type': 'application/json',
                            'Accept': 'application/json'
                        },
                        body: bodyStr || '{}'
                    });
                    if (!resp.ok) return [];
                    const data = await resp.json();
                    return (data && data.data && data.data.inventories) ? data.data.inventories : [];
                } catch (e) {
                    return [];
                }
            });
            return await Promise.all(promises);
        }
        """
        try:
            res = await self.page.evaluate(eval_js, [page_urls, self._first_post_body or "{}"])
            return res or []
        except Exception:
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
                            results_map[rid] = services[0]
            except Exception:
                pass
            await _sleep(150)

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

    async def fetch_route_date(
        self, route_info: Dict[str, Any], travel_date: date
    ) -> Dict[str, Any]:
        """Fetches all buses and verified seat layouts for one route on the specified date."""
        validate_date(travel_date)
        max_retries = BROWSER_CONFIG.get("retries_per_combination", 3)
        res = None
        for attempt in range(max_retries + 1):
            res = await self._fetch_route_date_once(route_info, travel_date, attempt)
            if res["status"] == "BLOCKED":
                if attempt < max_retries:
                    print(f"    [Cooldown Retry {attempt+1}] Akamai BLOCKED on {route_info['display_route']} {travel_date}; sleeping 40s...", flush=True)
                    await _sleep(40000)
                    continue
            if res["status"] == "SUCCESS" and res["buses_collected"] > 5 and res["verified_seat_layouts"] < res["buses_collected"] * 0.5:
                if attempt < max_retries:
                    print(f"    [Partial SL Retry {attempt+1}] Low seat layouts ({res['verified_seat_layouts']}/{res['buses_collected']}); sleeping 25s...", flush=True)
                    await _sleep(25000)
                    continue
            if res["status"] in ["SUCCESS", "NO_LISTINGS", "DATE_NOT_VERIFIED"]:
                break
            if attempt < max_retries:
                print(f"    [Retry {attempt+1}] {res['error_details'][:80]}", flush=True)
                await _sleep(4000)
        return res

    async def _fetch_route_date_once(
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
            "buses_written": 0,
            "verified_seat_layouts": 0,
            "blank_cells": 0,
            "listings": [],
            "error_details": "",
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }

        try:
            await self.page.goto(
                target_url,
                timeout=BROWSER_CONFIG["timeout_ms"],
                wait_until="domcontentloaded",
            )
            for _ in range(45):
                if self._first_raw is not None:
                    break
                await _sleep(100)
            await _sleep(150)

            # Check for bot detection / blocked
            title = await self.page.title()
            if any(x in title for x in ["Access Denied", "403", "captcha", "Forbidden"]):
                result["status"] = "BLOCKED"
                result["error_details"] = f"Blocked by RedBus bot detection. Title: {title}"
                return result

            # Read UI buses count text if available
            try:
                for sel in [".busFound", ".total-buses", "span[class*='busFound']"]:
                    loc = self.page.locator(sel).first
                    if await loc.count() > 0:
                        txt = (await loc.text_content() or "").strip()
                        m = re.search(r"(\d+)", txt)
                        if m:
                            result["buses_reported"] = int(m.group(1))
                            break
            except Exception:
                pass

            if self._first_raw is None:
                result["status"] = "NO_LISTINGS"
                result["error_details"] = f"No search response intercepted for {date_str}."
                return result

            # DOJ verification
            doj_from_api = self._extract_doj()
            result["redbus_doj"] = doj_from_api or ""
            if doj_from_api and doj_from_api != target_iso:
                result["status"] = "DATE_NOT_VERIFIED"
                result["error_details"] = (
                    f"RedBus served DOJ {doj_from_api} instead of requested {target_iso}."
                )
                return result

            total_count = self._total_count or len(self._first_invs)
            if result["buses_reported"] == 0:
                result["buses_reported"] = total_count

            if total_count == 0 or len(self._first_invs) == 0:
                result["status"] = "NO_LISTINGS"
                result["error_details"] = f"Zero listings for {date_str}."
                return result

            # Extract city IDs from API URL
            from_city_id = 0
            to_city_id = 0
            if self._first_api_url:
                parsed_url = urllib.parse.urlparse(self._first_api_url)
                qs = urllib.parse.parse_qs(parsed_url.query)
                from_city_id = int(qs.get("fromCity", [0])[0])
                to_city_id = int(qs.get("toCity", [0])[0])

            # Paginate through remaining listings in concurrent batches of 6 pages
            page_size = 10
            all_inventories: List[Dict] = list(self._first_invs)
            seen_ids = {
                (b.get("operatorId"), b.get("serviceId"), b.get("departureTime"))
                for b in all_inventories
            }
            offset = len(all_inventories)
            consecutive_empty = 0

            while offset < total_count and consecutive_empty < 2:
                batch_urls = []
                for _ in range(6):
                    if offset >= total_count:
                        break
                    page_url = self._build_page_url(offset, page_size)
                    if page_url:
                        batch_urls.append(page_url)
                    offset += page_size
                if not batch_urls:
                    break
                batches = await self._fetch_batches_via_browser(batch_urls)
                new_added = 0
                for batch in batches:
                    for bus in batch:
                        uid = (
                            bus.get("operatorId"),
                            bus.get("serviceId"),
                            bus.get("departureTime"),
                        )
                        if uid not in seen_ids:
                            seen_ids.add(uid)
                            all_inventories.append(bus)
                            new_added += 1

                if not batches or new_added == 0:
                    consecutive_empty += 1
                else:
                    consecutive_empty = 0

            result["buses_collected"] = len(all_inventories)

            # Concurrent batch query for seat layouts (15 per batch)
            seat_layouts = {}
            if from_city_id and to_city_id and all_inventories:
                seat_layouts = await self._fetch_seat_layouts_batch(
                    all_inventories, from_city_id, to_city_id, target_iso
                )

            result["verified_seat_layouts"] = len(seat_layouts)

            # Parse bus records
            parsed_listings = []
            for b in all_inventories:
                rt_id = b.get("routeId") or b.get("id") or b.get("serviceId")
                sl_data = seat_layouts.get(int(rt_id)) if rt_id else None
                parsed = self._parse_bus_record(b, sl_data, route_info, travel_date)
                parsed_listings.append(parsed)

            result["listings"] = parsed_listings
            result["status"] = "SUCCESS"
            return result

        except Exception as exc:
            err_str = str(exc)
            result["status"] = "FAILED"
            result["error_details"] = f"Exception(attempt={attempt}): {type(exc).__name__}: {err_str}"
            if "close" in err_str.lower() or "target" in err_str.lower() or "crash" in err_str.lower():
                try:
                    await self.close()
                except Exception:
                    pass
            return result

    def _extract_doj(self) -> Optional[str]:
        if not self._first_raw:
            return None
        try:
            inner = self._first_raw.get("data", {}) or {}
            meta = inner.get("metaData", {}) or {}
            doj = meta.get("doj") or (meta.get("searchQuery") or {}).get("doj")
            if doj:
                return str(doj)[:10]
            invs = inner.get("inventories", []) or []
            if invs:
                d = invs[0].get("doj") or invs[0].get("travelDate")
                if d:
                    return str(d)[:10]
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

    def _parse_bus_record(
        self,
        bus: Dict[str, Any],
        sl_data: Optional[Dict[str, Any]],
        route_info: Dict[str, Any],
        travel_date: date,
    ) -> Dict[str, Any]:
        """Combines inventory and verified seat layout data into standard dictionary."""
        operator = (bus.get("travelsName") or bus.get("operatorName") or "").strip()

        bus_type_raw = (bus.get("busType") or "").strip()
        model_type = None
        for model in BUS_MODELS:
            if re.search(r"\b" + re.escape(model) + r"\b", bus_type_raw, re.IGNORECASE):
                model_type = model
                break
        if not model_type:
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
            elif re.search(r"\btata\b", bus_type_raw, re.I):
                model_type = "Tata"

        total_seats = bus.get("totalSeats") or bus.get("totalSeat")
        
        # Date-specific verified fields: MUST BE NONE if seat layout unavailable
        booked_seats = None
        actual_rate = None

        # Fares from inventory fallback for master columns
        fare_list = list(bus.get("fareList") or [])
        if not fare_list:
            fare_list = [v for v in [bus.get("minFare"), bus.get("maxFare")] if v]
        # Extract verified Customer-Facing Actual Rate from search results card ONLY
        inv_actual_rate = RedBusTask1Crawler._extract_listing_actual_rate(bus)
        actual_rate = inv_actual_rate
        inv_basic_rate = None
        inv_avg_rate = None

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

        # OVERRIDE WITH VERIFIED SEAT LAYOUT DATA IF AVAILABLE
        has_sl = False
        if sl_data:
            seatlist = sl_data.get("seatlist") or []
            real_seats = [
                s for s in seatlist if not str(s.get("Id") or s.get("id") or s.get("seat_id") or "").startswith("RB_")
            ]
            if real_seats:
                has_sl = True
                total_seats = len(real_seats)
                booked = [
                    s
                    for s in real_seats
                    if not (s.get("IsAvailable") is True or s.get("isAvailable") is True)
                ]
                booked_seats = len(booked)

                # Real seat fares for Column J (Average Rate / MODE) and Column K (Basic Rate / MAX)
                sl_fares = []
                for s in real_seats:
                    f_obj = s.get("fares") or {}
                    val = None
                    if isinstance(f_obj, dict):
                        f_amt = f_obj.get("amount")
                        try:
                            amt_v = float(f_amt)
                            if amt_v > 0:
                                val = amt_v
                        except (TypeError, ValueError):
                            pass
                        if val is None:
                            f_basic = f_obj.get("basicFare")
                            try:
                                b_v = float(f_basic)
                                if b_v > 0:
                                    val = b_v
                            except (TypeError, ValueError):
                                pass
                    elif isinstance(f_obj, (int, float)):
                        if f_obj > 0:
                            val = float(f_obj)
                    if val is not None and val > 0:
                        sl_fares.append(val)

                if sl_fares:
                    # Column J — Average Rate: MODE with lowest-value tie-break
                    inv_avg_rate = calculate_mode_fare(sl_fares)
                    # Column K — Basic Rate: MAX of genuine seat fares
                    inv_basic_rate = max(sl_fares)
                    # Note: Actual Rate is NEVER overwritten by seat layout!

        dep_point = (bus.get("standardBpName") or bus.get("bpName") or "").strip()
        arr_point = (bus.get("standardDpName") or bus.get("dpName") or "").strip()
        dep_time = self._parse_time(bus.get("departureTime"), travel_date)
        arr_time = self._parse_time(bus.get("arrivalTime"), travel_date)

        return {
            "Operator": operator,
            "Booking Time": datetime.combine(travel_date, datetime.min.time()),
            "Route": route_info["display_route"],
            "State": route_info["state"],
            "Km": route_info["km"],
            "Model Type": model_type,
            "Total Seats": total_seats,
            "Average Rate": inv_avg_rate,
            "Basic Rate": inv_basic_rate,
            "Actual Rate": inv_actual_rate,
            "Dep Point": dep_point,
            "Dep Time": dep_time,
            "Arr point": arr_point,
            "Arr Time": arr_time,
            "Washroom": washroom,
            "Bus Routes": None,
            # Verified date-specific cells
            "Booked Seats": booked_seats,
            "Date Rate": actual_rate,
            "Has Seat Layout": has_sl,
            "route_id": bus.get("routeId") or bus.get("id") or bus.get("serviceId"),
        }
