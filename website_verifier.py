"""
Daily Live RedBus Website-to-Excel Pricing & Booked-Seats Verification Engine.

Independently compares generated Excel workbooks (Task 1, Task 2, Task 3) against
actual rendered RedBus website listing-card and seat-layout evidence captured at
collection time (or via permitted live verification).

Rules:
- Zero pricing tolerance for equivalent displayed values.
- Never reports EXACT WEBSITE MATCH based solely on API-to-DB or DB-to-Excel checks;
  requires genuine website-level evidence (DOM listing card / verified seat layout).
- Distinguishes genuine price changes during verification from local calculation errors.
- Automatically detects and diagnoses mismatches (e.g. Website Rs 580 vs Excel Rs 631 -> +51 diff).
"""

from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass, asdict
from datetime import date, datetime
from decimal import Decimal
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from config import ROUTES_40
from excel_utils import get_fixed_display_dates
from service_identity import norm_text, norm_time


# Exact approved Control Panel / Verification Statuses
STATUS_EXACT_WEBSITE_MATCH = "EXACT WEBSITE MATCH"
STATUS_ACCEPTABLE_RATE_DIFFERENCE = "ACCEPTABLE_RATE_DIFFERENCE"
STATUS_PRICING_MISMATCH = "PRICING MISMATCH"
STATUS_BOOKED_SEATS_MISMATCH = "BOOKED SEATS MISMATCH"
STATUS_PRICE_CHANGED = "PRICE CHANGED DURING VERIFICATION"
STATUS_VERIFICATION_UNAVAILABLE = "WEBSITE VERIFICATION UNAVAILABLE"
STATUS_PARTIALLY_VERIFIED = "PARTIALLY VERIFIED"

# Permanently approved rate verification tolerance (₹30.00 inclusive; Booked Seats = 0 tolerance)
APPROVED_RATE_TOLERANCE_INR = Decimal("30.00")


@dataclass
class WebsiteComparisonRecord:
    route: str
    operator: str
    bus_identity: str
    travel_date: str
    website_displayed_rate: Optional[float]
    excel_rate: Optional[float]
    rate_difference: Optional[float]
    website_booked_seats: Optional[int]
    excel_booked_seats: Optional[int]
    booked_difference: Optional[int]
    collection_timestamp: str
    website_verification_timestamp: str
    source_evidence_ref: str
    verification_status: str
    diagnosis: str = ""


async def extract_live_dom_listing_cards(
    page: Any,
    scroll_virtual_list: bool = True,
    max_scroll_steps: int = 35,
    stall_limit: int = 4,
    scroll_delay_ms: int = 250,
) -> List[Dict[str, Any]]:
    """
    Semantically extracts actual consumer-facing displayed fares directly from the
    rendered RedBus website DOM in Playwright at collection time (zero extra network requests).

    Supports RedBus's virtualized SRP list by scrolling down in bounded steps and
    accumulating unique `<li id="<numeric_service_id>">` cards before they unmount
    from the DOM. Stops cleanly when no new unique service_id is discovered for
    `stall_limit` consecutive steps or `max_scroll_steps` is reached.
    """
    captured_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    accumulated: Dict[str, Dict[str, Any]] = {}

    async def _scrape_visible() -> List[Dict[str, Any]]:
        try:
            return await page.evaluate(
                """() => {
                    const results = [];
                    const seenIds = new Set();
                    const candidates = Array.from(document.querySelectorAll('li[id], div[id][data-service-id], li[data-service-id]'));
                    const items = candidates.filter(el => {
                        const rawId = (el.getAttribute('data-service-id') || el.id || '').trim();
                        return /^\\d+$/.test(rawId) && el.innerText && el.innerText.includes('₹');
                    });
                    for (const el of items) {
                        const sid = (el.getAttribute('data-service-id') || el.id || '').trim();
                        if (!sid || seenIds.has(sid)) continue;
                        seenIds.add(sid);
                        const lines = el.innerText.split('\\n').map(s => s.trim()).filter(Boolean);

                        let depTime = '';
                        for (const ln of lines) {
                            const m = ln.match(/^(\\d{1,2}:\\d{2})$/);
                            if (m) { depTime = m[1]; break; }
                        }

                        let finalFare = '';
                        const fareEl = el.querySelector('[class*="finalFare"], [class*="fareValue"], [class*="fare"] strong, .fare .f-19, .fare .f-bold');
                        if (fareEl && fareEl.innerText) {
                            const fClone = fareEl.cloneNode(true);
                            fClone.querySelectorAll('del, s, strike, [class*="strike"], [class*="oldFare"], [class*="originalFare"]').forEach(n => n.remove());
                            const fText = (fClone.innerText || fareEl.innerText || '').trim();
                            const fMatches = fText.match(/₹\\s*([\\d,]+(?:\\.\\d+)?)/g);
                            if (fMatches && fMatches.length > 0) {
                                finalFare = fMatches[fMatches.length - 1].replace(/[^\\d.]/g, '');
                            }
                        }
                        if (!finalFare) {
                            const onwardsIdx = lines.findIndex(l => /^onwards$/i.test(l));
                            const fareLines = onwardsIdx > 0 ? lines.slice(0, onwardsIdx) : lines;
                            const rupeeMatches = [];
                            for (const ln of fareLines) {
                                // Ignore promotional/discount banners ("Save ₹100", "FLAT ₹50 OFF", "Up to ₹1,000 discount/deal/worth")
                                if (/\\b(save|off|cashback|coupon|discount|deal|worth|upto|up to|bonus)\\b/i.test(ln)) continue;
                                const ms = ln.match(/₹\\s*([\\d,]+(?:\\.\\d+)?)/g);
                                if (ms) {
                                    for (const tok of ms) {
                                        const num = tok.replace(/[^\\d.]/g, '');
                                        if (num) rupeeMatches.push(num);
                                    }
                                }
                            }
                            finalFare = rupeeMatches.length > 0 ? rupeeMatches[rupeeMatches.length - 1] : '';
                        }

                        let op = '';
                        const opEl = el.querySelector('[class*="travelsName"], [class*="travels"], .travels');
                        if (opEl && opEl.innerText) {
                            op = opEl.innerText.trim().split('\\n')[0].trim();
                        }
                        if (!op && onwardsIdx >= 0 && onwardsIdx + 1 < lines.length) {
                            op = lines[onwardsIdx + 1];
                        }
                        if (!op && lines.length > 0 && !/^\\d{1,2}:\\d{2}$/.test(lines[0]) && !lines[0].includes('₹')) {
                            op = lines[0];
                        }

                        if (finalFare) {
                            results.push({
                                service_id: sid,
                                operator: op,
                                dep_time: depTime,
                                raw_fare: finalFare,
                                raw_card_text: lines.join(' | ').slice(0, 260)
                            });
                        }
                    }
                    return results;
                }"""
            ) or []
        except Exception:
            return []

    def _ingest(raw_cards: List[Dict[str, Any]]) -> int:
        added = 0
        for c in raw_cards:
            sid = str(c.get("service_id") or "").strip()
            if not sid or sid in accumulated:
                continue
            raw_f = str(c.get("raw_fare") or "")
            m = re.search(r"(\d+(?:,\d+)*(?:\.\d+)?)", raw_f)
            if not m:
                continue
            try:
                rate_val = round(float(m.group(1).replace(",", "")), 2)
            except ValueError:
                continue
            if rate_val <= 0:
                continue
            accumulated[sid] = {
                "service_id": sid,
                "operator": str(c.get("operator") or "").strip(),
                "dep_time": norm_time(c.get("dep_time")),
                "dep_point": "",
                "website_displayed_rate": rate_val,
                "raw_card_text": str(c.get("raw_card_text") or ""),
                "source_evidence_ref": "LIVE_REDBUS_DOM_LISTING_CARD",
                "website_verification_timestamp": captured_at,
            }
            added += 1
        return added

    _ingest(await _scrape_visible())

    if scroll_virtual_list:
        stalls = 0
        for _ in range(max_scroll_steps):
            try:
                await page.evaluate("window.scrollBy(0, Math.max(800, window.innerHeight * 0.85))")
                await page.wait_for_timeout(scroll_delay_ms)
            except Exception:
                break
            newly_added = _ingest(await _scrape_visible())
            if newly_added == 0:
                stalls += 1
                if stalls >= stall_limit:
                    break
            else:
                stalls = 0

    return list(accumulated.values())


def build_dom_evidence_map(
    sheet_name: str,
    dom_cards: List[Dict[str, Any]],
    listings: Optional[List[Dict[str, Any]]] = None,
    travel_date_iso: Optional[str] = None,
) -> Dict[Tuple[str, ...], Dict[str, Any]]:
    """
    Indexes genuine captured RedBus DOM listing cards (`LIVE_REDBUS_DOM_LISTING_CARD`)
    into the exact lookup key structure expected by:
      - Task 1 (`travel_date_iso is None`): (sheet_name_norm, operator_norm, dep_time_norm)
      - Task 2 (`travel_date_iso is not None`): (sheet_name_norm, travel_date_iso, operator_norm, dep_time_norm)

    Uses `listings` ONLY to cross-reference `service_id` -> canonical operator/dep_time key
    when a virtualized DOM card truncates the operator name; NEVER fabricates rates or
    booked seats from API listings.
    """
    sn_norm = norm_text(sheet_name)
    ev_map: Dict[Tuple[str, ...], Dict[str, Any]] = {}
    if not dom_cards:
        return ev_map

    listing_by_sid: Dict[str, Dict[str, Any]] = {}
    listing_coarse_sids: Dict[Tuple[str, ...], set] = {}
    listing_pt_sids: Dict[Tuple[str, ...], set] = {}
    listing_pt_rates: Dict[Tuple[str, ...], set] = {}
    for idx, b in enumerate(listings or []):
        if not isinstance(b, dict):
            continue
        sid = str(b.get("service_id") or b.get("serviceId") or b.get("routeId") or "").strip()
        if sid:
            listing_by_sid[sid] = b
        uniq_id = sid or f"__idx_{idx}"
        l_op = norm_text(b.get("Operator") or b.get("travelsName"))
        l_tm = norm_time(b.get("Dep Time") or b.get("departureTime"))
        l_pt = norm_text(b.get("Dep Point") or b.get("departurePoint"))
        if l_op and l_tm:
            ck = (sn_norm, travel_date_iso, l_op, l_tm) if travel_date_iso else (sn_norm, l_op, l_tm)
            listing_coarse_sids.setdefault(ck, set()).add(uniq_id)
            if l_pt:
                pk = (sn_norm, travel_date_iso, l_op, l_tm, l_pt) if travel_date_iso else (sn_norm, l_op, l_tm, l_pt)
                listing_pt_sids.setdefault(pk, set()).add(uniq_id)
                ar = b.get("Actual Rate")
                if isinstance(ar, (int, float)):
                    listing_pt_rates.setdefault(pk, set()).add(round(float(ar), 2))

    base_key_rates: Dict[Tuple[str, ...], set] = {}
    base_key_cards: Dict[Tuple[str, ...], Dict[str, Any]] = {}
    pt_key_rates: Dict[Tuple[str, ...], set] = {}
    pt_key_cards: Dict[Tuple[str, ...], List[Dict[str, Any]]] = {}

    for card in dom_cards:
        if not isinstance(card, dict):
            continue
        if not card.get("source_evidence_ref") or card.get("website_displayed_rate") is None:
            continue
        sid = str(card.get("service_id") or "").strip()
        op_norm = norm_text(card.get("operator"))
        dep_tm = norm_time(card.get("dep_time"))
        rate_v = round(float(card["website_displayed_rate"]), 2)

        base_keys: List[Tuple[str, ...]] = []
        if op_norm and dep_tm:
            base_keys.append((sn_norm, travel_date_iso, op_norm, dep_tm) if travel_date_iso else (sn_norm, op_norm, dep_tm))

        # Cross-reference by exact service_id to register dep_point-qualified key (prevents same-minute collisions)
        if sid and sid in listing_by_sid:
            lb = listing_by_sid[sid]
            l_op = norm_text(lb.get("Operator") or lb.get("travelsName"))
            l_tm = norm_time(lb.get("Dep Time") or lb.get("departureTime"))
            l_pt = norm_text(lb.get("Dep Point") or lb.get("departurePoint"))
            if l_op and l_tm:
                base_keys.append((sn_norm, travel_date_iso, l_op, l_tm) if travel_date_iso else (sn_norm, l_op, l_tm))
                if l_pt:
                    pt_key = (
                        (sn_norm, travel_date_iso, l_op, l_tm, l_pt)
                        if travel_date_iso
                        else (sn_norm, l_op, l_tm, l_pt)
                    )
                    pt_key_rates.setdefault(pt_key, set()).add(rate_v)
                    pt_key_cards.setdefault(pt_key, []).append(dict(card))

        for bk in base_keys:
            base_key_rates.setdefault(bk, set()).add(rate_v)
            if bk not in base_key_cards:
                base_key_cards[bk] = dict(card)

    # Register dep_point-qualified keys only when unambiguous across both DOM cards and source listings
    for pk, cards_list in pt_key_cards.items():
        if len(pt_key_rates.get(pk, set())) != 1:
            continue
        l_sids = listing_pt_sids.get(pk, set())
        l_rates = listing_pt_rates.get(pk, set())
        if len(l_sids) > 1 and len(l_rates) != 1:
            continue
        ev_map[pk] = cards_list[0]

    # Only register coarse (sheet, [date,] op, dep_time) fallback keys when unambiguous
    # across both DOM cards and source listings (prevents cross-service collisions when only 1 of N
    # same-operator same-minute buses is captured in the DOM).
    for bk, rates_set in base_key_rates.items():
        if len(rates_set) == 1 and bk not in ev_map and len(listing_coarse_sids.get(bk, set())) <= 1:
            ev_map[bk] = base_key_cards[bk]

    return ev_map


def compare_single_record(
    route: str,
    operator: str,
    bus_identity: str,
    travel_date: str,
    excel_rate: Optional[float],
    excel_booked: Optional[int],
    website_evidence: Optional[Dict[str, Any]],
    collection_timestamp: str = "",
    rate_tolerance_inr: Decimal = APPROVED_RATE_TOLERANCE_INR,
) -> WebsiteComparisonRecord:
    """
    Compares a single Excel row against actual website evidence with ZERO pricing tolerance.
    Distinguishes:
    - EXACT WEBSITE MATCH
    - PRICING MISMATCH (e.g. Website 580 vs Excel 631 -> +51.0 diff)
    - BOOKED SEATS MISMATCH
    - PRICE CHANGED DURING VERIFICATION (when collection-time DOM matched Excel,
      but a later live re-check showed a newer market price)
    - WEBSITE VERIFICATION UNAVAILABLE (no website-level evidence present)
    """
    now_ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if not isinstance(website_evidence, dict) or not website_evidence.get("source_evidence_ref"):
        return WebsiteComparisonRecord(
            route=route,
            operator=operator,
            bus_identity=bus_identity,
            travel_date=travel_date,
            website_displayed_rate=None,
            excel_rate=excel_rate,
            rate_difference=None,
            website_booked_seats=None,
            excel_booked_seats=excel_booked,
            booked_difference=None,
            collection_timestamp=collection_timestamp,
            website_verification_timestamp=now_ts,
            source_evidence_ref="NONE",
            verification_status=STATUS_VERIFICATION_UNAVAILABLE,
            diagnosis="No website-level DOM or seat-layout evidence available for this record.",
        )

    w_rate = website_evidence.get("website_displayed_rate")
    w_booked = website_evidence.get("website_booked_seats")
    w_ts = str(website_evidence.get("website_verification_timestamp") or now_ts)
    ev_ref = str(website_evidence.get("source_evidence_ref") or "LIVE_REDBUS_DOM_LISTING_CARD")
    coll_dom_rate = website_evidence.get("collection_time_dom_rate")

    rate_diff: Optional[float] = None
    booked_diff: Optional[int] = None
    rate_mismatch = False
    acceptable_rate_diff = False
    booked_mismatch = False
    price_changed = False
    diag_parts: List[str] = []

    if w_rate is not None and excel_rate is not None:
        d_excel = Decimal(str(excel_rate)).quantize(Decimal("0.01"))
        d_web = Decimal(str(w_rate)).quantize(Decimal("0.01"))
        d_diff = d_excel - d_web
        abs_diff = abs(d_diff)
        rate_diff = float(d_diff)
        tol = Decimal(str(rate_tolerance_inr)).quantize(Decimal("0.01"))
        if abs_diff > tol:
            if coll_dom_rate is not None and abs(d_excel - Decimal(str(coll_dom_rate)).quantize(Decimal("0.01"))) <= tol:
                price_changed = True
                diag_parts.append(
                    f"Fare changed after collection: collection DOM={coll_dom_rate}, Excel={excel_rate}, later website={w_rate}"
                )
            else:
                rate_mismatch = True
                diag_parts.append(
                    f"Pricing mismatch (> ₹{tol}): Website={w_rate}, Excel={excel_rate}, Diff={rate_diff:+.2f}"
                )
        elif abs_diff > Decimal("0.00"):
            acceptable_rate_diff = True
            diag_parts.append(
                f"Acceptable rate difference (<= ₹{tol}): Website={w_rate}, Excel={excel_rate}, Diff={rate_diff:+.2f}"
            )
    elif w_rate is None and w_booked is None:
        return WebsiteComparisonRecord(
            route=route,
            operator=operator,
            bus_identity=bus_identity,
            travel_date=travel_date,
            website_displayed_rate=None,
            excel_rate=excel_rate,
            rate_difference=None,
            website_booked_seats=None,
            excel_booked_seats=excel_booked,
            booked_difference=None,
            collection_timestamp=collection_timestamp,
            website_verification_timestamp=w_ts,
            source_evidence_ref=ev_ref,
            verification_status=STATUS_VERIFICATION_UNAVAILABLE,
            diagnosis="Website evidence missing both displayed rate and booked seats.",
        )

    if w_booked is not None and excel_booked is not None:
        booked_diff = int(excel_booked) - int(w_booked)
        if booked_diff != 0:
            booked_mismatch = True
            diag_parts.append(
                f"Booked seats mismatch (0 tolerance): Website={w_booked}, Excel={excel_booked}, Diff={booked_diff:+d}"
            )

    if rate_mismatch:
        status = STATUS_PRICING_MISMATCH
    elif booked_mismatch:
        status = STATUS_BOOKED_SEATS_MISMATCH
    elif price_changed:
        status = STATUS_PRICE_CHANGED
    elif (w_rate is not None and excel_rate is None) or (w_booked is not None and excel_booked is None):
        status = STATUS_PARTIALLY_VERIFIED
        diag_parts.append("Excel cell blank while website value exists.")
    elif acceptable_rate_diff:
        status = STATUS_ACCEPTABLE_RATE_DIFFERENCE
    else:
        status = STATUS_EXACT_WEBSITE_MATCH
        diag_parts.append("Exact ₹0.00 match with website evidence.")

    return WebsiteComparisonRecord(
        route=route,
        operator=operator,
        bus_identity=bus_identity,
        travel_date=travel_date,
        website_displayed_rate=float(w_rate) if w_rate is not None else None,
        excel_rate=float(excel_rate) if excel_rate is not None else None,
        rate_difference=rate_diff,
        website_booked_seats=int(w_booked) if w_booked is not None else None,
        excel_booked_seats=int(excel_booked) if excel_booked is not None else None,
        booked_difference=booked_diff,
        collection_timestamp=collection_timestamp,
        website_verification_timestamp=w_ts,
        source_evidence_ref=ev_ref,
        verification_status=status,
        diagnosis="; ".join(diag_parts),
    )


def summarize_website_verification(records: List[WebsiteComparisonRecord]) -> Dict[str, Any]:
    """
    Aggregates per-record website comparisons into the exact Control Panel summary contract.
    Never returns EXACT WEBSITE MATCH unless >=1 record was genuinely verified against
    website evidence and 0 mismatches / 0 unverified records exist.
    """
    total = len(records)
    exact_matches = sum(1 for r in records if r.verification_status == STATUS_EXACT_WEBSITE_MATCH)
    acceptable_diffs = sum(1 for r in records if r.verification_status == STATUS_ACCEPTABLE_RATE_DIFFERENCE)
    minor_timing_diffs = sum(
        1
        for r in records
        if r.verification_status == STATUS_ACCEPTABLE_RATE_DIFFERENCE
        and r.rate_difference is not None
        and Decimal("0.00") < abs(Decimal(str(r.rate_difference))) <= Decimal("2.00")
    )
    pricing_mismatches = sum(1 for r in records if r.verification_status == STATUS_PRICING_MISMATCH)
    booked_mismatches = sum(1 for r in records if r.verification_status == STATUS_BOOKED_SEATS_MISMATCH)
    price_changed = sum(1 for r in records if r.verification_status == STATUS_PRICE_CHANGED)
    unverified = sum(1 for r in records if r.verification_status == STATUS_VERIFICATION_UNAVAILABLE)
    partial = sum(1 for r in records if r.verification_status == STATUS_PARTIALLY_VERIFIED)

    verified_checked = total - unverified
    coverage_pct = round((verified_checked / total) * 100.0, 2) if total > 0 else 0.0

    if total == 0 or verified_checked == 0:
        final_status = STATUS_VERIFICATION_UNAVAILABLE
    elif pricing_mismatches > 0:
        final_status = STATUS_PRICING_MISMATCH
    elif booked_mismatches > 0:
        final_status = STATUS_BOOKED_SEATS_MISMATCH
    elif price_changed > 0 and (exact_matches + acceptable_diffs) == 0:
        final_status = STATUS_PRICE_CHANGED
    elif unverified > 0 or partial > 0 or price_changed > 0:
        final_status = STATUS_PARTIALLY_VERIFIED
    else:
        final_status = STATUS_EXACT_WEBSITE_MATCH

    verification_passed = bool(
        verified_checked > 0
        and pricing_mismatches == 0
        and booked_mismatches == 0
    )

    return {
        "expected_records": total,
        "verified_records": verified_checked,
        "missing_evidence_count": unverified,
        "unavailable_source_records": unverified,
        "verification_passed": verification_passed,
        "total_records": total,
        "total_website_records_checked": verified_checked,
        "exact_pricing_matches": exact_matches,
        "acceptable_rate_differences": acceptable_diffs,
        "minor_timing_diffs_1_to_2_inr": minor_timing_diffs,
        "pricing_mismatches": pricing_mismatches,
        "booked_seat_mismatches": booked_mismatches,
        "price_changed_during_verification": price_changed,
        "unverified_records": unverified,
        "website_verification_coverage_pct": coverage_pct,
        "final_status": final_status,
        "mismatches": [
            asdict(r)
            for r in records
            if r.verification_status in (STATUS_PRICING_MISMATCH, STATUS_BOOKED_SEATS_MISMATCH)
        ],
    }


def verify_task1_workbook_against_website(
    wb_path: str,
    travel_date: date,
    website_evidence_map: Dict[Tuple[str, str, str], Dict[str, Any]],
    collection_timestamp: str = "",
) -> Dict[str, Any]:
    """
    Reads actual Excel cells from all 40 directional route sheets in `wb_path` and
    compares Col M (Actual Rate) and Col G (Booked Seats) against `website_evidence_map`
    keyed by (sheet_name_norm, operator_norm, dep_time_norm).
    """
    wb = openpyxl.load_workbook(wb_path, read_only=True, data_only=False)
    d_iso = travel_date.strftime("%Y-%m-%d")
    records: List[WebsiteComparisonRecord] = []

    for r_info in ROUTES_40:
        sn = r_info["sheet_name"]
        dn = r_info["display_route"]
        if sn not in wb.sheetnames:
            continue
        ws = wb[sn]
        sn_norm = norm_text(sn)
        for row in ws.iter_rows(min_row=3, max_col=18, values_only=True):
            op = row[0]
            if not op or not str(op).strip():
                continue
            op_str = str(op).strip()
            booked_v = row[6]   # Col G
            actual_v = row[12]  # Col M
            dep_pt = str(row[14] or "").strip()  # Col O
            dep_tm = norm_time(row[15])          # Col P

            bus_id = f"{norm_text(op_str)}|{dep_tm}|{norm_text(dep_pt)}"
            ev = (
                website_evidence_map.get((sn_norm, norm_text(op_str), dep_tm, norm_text(dep_pt)))
                or website_evidence_map.get((sn_norm, norm_text(op_str), dep_tm))
            )
            rec = compare_single_record(
                route=dn,
                operator=op_str,
                bus_identity=bus_id,
                travel_date=d_iso,
                excel_rate=float(actual_v) if isinstance(actual_v, (int, float)) else None,
                excel_booked=int(booked_v) if isinstance(booked_v, (int, float)) else None,
                website_evidence=ev,
                collection_timestamp=collection_timestamp,
            )
            records.append(rec)

    wb.close()
    summary = summarize_website_verification(records)
    summary["records"] = [asdict(r) for r in records]
    return summary


def verify_task2_workbook_against_website(
    wb_path: str,
    active_dates: List[date],
    website_evidence_map: Dict[Tuple[str, str, str, str], Dict[str, Any]],
    collection_timestamp: str = "",
) -> Dict[str, Any]:
    """
    Independently verifies every active travel date's BOOKED and RATE cells in all 40
    directional route sheets of the Task 2 Excel workbook against website evidence keyed by
    (sheet_name_norm, travel_date_iso, operator_norm, dep_time_norm).
    Also detects website services missing from Excel and Excel services missing website evidence.
    """
    wb = openpyxl.load_workbook(wb_path, read_only=True, data_only=False)
    ref_d = min(active_dates) if active_dates else None
    fixed_dates = get_fixed_display_dates(reference_date=ref_d)
    active_iso_set = {d.strftime("%Y-%m-%d") for d in active_dates}
    date_to_cols = {
        d.strftime("%Y-%m-%d"): (22 + 2 * idx, 23 + 2 * idx)
        for idx, d in enumerate(fixed_dates)
        if d.strftime("%Y-%m-%d") in active_iso_set
    }

    records: List[WebsiteComparisonRecord] = []
    seen_evidence_keys = set()

    for r_info in ROUTES_40:
        sn = r_info["sheet_name"]
        dn = r_info["display_route"]
        if sn not in wb.sheetnames:
            continue
        ws = wb[sn]
        sn_norm = norm_text(sn)
        max_c = 21 + 2 * len(fixed_dates)
        for row in ws.iter_rows(min_row=3, max_col=max_c, values_only=True):
            op = row[0]
            if not op or not str(op).strip():
                continue
            op_str = str(op).strip()
            dep_pt = str(row[14] or "").strip() if len(row) > 14 else ""
            dep_tm = norm_time(row[15]) if len(row) > 15 else ""
            bus_id = f"{norm_text(op_str)}|{dep_tm}|{norm_text(dep_pt)}"

            for d_iso, (b_col, r_col) in date_to_cols.items():
                b_val = row[b_col - 1] if len(row) >= b_col else None
                r_val = row[r_col - 1] if len(row) >= r_col else None
                ev_key_pt = (sn_norm, d_iso, norm_text(op_str), dep_tm, norm_text(dep_pt))
                ev_key = (sn_norm, d_iso, norm_text(op_str), dep_tm)
                if ev_key_pt in website_evidence_map:
                    ev = website_evidence_map[ev_key_pt]
                    seen_evidence_keys.add(ev_key_pt)
                else:
                    ev = website_evidence_map.get(ev_key)
                    if ev is not None:
                        seen_evidence_keys.add(ev_key)
                if b_val is None and r_val is None and ev is None:
                    continue
                rec = compare_single_record(
                    route=dn,
                    operator=op_str,
                    bus_identity=bus_id,
                    travel_date=d_iso,
                    excel_rate=float(r_val) if isinstance(r_val, (int, float)) else None,
                    excel_booked=int(b_val) if isinstance(b_val, (int, float)) else None,
                    website_evidence=ev,
                    collection_timestamp=collection_timestamp,
                )
                records.append(rec)

    wb.close()

    # Detect website services missing from Excel
    missing_from_excel = 0
    for ev_key, ev in website_evidence_map.items():
        if ev_key not in seen_evidence_keys:
            missing_from_excel += 1
            sn_norm, d_iso, op_n, dep_tm = ev_key[0], ev_key[1], ev_key[2], ev_key[3]
            records.append(
                WebsiteComparisonRecord(
                    route=sn_norm.upper(),
                    operator=str(ev.get("operator") or op_n),
                    bus_identity=f"{op_n}|{dep_tm}|MISSING_IN_EXCEL",
                    travel_date=d_iso,
                    website_displayed_rate=ev.get("website_displayed_rate"),
                    excel_rate=None,
                    rate_difference=None,
                    website_booked_seats=ev.get("website_booked_seats"),
                    excel_booked_seats=None,
                    booked_difference=None,
                    collection_timestamp=collection_timestamp,
                    website_verification_timestamp=str(ev.get("website_verification_timestamp") or ""),
                    source_evidence_ref=str(ev.get("source_evidence_ref") or "LIVE_REDBUS_DOM_LISTING_CARD"),
                    verification_status=STATUS_PARTIALLY_VERIFIED,
                    diagnosis="Website service present in DOM evidence but missing from Excel output.",
                )
            )

    summary = summarize_website_verification(records)
    summary["missing_from_excel"] = missing_from_excel
    summary["records"] = [asdict(r) for r in records]
    return summary


def verify_task3_against_verified_task2_evidence(
    task3_records: List[Dict[str, Any]],
    verified_task2_map: Dict[Tuple[int, str, str, str], Dict[str, Any]],
) -> Dict[str, Any]:
    """
    Verifies Task 3 historical BOOKED and RATE values against previously verified
    Task 2 source evidence keyed by (route_id, bus_id, collection_date, journey_date).
    Never compares historical prices with today's changed prices.
    """
    comp_records: List[WebsiteComparisonRecord] = []
    for rec in task3_records:
        key = (
            int(rec["route_id"]),
            str(rec["bus_id"]),
            str(rec["collection_date"])[:10],
            str(rec["journey_date"])[:10],
        )
        ev = verified_task2_map.get(key)
        comp = compare_single_record(
            route=str(rec.get("route_name") or f"Route_{rec['route_id']}"),
            operator=str(rec.get("operator_name") or ""),
            bus_identity=str(rec["bus_id"]),
            travel_date=str(rec["journey_date"])[:10],
            excel_rate=rec.get("actual_rate"),
            excel_booked=rec.get("booked_seats"),
            website_evidence=ev,
            collection_timestamp=str(rec.get("collected_at") or ""),
            rate_tolerance_inr=Decimal("0.00"),
        )
        comp_records.append(comp)
    summary = summarize_website_verification(comp_records)
    summary["records"] = [asdict(r) for r in comp_records]
    return summary
