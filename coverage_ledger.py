"""
Permanent Route-Date Coverage Ledger & Targeted Missing Data Recovery Engine.

Implements Sections 7 and 8 of docs/PERMANENT_DATA_CONTRACT.md:
- Tracks every route-date combination with explicit, honest verification statuses.
- Never classifies an incomplete combination as COMPLETE_VERIFIED.
- Never classifies zero returned buses as VERIFIED_NO_SERVICES without valid source evidence.
- Identifies ONLY missing/failed targets for bounded targeted recovery without
  rerunning already-verified routes or overwriting verified records with blanks.
"""

from __future__ import annotations

import json
import os
from dataclasses import dataclass, asdict
from datetime import datetime
from typing import Any, Dict, List, Optional


# Exact approved Coverage Ledger statuses (Section 7)
LEDGER_COMPLETE_VERIFIED = "COMPLETE_VERIFIED"
LEDGER_VERIFIED_NO_SERVICES = "VERIFIED_NO_SERVICES"
LEDGER_PARTIAL_PAGINATION = "PARTIAL_PAGINATION"
LEDGER_PARTIAL_SEAT_LAYOUT_MISSING = "PARTIAL_SEAT_LAYOUT_MISSING"
LEDGER_RATE_MISSING = "RATE_MISSING"
LEDGER_RATE_MISMATCH = "RATE_MISMATCH"
LEDGER_SERVICE_IDENTITY_MISMATCH = "SERVICE_IDENTITY_MISMATCH"
LEDGER_RETRYABLE_FAILURE = "RETRYABLE_FAILURE"
LEDGER_SOURCE_UNAVAILABLE = "SOURCE_UNAVAILABLE"
LEDGER_EVIDENCE_MISSING = "EVIDENCE_MISSING"
LEDGER_NOT_VERIFIED = "NOT_VERIFIED"

ALL_LEDGER_STATUSES = (
    LEDGER_COMPLETE_VERIFIED,
    LEDGER_VERIFIED_NO_SERVICES,
    LEDGER_PARTIAL_PAGINATION,
    LEDGER_PARTIAL_SEAT_LAYOUT_MISSING,
    LEDGER_RATE_MISSING,
    LEDGER_RATE_MISMATCH,
    LEDGER_SERVICE_IDENTITY_MISMATCH,
    LEDGER_RETRYABLE_FAILURE,
    LEDGER_SOURCE_UNAVAILABLE,
    LEDGER_EVIDENCE_MISSING,
    LEDGER_NOT_VERIFIED,
)

RECOVERABLE_STATUSES = {
    LEDGER_PARTIAL_PAGINATION,
    LEDGER_PARTIAL_SEAT_LAYOUT_MISSING,
    LEDGER_RATE_MISSING,
    LEDGER_RETRYABLE_FAILURE,
    LEDGER_SOURCE_UNAVAILABLE,
}


@dataclass
class CoverageLedgerEntry:
    route_id: int
    route_name: str
    journey_date: str
    expected_source_count: Optional[int]
    retrieved_listing_count: int
    unique_service_count: int
    extracted_rates_count: int
    retrieved_seat_layouts_count: int
    written_excel_records_count: int
    missing_records_count: int
    rejected_records_count: int
    retry_count: int
    source_available: bool
    verification_status: str
    failure_reason: str = ""
    updated_at: str = ""
    private_expected_count: Optional[int] = None
    rtc_collapsed_count: int = 0
    duplicate_identities_count: int = 0
    future_services_discovered: int = 0
    website_dom_cards_captured: int = 0
    website_verification_status: str = ""


def extract_authoritative_inventory_counts(inner: Dict[str, Any]) -> Dict[str, Any]:
    """
    Extracts authoritative pagination inventory counts from RedBus searchResults JSON,
    correctly accounting for private vs RTC operator sections (`sectionInvCount`,
    `privateCount`, `rtcCount`, `rtcSections`/`rtcInventories`).

    When RTC sections are collapsed outside the main `inventories` array,
    `authoritative_expected_count` reflects the private paginated inventory count
    while transparently reporting `reported_total_count` and `rtc_collapsed_count`.
    """
    if not isinstance(inner, dict):
        return {
            "reported_total_count": 0,
            "private_count": None,
            "rtc_count": 0,
            "rtc_collapsed_count": 0,
            "section_inv_count": None,
            "authoritative_expected_count": 0,
        }

    meta = inner.get("metaData") if isinstance(inner.get("metaData"), dict) else {}
    invs = inner.get("inventories") if isinstance(inner.get("inventories"), list) else []

    def _as_nonneg_int(val: Any) -> Optional[int]:
        if val is None or isinstance(val, bool):
            return None
        try:
            iv = int(val)
            return iv if iv >= 0 else None
        except (TypeError, ValueError):
            return None

    reported_total = (
        _as_nonneg_int(inner.get("totalCount"))
        or _as_nonneg_int(meta.get("totalCount"))
        or len(invs)
    )

    private_count = (
        _as_nonneg_int(meta.get("privateCount"))
        if _as_nonneg_int(meta.get("privateCount")) is not None
        else _as_nonneg_int(inner.get("privateCount"))
    )
    rtc_count = (
        _as_nonneg_int(meta.get("rtcCount"))
        if _as_nonneg_int(meta.get("rtcCount")) is not None
        else _as_nonneg_int(inner.get("rtcCount"))
    )

    sec_raw = meta.get("sectionInvCount") if "sectionInvCount" in meta else inner.get("sectionInvCount")
    section_inv_count: Optional[int] = None
    if isinstance(sec_raw, dict):
        for pk in ("private", "PRIVATE", "privateCount", "nonRtc", "NON_RTC", "regular"):
            pv = _as_nonneg_int(sec_raw.get(pk))
            if pv is not None:
                if private_count is None:
                    private_count = pv
                section_inv_count = pv
                break
        for rk in ("rtc", "RTC", "rtcCount", "govt", "GOVT"):
            rv = _as_nonneg_int(sec_raw.get(rk))
            if rv is not None and rtc_count is None:
                rtc_count = rv
    else:
        section_inv_count = _as_nonneg_int(sec_raw)
        if private_count is None and section_inv_count is not None:
            private_count = section_inv_count

    rtc_sections = inner.get("rtcSections") or meta.get("rtcSections") or inner.get("rtcInventories") or []
    if rtc_count is None and isinstance(rtc_sections, list) and rtc_sections:
        sec_sum = sum(_as_nonneg_int(s.get("count") or s.get("busCount") or s.get("invCount")) or 0 for s in rtc_sections if isinstance(s, dict))
        rtc_count = sec_sum if sec_sum > 0 else len(rtc_sections)

    rtc_count_val = rtc_count or 0
    rtc_collapsed_count = 0
    if private_count is not None and reported_total >= private_count:
        rtc_collapsed_count = max(rtc_count_val, reported_total - private_count)
        authoritative_expected = private_count
    elif rtc_count_val > 0 and reported_total > rtc_count_val and isinstance(rtc_sections, list) and rtc_sections:
        rtc_collapsed_count = rtc_count_val
        authoritative_expected = max(0, reported_total - rtc_count_val)
    else:
        authoritative_expected = reported_total

    return {
        "reported_total_count": reported_total,
        "private_count": private_count,
        "rtc_count": rtc_count_val,
        "rtc_collapsed_count": rtc_collapsed_count,
        "section_inv_count": section_inv_count,
        "authoritative_expected_count": authoritative_expected,
    }


def detect_duplicate_bus_identities(listings: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    Detects duplicate Bus IDs / service_ids and exact composite identity collisions
    within a route-date listing batch without mutating input records.
    """
    seen_sids: Dict[str, int] = {}
    seen_composites: Dict[str, int] = {}
    duplicate_sids: List[str] = []
    duplicate_composites: List[str] = []

    for b in listings or []:
        if not isinstance(b, dict):
            continue
        sid = str(b.get("service_id") or b.get("serviceId") or b.get("Bus ID") or b.get("bus_id") or "").strip().lower()
        if sid and sid not in ("none", "null", "0", "-1", "n/a"):
            seen_sids[sid] = seen_sids.get(sid, 0) + 1
            if seen_sids[sid] == 2:
                duplicate_sids.append(sid)
        else:
            op = str(b.get("Operator") or b.get("travelsName") or "").strip().lower()
            tm = str(b.get("Dep Time") or b.get("departureTime") or "").strip()
            pt = str(b.get("Dep Point") or b.get("departurePoint") or "").strip().lower()
            comp = f"{op}|{tm}|{pt}"
            if op:
                seen_composites[comp] = seen_composites.get(comp, 0) + 1
                if seen_composites[comp] == 2:
                    duplicate_composites.append(comp)

    unique_count = len(seen_sids) + len(seen_composites)
    return {
        "total_listings": len(listings or []),
        "unique_identities": unique_count,
        "duplicate_service_ids": duplicate_sids,
        "duplicate_composites": duplicate_composites,
        "duplicate_count": len(duplicate_sids) + len(duplicate_composites),
    }


def classify_route_date_status(
    expected_source_count: Optional[int],
    retrieved_listing_count: int,
    extracted_rates_count: int,
    retrieved_seat_layouts_count: int,
    rate_mismatches: int = 0,
    identity_mismatches: int = 0,
    source_available: bool = True,
    source_response_valid: bool = True,
    website_evidence_verified: bool = False,
) -> str:
    """
    Deterministically assigns the exact Section 7 ledger status.
    Never classifies an incomplete combination as COMPLETE_VERIFIED.
    """
    if not source_available:
        return LEDGER_SOURCE_UNAVAILABLE
    if not source_response_valid:
        return LEDGER_RETRYABLE_FAILURE
    if retrieved_listing_count == 0:
        if expected_source_count == 0 and source_response_valid:
            return LEDGER_VERIFIED_NO_SERVICES
        return LEDGER_RETRYABLE_FAILURE
    if rate_mismatches > 0:
        return LEDGER_RATE_MISMATCH
    if identity_mismatches > 0:
        return LEDGER_SERVICE_IDENTITY_MISMATCH
    if expected_source_count is not None and retrieved_listing_count < expected_source_count:
        return LEDGER_PARTIAL_PAGINATION
    if extracted_rates_count < retrieved_listing_count:
        return LEDGER_RATE_MISSING
    if retrieved_seat_layouts_count < retrieved_listing_count:
        return LEDGER_PARTIAL_SEAT_LAYOUT_MISSING
    if not website_evidence_verified:
        return LEDGER_EVIDENCE_MISSING
    return LEDGER_COMPLETE_VERIFIED


class RouteDateCoverageLedger:
    """Tracks all route-date combinations and drives targeted missing-data recovery."""

    def __init__(self) -> None:
        self.entries: Dict[str, CoverageLedgerEntry] = {}

    def record(self, entry: CoverageLedgerEntry) -> None:
        key = f"{entry.route_id}_{entry.journey_date}"
        if not entry.updated_at:
            entry.updated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.entries[key] = entry

    def identify_recovery_targets(self, max_retries: int = 3) -> List[CoverageLedgerEntry]:
        """Returns ONLY incomplete/recoverable route-date combinations under retry budget."""
        targets: List[CoverageLedgerEntry] = []
        for entry in self.entries.values():
            if entry.verification_status in RECOVERABLE_STATUSES and entry.retry_count < max_retries:
                targets.append(entry)
        return sorted(targets, key=lambda e: (e.route_id, e.journey_date))

    def summary(self) -> Dict[str, Any]:
        counts: Dict[str, int] = {st: 0 for st in ALL_LEDGER_STATUSES}
        for e in self.entries.values():
            counts[e.verification_status] = counts.get(e.verification_status, 0) + 1
        total = len(self.entries)
        complete = counts[LEDGER_COMPLETE_VERIFIED] + counts[LEDGER_VERIFIED_NO_SERVICES]
        return {
            "total_combinations": total,
            "complete_verified": complete,
            "incomplete_combinations": total - complete,
            "status_counts": {k: v for k, v in counts.items() if v > 0},
        }

    def export_json(self, path: str) -> str:
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        payload = {
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "summary": self.summary(),
            "entries": [asdict(e) for e in self.entries.values()],
        }
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(payload, fh, indent=2)
        return os.path.abspath(path)


def merge_recovered_records(
    existing_records: List[Dict[str, Any]],
    recovered_records: List[Dict[str, Any]],
    key_fn=None,
) -> List[Dict[str, Any]]:
    """
    Safely merges recovered bus records into existing records:
    - Never overwrites a verified non-null Actual Rate or Booked Seats with None/blank.
    - Adds newly recovered services without creating duplicates.
    """
    if key_fn is None:
        key_fn = lambda b: (
            str(b.get("serviceId") or b.get("Bus ID") or "").strip().lower()
            or f"{str(b.get('Operator') or '').strip().lower()}|{str(b.get('Dep Time') or '').strip()}|{str(b.get('Dep Point') or '').strip().lower()}"
        )

    merged: Dict[str, Dict[str, Any]] = {}
    for rec in existing_records:
        merged[key_fn(rec)] = dict(rec)

    for rec in recovered_records:
        k = key_fn(rec)
        if k not in merged:
            merged[k] = dict(rec)
        else:
            cur = merged[k]
            for field, val in rec.items():
                if val is not None and cur.get(field) is None:
                    cur[field] = val
    return list(merged.values())
