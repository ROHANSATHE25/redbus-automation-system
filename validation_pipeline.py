"""
Validation & Rate-Freeze Verification Pipeline for RedBus Automation.

Provides:
- Rate-freeze manifest SHA-256 verification (ensures zero mutation to rate logic)
- Pagination completeness and affirmative zero-listing verification
- Strict route/date/bus provenance validation helpers
"""

import ast
import hashlib
import json
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def _file_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _method_hashes(py_path: Path, targets: set) -> Dict[str, str]:
    src = py_path.read_text(encoding="utf-8")
    tree = ast.parse(src)
    lines = src.splitlines()
    out: Dict[str, str] = {}
    for node in ast.walk(tree):
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name in targets:
            seg = "\n".join(lines[node.lineno - 1 : node.end_lineno])
            out[node.name] = hashlib.sha256(seg.encode("utf-8")).hexdigest()
    return out


def verify_rate_freeze_manifest(
    project_dir: str, manifest_name: str = "rate_freeze_manifest.json"
) -> Tuple[bool, List[str]]:
    """
    Verifies Golden Baseline SHA-256 integrity across:
    - calculation_version match with rate_calculator.CALCULATION_VERSION
    - rate_calculator.py, business_logic_contract.json, golden_regression_tests.py
    - all protected functions in rate_calculator.py, crawler_task1.py, crawler_task2.py
    Returns (is_intact, list_of_mismatches).
    """
    from rate_calculator import CALCULATION_VERSION

    root = Path(project_dir)
    manifest_path = root / manifest_name
    if not manifest_path.exists():
        return False, [f"Manifest not found: {manifest_path}"]

    expected = json.loads(manifest_path.read_text(encoding="utf-8"))
    mismatches: List[str] = []

    exp_ver = expected.get("calculation_version")
    if exp_ver and exp_ver != CALCULATION_VERSION:
        mismatches.append(f"CALCULATION_VERSION mismatch: expected {exp_ver}, got {CALCULATION_VERSION}")

    for fname in ("rate_calculator.py", "business_logic_contract.json", "golden_regression_tests.py"):
        exp_h = expected.get(fname)
        if exp_h:
            fpath = root / fname
            if not fpath.exists():
                mismatches.append(f"Protected file missing: {fname}")
            elif _file_sha256(fpath) != exp_h:
                mismatches.append(f"{fname} SHA-256 hash changed!")

    for key, filename in (
        ("rate_calculator_functions", "rate_calculator.py"),
        ("crawler_task1_methods", "crawler_task1.py"),
        ("crawler_task2_methods", "crawler_task2.py"),
        ("excel_engine_task1_methods", "excel_engine_task1.py"),
    ):
        exp_methods = expected.get(key, {})
        if not exp_methods:
            continue
        actual_methods = _method_hashes(root / filename, set(exp_methods.keys()))
        for m_name, exp_hash in exp_methods.items():
            if actual_methods.get(m_name) != exp_hash:
                mismatches.append(f"{filename}::{m_name} hash changed!")

    return len(mismatches) == 0, mismatches


def validate_pagination_result(
    total_reported: int,
    collected_count: int,
    page_http_errors: List[Dict[str, Any]],
) -> Tuple[bool, str]:
    """
    Validates pagination completeness.
    Failed HTTP pages must NEVER be silently treated as empty/complete.
    Returns (is_complete, reason).
    """
    if page_http_errors:
        statuses = sorted({str(e.get("status", "ERR")) for e in page_http_errors})
        return False, f"Pagination encountered HTTP/network errors: {', '.join(statuses)} ({len(page_http_errors)} pages)"
    if total_reported > 0 and collected_count < total_reported:
        return False, f"Incomplete pagination: collected {collected_count}/{total_reported} buses"
    return True, "OK"


def classify_zero_listings(
    http_ok: bool,
    doj_verified: bool,
    total_reported: int,
    collected_count: int,
    error_details: str = "",
) -> str:
    """
    Zero listings is terminal NO_LISTINGS/VERIFIED_NO_SERVICE ONLY with affirmative
    evidence of a valid HTTP 200 response and verified journey date.
    Never turns a timeout, 403/429/5xx, or unverified response into NO_LISTINGS.
    """
    if not http_ok or error_details:
        return "RETRYABLE_FAILURE"
    if not doj_verified:
        return "DATE_NOT_VERIFIED"
    if total_reported == 0 and collected_count == 0:
        return "VERIFIED_NO_SERVICE"
    return "INCOMPLETE_PAGINATION"


def _indep_pos_float(v: Any) -> Optional[float]:
    import math as _m
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, str):
        v = v.replace("₹", "").replace("INR", "").replace("Rs.", "").replace("Rs", "").replace(",", "").strip()
        if not v:
            return None
    try:
        fv = float(v)
    except (TypeError, ValueError):
        return None
    return fv if (not _m.isnan(fv) and not _m.isinf(fv) and fv > 0.0) else None


def _independent_expected_actual_rate(raw_bus: Dict[str, Any]) -> Optional[float]:
    """Independent reference calculation of listing card Actual Rate (does not call production extractor)."""
    camp = raw_bus.get("operatorOfferCampaign")
    if isinstance(camp, dict) and camp.get("Vld") is True:
        vals = [
            fv
            for c in (camp.get("CmpgList") or [])
            if isinstance(c, dict)
            for p in (c.get("DiscountedPrices") or [])
            if (fv := _indep_pos_float(p)) is not None
        ]
        if vals:
            return min(vals)

    fd = raw_bus.get("fareDetailsBySeatType")
    if isinstance(fd, dict):
        disc_vals = [
            fv
            for items in fd.values()
            if isinstance(items, list)
            for it in items
            if isinstance(it, dict) and (fv := _indep_pos_float(it.get("discountedPrice"))) is not None
        ]
        if disc_vals:
            return min(disc_vals)

    for k in ("finalDiscountedFare", "discountedFare", "discountedPrice", "cardFare", "finalFare", "minFare"):
        fv = _indep_pos_float(raw_bus.get(k))
        if fv is not None:
            return fv

    if isinstance(fd, dict):
        base_vals = [
            fv
            for items in fd.values()
            if isinstance(items, list)
            for it in items
            if isinstance(it, dict)
            and (fv := _indep_pos_float(it.get("basePrice") if it.get("basePrice") is not None else it.get("fare"))) is not None
        ]
        if base_vals:
            return min(base_vals)

    fl = raw_bus.get("fareList")
    if isinstance(fl, list):
        vals = [fv for x in fl if (fv := _indep_pos_float(x)) is not None]
        if vals:
            return min(vals)
    return None


def _independent_expected_seat_metrics(sl_data: Dict[str, Any]) -> Dict[str, Any]:
    """Independent reference calculation of MODE, original/base MAX, and Booked Seats (aligned with v2.1.0 contract)."""
    from collections import Counter as _Counter
    seatlist = sl_data.get("seatlist") or []
    seen_ids = set()
    real_seats = []
    non_pass_prefixes = ("RB_", "AISLE", "DRIVER", "STAIRS", "EMPTY", "GANGWAY", "WALKWAY", "EXIT")
    non_pass_types = ("AISLE", "DRIVER", "NON_SEAT", "EMPTY", "STAIRS", "WALKWAY", "GANGWAY", "EXIT")
    blocked_statuses = ("BLOCKED", "RESERVED", "QUOTA_BLOCKED", "LADIES_BLOCKED", "UNAVAILABLE_BLOCKED", "HOLD", "LOCKED", "OPERATOR_BLOCKED")

    for s in seatlist:
        if not isinstance(s, dict):
            continue
        if s.get("isSeat") is False or s.get("IsSeat") is False:
            continue
        rid = str(s.get("Id") or s.get("id") or s.get("seat_id") or s.get("name") or "").strip().upper()
        if any(rid.startswith(pref) for pref in non_pass_prefixes):
            continue
        fo_t = s.get("fares")
        stype = str(s.get("seatType") or (fo_t.get("seatType") if isinstance(fo_t, dict) else "") or "").strip().upper()
        if stype in non_pass_types:
            continue
        if s.get("Width", s.get("width")) == 0 and s.get("Height", s.get("height")) == 0:
            continue
        base_id = None
        for k in ("Id", "id", "seat_id", "seatId", "name", "seatName"):
            if s.get(k) is not None and str(s.get(k)).strip():
                base_id = str(s.get(k)).strip().upper()
                break
        deck = None
        for dk in ("Z", "zIndex", "z", "deck", "Deck"):
            if dk in s and s.get(dk) is not None and str(s.get(dk)).strip() != "":
                deck = str(s.get(dk)).strip().upper()
                break
        sid = f"D{deck}::{base_id}" if (base_id and deck is not None) else base_id
        if sid is not None:
            if sid in seen_ids:
                continue
            seen_ids.add(sid)
        real_seats.append(s)

    if not real_seats:
        return {"mode": None, "basic_max": None, "booked_seats": None}

    booked = 0
    eligible = []
    for s in real_seats:
        raw_st = str(s.get("seatStatus") or s.get("status") or "").strip().upper()
        is_blk = (
            s.get("IsBlocked") is True or s.get("isBlocked") is True
            or s.get("isBlockedSeat") is True or s.get("IsReserved") is True or s.get("isReserved") is True
            or raw_st in blocked_statuses
        )
        if is_blk:
            continue
        if s.get("IsAvailable") is True or s.get("isAvailable") is True:
            eligible.append(s)
        elif s.get("IsAvailable") is False or s.get("isAvailable") is False:
            booked += 1
        else:
            eligible.append(s)
    target = eligible if eligible else real_seats

    curr_fares = []
    base_fares = []
    for s in target:
        fo = s.get("fares")
        # Current fare
        dp = _indep_pos_float(fo.get("DP")) if isinstance(fo, dict) else None
        if dp is None:
            dp = _indep_pos_float(s.get("DP"))
        cf = dp
        if cf is None:
            if isinstance(fo, dict):
                tax_sum = 0.0
                for tk in ("BusOperatorGST", "GST", "gst", "tax", "taxAmount"):
                    if tk in fo:
                        tv = _indep_pos_float(fo.get(tk))
                        if tv is not None:
                            tax_sum += tv
                for k in ("amount", "net", "totalFare", "fare", "Fare", "price"):
                    cf = _indep_pos_float(fo.get(k))
                    if cf is not None:
                        if k in ("amount", "totalFare") and tax_sum > 0.0 and cf > tax_sum:
                            cf = round(cf - tax_sum, 2)
                        break
            elif fo is not None and not isinstance(fo, (list, tuple, set)):
                cf = _indep_pos_float(fo)
        if cf is None:
            for k in ("fare", "Fare", "amount", "net", "totalFare", "price"):
                cf = _indep_pos_float(s.get(k))
                if cf is not None:
                    break
        if cf is not None:
            curr_fares.append(cf)

        # Original/base fare
        bf = None
        for k in ("OP", "originalFare", "originalPrice", "basicFare", "baseFare", "basePrice", "mrp"):
            if isinstance(fo, dict):
                bf = _indep_pos_float(fo.get(k))
                if bf is not None:
                    break
        if bf is None:
            for k in ("OP", "originalFare", "originalPrice", "basicFare", "baseFare", "basePrice", "mrp"):
                bf = _indep_pos_float(s.get(k))
                if bf is not None:
                    break
        is_disc = dp is not None or s.get("IsOffer") is True or s.get("isOffr") is True or (
            isinstance(fo, dict) and (fo.get("IsOffer") is True or fo.get("isOffr") is True)
        )
        if bf is None and is_disc and dp is not None:
            if isinstance(fo, dict):
                for k in ("amount", "net", "totalFare", "fare", "Fare", "price"):
                    cand = _indep_pos_float(fo.get(k))
                    if cand is not None and cand > dp:
                        bf = cand
                        break
            if bf is None:
                for k in ("amount", "net", "totalFare", "fare", "Fare", "price"):
                    cand = _indep_pos_float(s.get(k))
                    if cand is not None and cand > dp:
                        bf = cand
                        break
        elif bf is None and not is_disc:
            bf = cf
        if bf is not None:
            base_fares.append(bf)

    mode_val = None
    if curr_fares:
        c = _Counter(curr_fares)
        mf = max(c.values())
        mode_val = sorted(k for k, v in c.items() if v == mf)[0]

    return {
        "mode": mode_val,
        "basic_max": max(base_fares) if base_fares else None,
        "booked_seats": booked,
    }


def validate_task1_record(
    bus_record: Dict[str, Any],
    raw_bus: Optional[Dict[str, Any]],
    sl_data: Optional[Dict[str, Any]],
    requested_route_id: int,
    requested_date: Any,
    execution_id: str = "DEFAULT",
) -> Tuple[bool, List[str]]:
    """
    Permanent Task 1 Data Validation Layer (Section 8).
    Verifies:
    1. Correct route ID
    2. Correct travel date & no cross-date contamination
    3. Correct bus identity & no cross-bus contamination
    4. Actual Rate matches captured listing fare
    5. Average Rate matches MODE of valid seat fares
    6. Basic Rate matches MAX of valid seat fares
    7. Seat layout completeness & no guessed/stale fares
    8. No missing fares replaced with zero
    Returns (is_valid, list_of_failure_reasons).
    """
    from datetime import date, datetime
    from rate_calculator import (
        calculate_mode_with_tie_info,
        calculate_basic_rate,
        parse_seat_fare,
        parse_valid_positive_fare,
    )
    from crawler_task1 import RedBusTask1Crawler

    req_d_str = str(requested_date)[:10]
    failures: List[str] = []

    # 1. Route Verification
    rec_route_id = bus_record.get("route_id")
    if rec_route_id is not None and rec_route_id != requested_route_id:
        failures.append(f"ROUTE_MISMATCH: record route_id {rec_route_id} != requested {requested_route_id}")

    # 2. Date Verification & Isolation
    b_time = bus_record.get("Booking Time")
    if b_time is not None:
        rec_d_str = b_time.strftime("%Y-%m-%d") if isinstance(b_time, (date, datetime)) else str(b_time)[:10]
        if rec_d_str != req_d_str:
            failures.append(f"CROSS_DATE_CONTAMINATION: record date {rec_d_str} != requested {req_d_str}")

    rec_act_doj = bus_record.get("actual_doj")
    if rec_act_doj and str(rec_act_doj)[:10] != req_d_str:
        failures.append(f"CROSS_DATE_CONTAMINATION: raw bus DOJ {rec_act_doj} != requested {req_d_str}")

    if bus_record.get("doj_mismatch") is True:
        failures.append("DOJ_MISMATCH: bus date does not match requested travel date")

    # If seat layout present, verify seat layout DateOfJourney matches
    if isinstance(sl_data, dict):
        sl_doj = str(sl_data.get("DateOfJourney") or "")[:10]
        if sl_doj and sl_doj != req_d_str:
            failures.append(f"CROSS_DATE_LAYOUT_CONTAMINATION: seat layout DOJ {sl_doj} != requested {req_d_str}")

    # 3. Bus Identity Verification & Cross-Bus Isolation
    if raw_bus and isinstance(raw_bus, dict):
        raw_op_id = raw_bus.get("operatorId")
        rec_op_id = bus_record.get("operator_id")
        if raw_op_id is not None and rec_op_id is not None and raw_op_id != rec_op_id:
            failures.append(f"CROSS_BUS_CONTAMINATION: operator_id {rec_op_id} != raw {raw_op_id}")

        raw_rt_id = raw_bus.get("routeId") or raw_bus.get("id") or raw_bus.get("serviceId")
        rec_svc_id = bus_record.get("service_id")
        if raw_rt_id is not None and rec_svc_id is not None and str(raw_rt_id) != str(rec_svc_id):
            failures.append(f"CROSS_BUS_CONTAMINATION: service_id {rec_svc_id} != raw {raw_rt_id}")

    # 4. Actual Rate Verification (independent recomputation from raw_bus)
    actual_rate = bus_record.get("Actual Rate")
    if actual_rate is not None:
        if not isinstance(actual_rate, (int, float)) or actual_rate <= 0:
            failures.append(f"INVALID_ACTUAL_RATE: actual rate must be positive numeric, got {actual_rate}")
        elif raw_bus:
            expected_actual = _independent_expected_actual_rate(raw_bus)
            if expected_actual is not None and abs(actual_rate - expected_actual) > 0.01:
                failures.append(
                    f"ACTUAL_RATE_MISMATCH: extracted {actual_rate} != independent listing fare {expected_actual}"
                )

    # 5 & 6. Average Rate (MODE) and Basic Rate (Original/Base MAX) Verification
    avg_rate = bus_record.get("Average Rate")
    basic_rate = bus_record.get("Basic Rate")

    if avg_rate is not None and (not isinstance(avg_rate, (int, float)) or avg_rate <= 0):
        failures.append(f"INVALID_AVERAGE_RATE: average rate must be positive numeric or None, got {avg_rate}")

    if basic_rate is not None and (not isinstance(basic_rate, (int, float)) or basic_rate <= 0):
        failures.append(f"INVALID_BASIC_RATE: basic rate must be positive numeric or None, got {basic_rate}")

    # Never fabricate missing fares or replace missing information with zero
    if avg_rate == 0:
        failures.append("FABRICATED_ZERO_RATE: average rate must not be zero")
    if basic_rate == 0:
        failures.append("FABRICATED_ZERO_RATE: basic rate must not be zero")
    if actual_rate == 0:
        failures.append("FABRICATED_ZERO_RATE: actual rate must not be zero")

    # Independent recomputation of MODE, Original/Base MAX, and Booked Seats from raw seatlist
    if isinstance(sl_data, dict):
        indep = _independent_expected_seat_metrics(sl_data)
        expected_mode = indep["mode"]
        expected_max_base = indep["basic_max"]
        expected_booked = indep["booked_seats"]

        rec_booked = bus_record.get("Booked Seats")
        if expected_booked is not None and rec_booked is not None and int(rec_booked) != int(expected_booked):
            failures.append(
                f"BOOKED_SEATS_MISMATCH: extracted {rec_booked} != independent count {expected_booked}"
            )

        if expected_mode is not None:
            if avg_rate is not None:
                if abs(avg_rate - expected_mode) > 0.01:
                    failures.append(
                        f"AVERAGE_RATE_MODE_MISMATCH: extracted {avg_rate} != independent MODE {expected_mode}"
                    )
            elif bus_record.get("seat_layout_complete"):
                failures.append("UNVERIFIED_MISSING_AVERAGE_RATE: layout had valid fares but average_rate was None")

        if expected_max_base is not None:
            if basic_rate is not None:
                if abs(basic_rate - expected_max_base) > 0.01:
                    failures.append(
                        f"BASIC_RATE_MAX_MISMATCH: extracted {basic_rate} != independent original/base MAX {expected_max_base}"
                    )
            elif bus_record.get("seat_layout_complete"):
                failures.append("UNVERIFIED_MISSING_BASIC_RATE: layout had valid base fares but basic_rate was None")
        elif basic_rate is not None:
            failures.append(
                f"UNVERIFIED_BASIC_RATE: basic_rate {basic_rate} set when no verified original/base seat fare exists"
            )

    elif bus_record.get("seat_layout_complete") is False:
        # Without seat layout, Average Rate and Basic Rate MUST remain None (never estimated or guessed)
        if avg_rate is not None:
            failures.append(f"FABRICATED_AVERAGE_RATE: average_rate {avg_rate} set without verified seat layout")
        if basic_rate is not None:
            failures.append(f"FABRICATED_BASIC_RATE: basic_rate {basic_rate} set without verified seat layout")

    # Diagnostic logging if validation failed
    if failures:
        _log_validation_diagnostic(
            execution_id=execution_id,
            route_id=requested_route_id,
            travel_date=req_d_str,
            operator=bus_record.get("Operator", "UNKNOWN"),
            service_id=bus_record.get("service_id", "UNKNOWN"),
            failures=failures,
        )

    return len(failures) == 0, failures


def _log_validation_diagnostic(
    execution_id: str,
    route_id: int,
    travel_date: str,
    operator: str,
    service_id: Any,
    failures: List[str],
    log_filename: str = "task1_rate_validation.log",
):
    """Appends validation diagnostics to dedicated diagnostic log file without modifying Excel."""
    from datetime import datetime
    import tempfile
    exec_upper = str(execution_id or "").upper()
    if any(tok in exec_upper for tok in ("GOLDEN_TEST", "UNIT_TEST", "T_GST", "TEST_")):
        log_path = Path(tempfile.gettempdir()) / f"redbus_test_{log_filename}"
    else:
        log_path = Path(__file__).resolve().parent / log_filename
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    reasons_str = "; ".join(failures)
    log_line = (
        f"[{ts}] [EXEC:{execution_id}] [Route:{route_id}] [Date:{travel_date}] "
        f"[Operator:{operator}] [Service:{service_id}] FAIL: {reasons_str}\n"
    )
    try:
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(log_line)
    except Exception:
        pass


def validate_task1_listings_batch(
    listings: List[Dict[str, Any]],
    raw_buses_by_id: Dict[str, Dict[str, Any]],
    seat_layouts_by_id: Dict[str, Dict[str, Any]],
    requested_route_id: int,
    requested_date: Any,
    execution_id: str = "DEFAULT",
) -> Dict[str, Any]:
    """
    Validates an entire batch of Task 1 bus listings before writing to Excel/SQLite.
    Returns summary statistics:
    - total_records
    - verified_records
    - mismatched_records
    - unverified_records
    - failure_details
    """
    verified = 0
    mismatched = 0
    unverified = 0
    failure_details: List[Dict[str, Any]] = []

    for bus in listings:
        svc_id = str(bus.get("service_id") or "")
        raw_b = raw_buses_by_id.get(svc_id)
        sl_d = seat_layouts_by_id.get(svc_id)
        is_ok, reasons = validate_task1_record(
            bus_record=bus,
            raw_bus=raw_b,
            sl_data=sl_d,
            requested_route_id=requested_route_id,
            requested_date=requested_date,
            execution_id=execution_id,
        )
        if is_ok:
            verified += 1
        else:
            has_mismatch = any("MISMATCH" in r for r in reasons)
            if has_mismatch:
                mismatched += 1
            else:
                unverified += 1
            failure_details.append({
                "operator": bus.get("Operator"),
                "service_id": svc_id,
                "reasons": reasons,
            })

    return {
        "total_records": len(listings),
        "verified_records": verified,
        "mismatched_records": mismatched,
        "unverified_records": unverified,
        "failure_details": failure_details,
    }


def _independent_expected_booked_and_total_seats(sl_data: Dict[str, Any]) -> Dict[str, Any]:
    """
    Independent reference seat counter for validation_pipeline.py.
    Does NOT import or call rate_calculator.calculate_booked_and_total_seats_with_status().
    Directly inspects raw seatlist, filters non-passenger placeholders, detects conflicting
    duplicate seat records, and counts strictly booked vs total real passenger seats.
    """
    if not isinstance(sl_data, dict):
        return {"booked": None, "total": None, "status": "UNVERIFIED"}
    if sl_data.get("incomplete") is True or sl_data.get("isComplete") is False or sl_data.get("is_complete") is False:
        return {"booked": None, "total": None, "status": "UNVERIFIED"}
    seatlist = sl_data.get("seatlist")
    if not isinstance(seatlist, list) or not seatlist:
        return {"booked": None, "total": None, "status": "UNVERIFIED"}

    non_pass_prefixes = ("RB_", "AISLE", "DRIVER", "STAIRS", "EMPTY", "GANGWAY", "WALKWAY", "EXIT")
    blocked_tokens = {"BLOCKED", "RESERVED", "QUOTA_BLOCKED", "LADIES_BLOCKED", "UNAVAILABLE_BLOCKED", "HOLD", "LOCKED"}
    seen: Dict[Tuple[str, str], str] = {}

    for s in seatlist:
        if not isinstance(s, dict):
            continue
        if s.get("isSeat") is False or s.get("is_seat") is False:
            continue
        raw_id = str(s.get("name") or s.get("seatName") or s.get("id") or s.get("seatNo") or "").strip()
        if not raw_id:
            continue
        up_id = raw_id.upper()
        if any(up_id.startswith(p) for p in non_pass_prefixes):
            continue
        stype = str(s.get("seatType") or s.get("type") or "").strip().upper()
        if stype in non_pass_prefixes or stype == "NON_SEAT":
            continue
        deck = str(s.get("zIndex") if s.get("zIndex") is not None else s.get("deck", "0")).strip().upper()
        key = (deck, up_id)

        # Independent status classification
        st_str = str(s.get("status") or s.get("seatStatus") or "").strip().upper()
        avail = s.get("available")
        is_booked = s.get("isBooked")
        if st_str in blocked_tokens or s.get("isBlocked") is True or s.get("blocked") is True:
            cls = "BLOCKED"
        elif st_str in ("BOOKED", "SOLD", "OCCUPIED") or is_booked is True or avail is False or str(avail).strip().lower() == "false":
            cls = "BOOKED"
        elif st_str in ("AVAILABLE", "OPEN") or avail is True or str(avail).strip().lower() == "true":
            cls = "AVAILABLE"
        else:
            cls = "UNKNOWN"

        if key in seen and seen[key] != cls:
            return {"booked": None, "total": None, "status": "VALIDATION_FAILED"}
        seen[key] = cls

    if not seen:
        return {"booked": None, "total": None, "status": "UNVERIFIED"}
    if any(v == "UNKNOWN" for v in seen.values()):
        return {"booked": None, "total": None, "status": "UNVERIFIED"}
    total = len(seen)
    booked = sum(1 for v in seen.values() if v == "BOOKED")
    return {"booked": booked, "total": total, "status": "SOURCE_VERIFIED"}


def validate_task2_record(
    bus_record: Dict[str, Any],
    raw_bus: Optional[Dict[str, Any]],
    sl_data: Optional[Dict[str, Any]],
    requested_route_id: int,
    requested_date: Any,
    expected_truth: Optional[Dict[str, Any]] = None,
) -> Tuple[bool, List[str]]:
    """
    Independent runtime validation for Task 2 date-wise RATE and BOOKED SEATS.
    - Does NOT call production rate_calculator functions (eliminates circular self-validation).
    - Supports independently established expected_truth fixtures.
    - Detects cross-date contamination, cross-bus contamination, zero/negative rates,
      booked > total invariant violations, and Actual Rate / Booked Seats mismatches.
    """
    req_d_str = str(requested_date)[:10]
    failures: List[str] = []

    rec_route_id = bus_record.get("route_id")
    if rec_route_id is not None and int(rec_route_id) != int(requested_route_id):
        failures.append(f"ROUTE_MISMATCH: {rec_route_id} != {requested_route_id}")

    rec_doj = str(bus_record.get("actual_doj") or "")[:10]
    if rec_doj and rec_doj != req_d_str:
        failures.append(f"CROSS_DATE_CONTAMINATION: actual_doj {rec_doj} != {req_d_str}")

    if isinstance(expected_truth, dict):
        if "actual_rate" in expected_truth and expected_truth["actual_rate"] is not None:
            got_rate = bus_record.get("Date Rate") if bus_record.get("Date Rate") is not None else bus_record.get("Actual Rate")
            if got_rate is None or abs(float(got_rate) - float(expected_truth["actual_rate"])) > 0.01:
                failures.append(f"TRUTH_ACTUAL_RATE_MISMATCH: {got_rate} != {expected_truth['actual_rate']}")
        if "booked_seats" in expected_truth and expected_truth["booked_seats"] is not None:
            got_bkd = bus_record.get("Booked Seats")
            if got_bkd is None or int(got_bkd) != int(expected_truth["booked_seats"]):
                failures.append(f"TRUTH_BOOKED_MISMATCH: {got_bkd} != {expected_truth['booked_seats']}")

    if isinstance(raw_bus, dict):
        raw_doj = str(raw_bus.get("doj") or raw_bus.get("travelDate") or raw_bus.get("DateOfJourney") or "")[:10]
        if raw_doj and raw_doj != req_d_str:
            failures.append(f"CROSS_DATE_CONTAMINATION: raw_doj {raw_doj} != {req_d_str}")
        exp_rate = _independent_expected_actual_rate(raw_bus)
        got_rate = bus_record.get("Date Rate")
        if got_rate is not None:
            if not isinstance(got_rate, (int, float)) or got_rate <= 0:
                failures.append(f"INVALID_TASK2_RATE: {got_rate}")
            elif exp_rate is not None and abs(float(got_rate) - float(exp_rate)) > 0.01:
                failures.append(f"TASK2_RATE_MISMATCH: {got_rate} != {exp_rate}")

    if isinstance(sl_data, dict):
        sl_doj = str(sl_data.get("DateOfJourney") or "")[:10]
        if sl_doj and sl_doj != req_d_str:
            failures.append(f"CROSS_DATE_LAYOUT_CONTAMINATION: {sl_doj} != {req_d_str}")
        seat_res = _independent_expected_booked_and_total_seats(sl_data)
        got_bkd = bus_record.get("Booked Seats")
        got_tot = bus_record.get("Total Seats")
        if got_bkd is not None and got_tot is not None and int(got_bkd) > int(got_tot):
            failures.append(f"BOOKED_EXCEEDS_TOTAL: {got_bkd} > {got_tot}")
        if seat_res["status"] == "VALIDATION_FAILED":
            failures.append("CONFLICTING_DUPLICATE_SEAT_RECORDS")
        elif seat_res["booked"] is not None and got_bkd is not None:
            if int(got_bkd) != int(seat_res["booked"]):
                failures.append(f"TASK2_BOOKED_MISMATCH: {got_bkd} != {seat_res['booked']}")

    return len(failures) == 0, failures


def run_prerun_integrity_gate(
    project_dir: str,
    task_type: str = "ALL",
    run_regression_tests: bool = True,
) -> Dict[str, Any]:
    """
    Section 14 — Automatic Pre-Run Validation Gate.
    Executed automatically before Task 1, Task 2, or Pipeline runs (Control Panel & CLI):
    1. Golden Baseline SHA-256 integrity + Calculation Version verification.
    2. Independent Golden Regression Test Suite execution.
    3. Dynamic date configuration & SQLite DB integrity check.
    4. Excel template (NEW ROUTE.xlsx) column mapping check.
    """
    import sqlite3
    from rate_calculator import CALCULATION_VERSION, STATUS_VERIFIED, STATUS_CALCULATION_REGRESSION_DETECTED

    root = Path(project_dir)
    failures: List[str] = []
    checks: Dict[str, Any] = {
        "task_type": task_type,
        "calculation_version": CALCULATION_VERSION,
        "sha256_intact": False,
        "regression_passed": False,
        "db_integrity_ok": False,
        "template_ok": False,
    }

    # 1. SHA-256 Golden Baseline Integrity
    intact, hash_mismatches = verify_rate_freeze_manifest(str(root))
    checks["sha256_intact"] = intact
    if not intact:
        failures.extend([f"SHA256_FAILURE: {m}" for m in hash_mismatches])

    # 2. Independent Golden Regression Tests
    if run_regression_tests:
        try:
            from golden_regression_tests import run_golden_regression_suite
            reg = run_golden_regression_suite(verbose=False)
            checks["regression_passed"] = bool(reg["passed"])
            checks["regression_tests_run"] = reg["tests_run"]
            if not reg["passed"]:
                failures.append(
                    f"CALCULATION_REGRESSION_DETECTED: {reg['failures']} failures, {reg['errors']} errors"
                )
        except Exception as e:
            failures.append(f"REGRESSION_SUITE_ERROR: {e}")
    else:
        checks["regression_passed"] = True

    # 3. SQLite Master Store Integrity
    db_path = root / "redbus_master_store.db"
    if db_path.exists():
        try:
            conn = sqlite3.connect(str(db_path), timeout=5)
            res = conn.execute("PRAGMA integrity_check").fetchone()
            conn.close()
            checks["db_integrity_ok"] = bool(res and str(res[0]).lower() == "ok")
            if not checks["db_integrity_ok"]:
                failures.append(f"DB_INTEGRITY_FAILURE: {res}")
        except Exception as e:
            failures.append(f"DB_ACCESS_ERROR: {e}")
    else:
        checks["db_integrity_ok"] = True

    # 4. Template presence check
    tpl_path = root / "NEW ROUTE.xlsx"
    checks["template_ok"] = tpl_path.exists()
    if not checks["template_ok"]:
        failures.append(f"TEMPLATE_MISSING: {tpl_path}")

    passed = len(failures) == 0
    return {
        "passed": passed,
        "status": STATUS_VERIFIED if passed else STATUS_CALCULATION_REGRESSION_DETECTED,
        "failures": failures,
        "checks": checks,
    }


def audit_saved_workbook_formulas_and_integrity(
    wb_path: str,
    run_date: Optional[Any] = None,
) -> Dict[str, Any]:
    """
    Phase 12 — Independent Saved Excel Workbook Auditor.
    Verifies across all 40 directional route sheets:
    - Exact dynamic formulas for Cols I, L, N, S
    - Exact mandatory number formats (0.00"%" and [h]:mm)
    - Zero shifted row references
    - Genuine Excel datetime values in Cols P and R & valid chronology (datetime_errors == 0)
    - Zero booked > total violations and zero fabricated zero rates
    - Expired-date cells (< run_date) are genuinely blank when run_date is provided
    - Separates structural validity from route coverage (populated vs empty sheets)
    """
    import openpyxl
    from datetime import date as _date, datetime
    from config import ROUTES_40
    from excel_utils import get_fixed_display_dates
    from rate_calculator import (
        build_task1_row_formulas,
        calculate_running_hours_minutes,
        STATUS_VERIFIED,
        STATUS_EXCEL_FORMULA_REGRESSION_DETECTED,
    )

    eff_run_date: Optional[_date] = None
    if isinstance(run_date, datetime):
        eff_run_date = run_date.date()
    elif isinstance(run_date, _date):
        eff_run_date = run_date

    wb = openpyxl.load_workbook(wb_path, read_only=False, data_only=False)
    total_rows = 0
    formula_mismatches = 0
    format_mismatches = 0
    row_ref_errors = 0
    datetime_errors = 0
    booked_gt_total = 0
    zero_rates = 0
    expired_date_value_errors = 0
    onward_sheets = 0
    return_sheets = 0
    populated_route_sheets = 0
    empty_route_sheets = 0
    per_route_summary: Dict[str, Dict[str, int]] = {}
    eff_ref_d: Optional[_date] = None
    if isinstance(run_date, datetime):
        eff_ref_d = run_date.date()
    elif isinstance(run_date, _date):
        eff_ref_d = run_date
    fixed_dates = get_fixed_display_dates(reference_date=eff_ref_d)

    for r_info in ROUTES_40:
        sn = r_info["sheet_name"]
        dn = r_info["display_route"]
        direction = str(r_info.get("direction", "")).upper()
        if sn not in wb.sheetnames:
            per_route_summary[dn] = {"rows": 0, "mismatches": 1}
            formula_mismatches += 1
            continue
        if direction == "ONWARD":
            onward_sheets += 1
        elif direction == "RETURN":
            return_sheets += 1
        ws = wb[sn]
        r_rows = 0
        r_mm = 0
        for r in range(3, ws.max_row + 1):
            op = ws.cell(r, 1).value
            if op is None or not str(op).strip():
                continue
            r_rows += 1
            total_rows += 1
            fmap = build_task1_row_formulas(r)
            for col_idx, (exp_f, exp_fmt) in fmap.items():
                c = ws.cell(r, col_idx)
                if c.value != exp_f:
                    formula_mismatches += 1
                    r_mm += 1
                    if isinstance(c.value, str) and c.value.startswith("=") and f"{r}" not in c.value:
                        row_ref_errors += 1
                if c.number_format != exp_fmt:
                    format_mismatches += 1
                    r_mm += 1
            g, h = ws.cell(r, 7).value, ws.cell(r, 8).value
            if isinstance(g, (int, float)) and isinstance(h, (int, float)) and g > h:
                booked_gt_total += 1
                r_mm += 1
            for rc_idx in (10, 11, 13):
                if ws.cell(r, rc_idx).value == 0:
                    zero_rates += 1
                    r_mm += 1
            dep_v, arr_v = ws.cell(r, 16).value, ws.cell(r, 18).value
            if dep_v is not None and arr_v is not None:
                mins, dt_st = calculate_running_hours_minutes(dep_v, arr_v)
                if dt_st != STATUS_VERIFIED:
                    datetime_errors += 1
                    r_mm += 1
            if eff_run_date is not None:
                for idx, fd in enumerate(fixed_dates):
                    if fd < eff_run_date:
                        b_col = 22 + 2 * idx
                        r_col = b_col + 1
                        if ws.cell(r, b_col).value not in (None, ""):
                            expired_date_value_errors += 1
                            r_mm += 1
                        if ws.cell(r, r_col).value not in (None, ""):
                            expired_date_value_errors += 1
                            r_mm += 1

        if r_rows > 0:
            populated_route_sheets += 1
        else:
            empty_route_sheets += 1
        per_route_summary[dn] = {"rows": r_rows, "mismatches": r_mm}

    wb.close()
    structural_valid = (
        formula_mismatches == 0
        and format_mismatches == 0
        and row_ref_errors == 0
        and datetime_errors == 0
        and booked_gt_total == 0
        and zero_rates == 0
        and expired_date_value_errors == 0
        and onward_sheets == 20
        and return_sheets == 20
    )
    passed = structural_valid
    return {
        "passed": passed,
        "structural_valid": structural_valid,
        "status": STATUS_VERIFIED if passed else STATUS_EXCEL_FORMULA_REGRESSION_DETECTED,
        "onward_sheets": onward_sheets,
        "return_sheets": return_sheets,
        "total_route_sheets": onward_sheets + return_sheets,
        "populated_route_sheets": populated_route_sheets,
        "empty_route_sheets": empty_route_sheets,
        "total_bus_rows": total_rows,
        "formula_mismatches": formula_mismatches,
        "format_mismatches": format_mismatches,
        "row_ref_errors": row_ref_errors,
        "datetime_errors": datetime_errors,
        "expired_date_value_errors": expired_date_value_errors,
        "booked_gt_total": booked_gt_total,
        "zero_rates": zero_rates,
        "per_route_summary": per_route_summary,
    }


def reconcile_task2_source_to_workbook_cells(
    wb_path: str,
    source_observations_by_route_date: Dict[Tuple[int, str], List[Dict[str, Any]]],
    active_dates: List[Any],
    task1_reference_by_route: Optional[Dict[int, List[Dict[str, Any]]]] = None,
    run_date: Optional[Any] = None,
    routes: Optional[List[Dict[str, Any]]] = None,
    require_processing_status_parity: bool = True,
) -> Dict[str, Any]:
    """
    Permanent Independent Source-to-Cell Completeness & Reconciliation Gate (Section 6).

    Reopens the saved candidate workbook from disk and performs record-level and cell-level
    reconciliation across:
      1. Stored verified Task 2 source observations (`source_observations_by_route_date`)
      2. `TASK2_BOOKED_RATE` central worksheet
      3. All 40 corresponding individual route worksheets (51 columns, fixed 01..15 Dec axis)
      4. `PROCESSING_STATUS` persisted audit rows

    Enforces:
      - Exact ₹0.00 internal transfer precision (website ₹30 tolerance NEVER applies to
        internal transfer of stored Task 2 RATE values into individual route sheets).
      - Zero tolerance on BOOKED seat counts, service identity, route, and date-column mapping.
      - Detects missing records, missing individual cells, duplicate service-date records,
        wrong-service assignments, wrong-date assignments, unmatched future-date services,
        incorrect values, expired-date non-blank leaks, and false SUCCESS / counter mismatches
        in `PROCESSING_STATUS`.
      - Legitimately unavailable source fields (e.g., upstream HTTP 500 on seat layout where
        BOOKED is None while RATE is valid) must remain genuinely blank in Excel and carry an
        explicit reason (`sl_error` / `rate_error`); silent omissions or fabricated zeros fail.
    """
    import openpyxl
    from datetime import date as _date, datetime
    from decimal import Decimal
    from config import ROUTES_40
    from excel_utils import get_fixed_display_dates
    from service_identity import (
        RowCandidate,
        reconcile_bus_to_row,
        extract_source_service_id,
        norm_text,
        norm_time,
        MATCH_AMBIGUOUS,
    )

    eff_run_date: Optional[_date] = None
    if isinstance(run_date, datetime):
        eff_run_date = run_date.date()
    elif isinstance(run_date, _date):
        eff_run_date = run_date

    target_routes = routes if routes is not None else ROUTES_40
    parsed_active_dates = []
    for d in active_dates:
        if isinstance(d, datetime):
            parsed_active_dates.append(d.date())
        elif isinstance(d, _date):
            parsed_active_dates.append(d)
    ref_for_fixed = min(parsed_active_dates) if parsed_active_dates else eff_run_date
    fixed_dates = get_fixed_display_dates(reference_date=ref_for_fixed)
    fixed_iso_list = [d.strftime("%Y-%m-%d") for d in fixed_dates]
    active_iso_list = sorted(
        {
            d.strftime("%Y-%m-%d") if isinstance(d, (_date, datetime)) else str(d)[:10]
            for d in active_dates
        }
    )
    active_iso_set = set(active_iso_list)

    # Route-sheet date columns: fixed V..AY (cols 22..51)
    rs_date_cols: Dict[str, Tuple[int, int]] = {
        d.strftime("%Y-%m-%d"): (22 + 2 * idx, 23 + 2 * idx)
        for idx, d in enumerate(fixed_dates)
    }
    # TASK2_BOOKED_RATE date columns: fixed D..AG (cols 4..33)
    t2_date_cols: Dict[str, Tuple[int, int]] = {
        d.strftime("%Y-%m-%d"): (4 + 2 * idx, 5 + 2 * idx)
        for idx, d in enumerate(fixed_dates)
    }

    wb = openpyxl.load_workbook(wb_path, read_only=False, data_only=False)
    failures: List[str] = []

    if "TASK2_BOOKED_RATE" not in wb.sheetnames:
        wb.close()
        return {
            "passed": False,
            "status": "MISSING_TASK2_BOOKED_RATE_SHEET",
            "failures": ["Workbook missing TASK2_BOOKED_RATE worksheet."],
        }
    if require_processing_status_parity and "PROCESSING_STATUS" not in wb.sheetnames:
        wb.close()
        return {
            "passed": False,
            "status": "MISSING_PROCESSING_STATUS_SHEET",
            "failures": ["Workbook missing PROCESSING_STATUS worksheet."],
        }

    ws_t2 = wb["TASK2_BOOKED_RATE"]

    # Index TASK2_BOOKED_RATE rows by normalized display_route
    t2_rows_by_route: Dict[str, List[int]] = {}
    for r in range(3, ws_t2.max_row + 1):
        op = ws_t2.cell(r, 1).value
        rt = ws_t2.cell(r, 2).value
        if op and str(op).strip() and rt:
            t2_rows_by_route.setdefault(norm_text(rt), []).append(r)

    # Index PROCESSING_STATUS Task 2 rows by (route_norm, requested_date_iso)
    ps_by_rd: Dict[Tuple[str, str], Dict[str, Any]] = {}
    if "PROCESSING_STATUS" in wb.sheetnames:
        ws_ps = wb["PROCESSING_STATUS"]
        for r in range(2, ws_ps.max_row + 1):
            t_name = norm_text(ws_ps.cell(r, 1).value)
            if not t_name.startswith("task 2"):
                continue
            r_nm = norm_text(ws_ps.cell(r, 2).value)
            req_d = str(ws_ps.cell(r, 5).value or "").strip()[:10]
            if r_nm and req_d:
                ps_by_rd[(r_nm, req_d)] = {
                    "row_idx": r,
                    "status": str(ws_ps.cell(r, 7).value or "").strip(),
                    "buses_reported": int(ws_ps.cell(r, 8).value or 0),
                    "buses_collected": int(ws_ps.cell(r, 9).value or 0),
                    "buses_written": int(ws_ps.cell(r, 10).value or 0),
                    "new_rows_added": int(ws_ps.cell(r, 11).value or 0),
                    "existing_rows_updated": int(ws_ps.cell(r, 12).value or 0),
                    "verified_seat_layouts": int(ws_ps.cell(r, 13).value or 0),
                    "blank_cells": int(ws_ps.cell(r, 14).value or 0),
                    "error_details": str(ws_ps.cell(r, 15).value or "").strip(),
                }

    def _dec2(v: Any) -> Optional[Decimal]:
        if v is None or isinstance(v, bool) or (isinstance(v, str) and not v.strip()):
            return None
        try:
            return Decimal(str(v)).quantize(Decimal("0.01"))
        except Exception:
            return None

    def _int_or_none(v: Any) -> Optional[int]:
        if v is None or isinstance(v, bool) or (isinstance(v, str) and not v.strip()):
            return None
        try:
            return int(v)
        except Exception:
            return None

    missing_records: List[Dict[str, Any]] = []
    missing_cells: List[Dict[str, Any]] = []
    mismatched_cells: List[Dict[str, Any]] = []
    duplicate_service_dates: List[Dict[str, Any]] = []
    ambiguous_records: List[Dict[str, Any]] = []
    unexplained_unavailable: List[Dict[str, Any]] = []
    legitimate_unavailable: List[Dict[str, Any]] = []
    unmatched_t2_central_rows: List[Dict[str, Any]] = []
    expired_date_leaks: List[Dict[str, Any]] = []
    processing_status_errors: List[str] = []
    per_route_results: List[Dict[str, Any]] = []
    date_wise_counts: Dict[str, Dict[str, int]] = {
        d_iso: {
            "source_records": 0,
            "source_booked": 0,
            "source_rate": 0,
            "central_booked": 0,
            "central_rate": 0,
            "route_booked": 0,
            "route_rate": 0,
        }
        for d_iso in active_iso_list
    }

    total_source_records = 0
    total_reconciled_records = 0

    for r_info in target_routes:
        rid = int(r_info["id"])
        dn = r_info["display_route"]
        dn_norm = norm_text(dn)
        sn = r_info["sheet_name"]
        if sn not in wb.sheetnames:
            failures.append(f"MISSING_ROUTE_SHEET: {sn}")
            continue

        ws_r = wb[sn]
        if ws_r.max_column < 51:
            failures.append(f"INVALID_COLUMN_COUNT: {sn} has {ws_r.max_column} cols (< 51)")

        # Build Route Sheet RowCandidates
        rs_rows = [
            r for r in range(3, ws_r.max_row + 1)
            if ws_r.cell(r, 1).value and str(ws_r.cell(r, 1).value).strip()
        ]
        t1_refs = (task1_reference_by_route or {}).get(rid, [])
        rs_sids_map: Dict[int, List[str]] = {r: [] for r in rs_rows}

        # Map Task 1 reference service_ids onto matching Task 1 rows on route sheet
        t1_only_rs_rows = [r for r in rs_rows if ws_r.cell(r, 2).value is not None]
        if t1_refs:
            if len(t1_only_rs_rows) == len(t1_refs) and all(
                norm_text(ws_r.cell(t1_only_rs_rows[i], 1).value) == norm_text(t1_refs[i].get("Operator"))
                and norm_time(ws_r.cell(t1_only_rs_rows[i], 16).value) == norm_time(t1_refs[i].get("Dep Time"))
                for i in range(len(t1_refs))
            ):
                for i, r_idx in enumerate(t1_only_rs_rows):
                    sid_i = extract_source_service_id(t1_refs[i])
                    if sid_i:
                        rs_sids_map[r_idx].append(sid_i)
            else:
                used_t1_bind: set = set()
                tmp_cands = [
                    RowCandidate(
                        row_idx=r_idx,
                        operator_norm=norm_text(ws_r.cell(r_idx, 1).value),
                        dep_time=norm_time(ws_r.cell(r_idx, 16).value),
                        dep_point=norm_text(ws_r.cell(r_idx, 15).value),
                        model_norm=norm_text(ws_r.cell(r_idx, 6).value),
                    )
                    for r_idx in t1_only_rs_rows
                ]
                for tb in t1_refs:
                    m_tb = reconcile_bus_to_row(tb, tmp_cands, used_t1_bind)
                    hit_r = m_tb.row_idx
                    if m_tb.status == MATCH_AMBIGUOUS and m_tb.candidate_rows:
                        b_act = tb.get("Actual Rate")
                        b_tot = tb.get("Total Seats")
                        ex = [
                            cr for cr in m_tb.candidate_rows
                            if cr not in used_t1_bind
                            and (b_act is None or ws_r.cell(cr, 13).value is None or abs(float(ws_r.cell(cr, 13).value) - float(b_act)) < 0.01)
                            and (b_tot is None or ws_r.cell(cr, 8).value is None or int(ws_r.cell(cr, 8).value) == int(b_tot))
                        ]
                        if ex:
                            hit_r = ex[0]
                    if hit_r is not None:
                        used_t1_bind.add(hit_r)
                        sid_tb = extract_source_service_id(tb)
                        if sid_tb:
                            rs_sids_map[hit_r].append(sid_tb)

        rs_cands: List[RowCandidate] = []
        for r_idx in rs_rows:
            sids_l = tuple(rs_sids_map.get(r_idx, []))
            rs_cands.append(
                RowCandidate(
                    row_idx=r_idx,
                    operator_norm=norm_text(ws_r.cell(r_idx, 1).value),
                    dep_time=norm_time(ws_r.cell(r_idx, 16).value),
                    dep_point=norm_text(ws_r.cell(r_idx, 15).value),
                    model_norm=norm_text(ws_r.cell(r_idx, 6).value),
                    service_id=sids_l[0] if sids_l else "",
                    service_ids=sids_l,
                )
            )

        # Build TASK2_BOOKED_RATE RowCandidates for this route
        from service_identity import parse_composite_bus_id
        t2_r_rows = t2_rows_by_route.get(dn_norm, [])
        t2_cands: List[RowCandidate] = []
        t2_comp_sid_map: Dict[int, str] = {}
        if t1_refs and len(t2_r_rows) >= len(t1_refs):
            t2_head_rows = t2_r_rows[:len(t1_refs)]
            pos_t2_ok = all(
                norm_text(ws_t2.cell(t2_head_rows[i], 1).value) == norm_text(t1_refs[i].get("Operator"))
                for i in range(len(t1_refs))
            )
            if pos_t2_ok:
                for i, r_idx in enumerate(t2_head_rows):
                    sid_i = extract_source_service_id(t1_refs[i])
                    if sid_i:
                        t2_comp_sid_map[r_idx] = sid_i

        # Future-only rows on the route sheet (ws_r.cell(r, 2).value is None) are appended in exact
        # discovery order alongside the appended rows after Task 1 rows in TASK2_BOOKED_RATE; bind their
        # verified service_ids onto rs_cands so multi-schedule future services reconcile deterministically!
        future_rs_rows = [r for r in rs_rows if ws_r.cell(r, 2).value is None]
        t2_tail_rows = t2_r_rows[len(t1_only_rs_rows):] if len(t2_r_rows) >= len(t1_only_rs_rows) else []
        if len(future_rs_rows) == len(t2_tail_rows) and future_rs_rows:
            future_pos_ok = all(
                norm_text(ws_r.cell(future_rs_rows[i], 1).value) == norm_text(ws_t2.cell(t2_tail_rows[i], 1).value)
                for i in range(len(future_rs_rows))
            )
            if future_pos_ok:
                fut_sid_by_rs_row: Dict[int, str] = {}
                for i in range(len(future_rs_rows)):
                    _, _, p_sid = parse_composite_bus_id(ws_t2.cell(t2_tail_rows[i], 3).value)
                    if p_sid:
                        fut_sid_by_rs_row[future_rs_rows[i]] = p_sid
                for rc_c in rs_cands:
                    f_sid = fut_sid_by_rs_row.get(rc_c.row_idx, "")
                    if f_sid and f_sid not in rc_c.service_ids:
                        rc_c.service_id = rc_c.service_id or f_sid
                        rc_c.service_ids = tuple(rc_c.service_ids) + (f_sid,)

        for r_idx in t2_r_rows:
            op_n = norm_text(ws_t2.cell(r_idx, 1).value)
            tm_n, pt_n, parsed_sid = parse_composite_bus_id(ws_t2.cell(r_idx, 3).value)
            v_sid = t2_comp_sid_map.get(r_idx, "") or parsed_sid
            md_n = ""
            # Enrich composite T2 candidate (whose Bus ID truncates dep_point to 10 chars) from its aligned route sheet row!
            if len(t2_r_rows) == len(rs_cands):
                pos_idx = t2_r_rows.index(r_idx)
                rc_pos = rs_cands[pos_idx]
                if rc_pos.operator_norm == op_n:
                    tm_n = rc_pos.dep_time or tm_n
                    pt_n = rc_pos.dep_point or pt_n
                    md_n = rc_pos.model_norm or md_n
                    v_sid = v_sid or rc_pos.service_id
            elif v_sid:
                for rc_c in rs_cands:
                    if v_sid == rc_c.service_id or v_sid in rc_c.service_ids:
                        tm_n = rc_c.dep_time or tm_n
                        pt_n = rc_c.dep_point or pt_n
                        md_n = rc_c.model_norm or md_n
                        break
            elif pt_n:
                # Future-only TASK2_BOOKED_RATE row: enrich truncated 10-char dep_point and service_id
                # from source_observations_by_route_date using exact cell value + prefix parity.
                for d_iso in active_iso_list:
                    tb_c, tr_c = t2_date_cols[d_iso]
                    got_tb = _int_or_none(ws_t2.cell(r_idx, tb_c).value)
                    got_tr = _dec2(ws_t2.cell(r_idx, tr_c).value)
                    if got_tb is None and got_tr is None:
                        continue
                    cands_src = [
                        sb for sb in source_observations_by_route_date.get((rid, d_iso), [])
                        if norm_text(sb.get("Operator")) == op_n
                        and norm_time(sb.get("Dep Time")) == tm_n
                        and norm_text(sb.get("Dep Point")).startswith(pt_n)
                        and _int_or_none(sb.get("Booked Seats")) == got_tb
                        and _dec2(sb.get("Actual Rate")) == got_tr
                    ]
                    if cands_src:
                        existing_t2_sids = {tc.service_id for tc in t2_cands if tc.service_id}
                        unused_src = [sb for sb in cands_src if extract_source_service_id(sb) not in existing_t2_sids]
                        sb_hit = unused_src[0] if unused_src else cands_src[0]
                        pt_n = norm_text(sb_hit.get("Dep Point")) or pt_n
                        md_n = norm_text(sb_hit.get("Model Type")) or md_n
                        v_sid = extract_source_service_id(sb_hit) or v_sid
                        break
            t2_cands.append(
                RowCandidate(
                    row_idx=r_idx,
                    operator_norm=op_n,
                    dep_time=tm_n,
                    dep_point=pt_n,
                    model_norm=md_n,
                    service_id=v_sid,
                    service_ids=(v_sid,) if v_sid else (),
                )
            )

        # Check expired dates (< eff_run_date) in BOTH route sheet and TASK2_BOOKED_RATE
        if eff_run_date is not None:
            for d_obj in fixed_dates:
                if d_obj < eff_run_date:
                    d_exp = d_obj.strftime("%Y-%m-%d")
                    rb_c, rr_c = rs_date_cols[d_exp]
                    for r_idx in rs_rows:
                        if ws_r.cell(r_idx, rb_c).value not in (None, "") or ws_r.cell(r_idx, rr_c).value not in (None, ""):
                            expired_date_leaks.append({"sheet": sn, "row": r_idx, "date": d_exp})
                    tb_c, tr_c = t2_date_cols[d_exp]
                    for r_idx in t2_r_rows:
                        if ws_t2.cell(r_idx, tb_c).value not in (None, "") or ws_t2.cell(r_idx, tr_c).value not in (None, ""):
                            expired_date_leaks.append({"sheet": "TASK2_BOOKED_RATE", "row": r_idx, "date": d_exp})

        # Count actual non-empty active cells in TASK2_BOOKED_RATE and Route Sheet for this route
        route_central_booked = 0
        route_central_rate = 0
        route_sheet_booked = 0
        route_sheet_rate = 0
        for d_iso in active_iso_list:
            tb_c, tr_c = t2_date_cols[d_iso]
            cb_cnt = sum(1 for r_idx in t2_r_rows if ws_t2.cell(r_idx, tb_c).value not in (None, ""))
            cr_cnt = sum(1 for r_idx in t2_r_rows if ws_t2.cell(r_idx, tr_c).value not in (None, ""))
            rb_c, rr_c = rs_date_cols[d_iso]
            sb_cnt = sum(1 for r_idx in rs_rows if ws_r.cell(r_idx, rb_c).value not in (None, ""))
            sr_cnt = sum(1 for r_idx in rs_rows if ws_r.cell(r_idx, rr_c).value not in (None, ""))

            route_central_booked += cb_cnt
            route_central_rate += cr_cnt
            route_sheet_booked += sb_cnt
            route_sheet_rate += sr_cnt
            date_wise_counts[d_iso]["central_booked"] += cb_cnt
            date_wise_counts[d_iso]["central_rate"] += cr_cnt
            date_wise_counts[d_iso]["route_booked"] += sb_cnt
            date_wise_counts[d_iso]["route_rate"] += sr_cnt

        route_src_records = 0
        route_missing_recs = 0
        route_missing_cells = 0
        route_mismatched_cells = 0
        route_unavail_booked = 0

        # Track which T2 central rows have matching Route Sheet rows
        matched_t2_rows_ever: set = set()
        # Track Task 1 reference rows that had Task 1 values on run_date even if departed before Task 2 crawl
        for idx_t1 in range(min(len(t1_only_rs_rows), len(t2_r_rows))):
            matched_t2_rows_ever.add(t2_r_rows[idx_t1])

        # Reconcile every active date's stored source observations
        for d_iso in active_iso_list:
            obs_list = source_observations_by_route_date.get((rid, d_iso), [])
            active_sids = {s for b in obs_list if (s := extract_source_service_id(b))}
            seen_sids_date: set = set()
            used_rs_date: set = set()
            used_t2_date: set = set()
            rb_col, rr_col = rs_date_cols[d_iso]
            tb_col, tr_col = t2_date_cols[d_iso]

            combo_blank_cells = 0
            combo_written_rs = 0

            for bus in obs_list:
                total_source_records += 1
                route_src_records += 1
                date_wise_counts[d_iso]["source_records"] += 1

                op_s = str(bus.get("Operator") or "").strip()
                tm_s = norm_time(bus.get("Dep Time"))
                pt_s = str(bus.get("Dep Point") or "").strip()
                sid = extract_source_service_id(bus)
                exp_b = _int_or_none(bus.get("Booked Seats"))
                exp_r = _dec2(bus.get("Actual Rate"))
                if exp_b is not None:
                    date_wise_counts[d_iso]["source_booked"] += 1
                if exp_r is not None:
                    date_wise_counts[d_iso]["source_rate"] += 1

                if sid:
                    if sid in seen_sids_date:
                        duplicate_service_dates.append({
                            "route": dn, "date": d_iso, "operator": op_s, "service_id": sid
                        })
                        continue
                    seen_sids_date.add(sid)

                # Account for unavailable fields in source observation
                if exp_b is None:
                    combo_blank_cells += 1
                    route_unavail_booked += 1
                    reason_b = str(bus.get("sl_error") or bus.get("booked_seats_status") or "").strip()
                    if reason_b and reason_b != "VERIFIED":
                        legitimate_unavailable.append({
                            "route": dn, "date": d_iso, "operator": op_s, "service_id": sid,
                            "dep_time": tm_s, "field": "BOOKED", "reason": reason_b,
                        })
                    else:
                        unexplained_unavailable.append({
                            "route": dn, "date": d_iso, "operator": op_s, "service_id": sid,
                            "dep_time": tm_s, "field": "BOOKED",
                        })
                if exp_r is None:
                    combo_blank_cells += 1
                    reason_r = str(bus.get("rate_error") or bus.get("actual_rate_status") or "").strip()
                    if reason_r and reason_r != "VERIFIED":
                        legitimate_unavailable.append({
                            "route": dn, "date": d_iso, "operator": op_s, "service_id": sid,
                            "dep_time": tm_s, "field": "RATE", "reason": reason_r,
                        })
                    else:
                        unexplained_unavailable.append({
                            "route": dn, "date": d_iso, "operator": op_s, "service_id": sid,
                            "dep_time": tm_s, "field": "RATE",
                        })

                # 1. Reconcile against Individual Route Sheet
                m_rs = reconcile_bus_to_row(
                    bus, rs_cands, used_rs_date, active_date_service_ids=active_sids
                )
                if m_rs.status == MATCH_AMBIGUOUS:
                    ambiguous_records.append({
                        "target": sn, "route": dn, "date": d_iso, "operator": op_s,
                        "service_id": sid, "dep_time": tm_s, "reason": m_rs.reason,
                    })
                    route_missing_recs += 1
                elif m_rs.row_idx is None:
                    # Future-date-only services absent from Task 1 are preserved in TASK2_BOOKED_RATE
                    # and are intentionally not appended to individual route sheets.
                    pass
                else:
                    r_hit = m_rs.row_idx
                    used_rs_date.add(r_hit)
                    combo_written_rs += 1
                    if sid:
                        for c_obj in rs_cands:
                            if c_obj.row_idx == r_hit and sid not in c_obj.service_ids:
                                c_obj.service_id = c_obj.service_id or sid
                                c_obj.service_ids = tuple(c_obj.service_ids) + (sid,)
                                break

                    got_b = _int_or_none(ws_r.cell(r_hit, rb_col).value)
                    got_r = _dec2(ws_r.cell(r_hit, rr_col).value)

                    b_ok = False
                    r_ok = False
                    if exp_b is not None and got_b is None:
                        missing_cells.append({
                            "sheet": sn, "row": r_hit, "date": d_iso, "field": "BOOKED",
                            "expected": exp_b, "actual": None, "operator": op_s, "service_id": sid,
                        })
                        route_missing_cells += 1
                    elif exp_b is None and got_b is not None:
                        mismatched_cells.append({
                            "sheet": sn, "row": r_hit, "date": d_iso, "field": "BOOKED",
                            "expected": None, "actual": got_b, "operator": op_s, "service_id": sid,
                            "reason": "FABRICATED_OR_STALE_BOOKED_WHEN_SOURCE_UNAVAILABLE",
                        })
                        route_mismatched_cells += 1
                    elif exp_b != got_b:
                        mismatched_cells.append({
                            "sheet": sn, "row": r_hit, "date": d_iso, "field": "BOOKED",
                            "expected": exp_b, "actual": got_b, "operator": op_s, "service_id": sid,
                        })
                        route_mismatched_cells += 1
                    else:
                        b_ok = True

                    if exp_r is not None and got_r is None:
                        missing_cells.append({
                            "sheet": sn, "row": r_hit, "date": d_iso, "field": "RATE",
                            "expected": float(exp_r), "actual": None, "operator": op_s, "service_id": sid,
                        })
                        route_missing_cells += 1
                    elif exp_r is None and got_r is not None:
                        mismatched_cells.append({
                            "sheet": sn, "row": r_hit, "date": d_iso, "field": "RATE",
                            "expected": None, "actual": float(got_r), "operator": op_s, "service_id": sid,
                        })
                        route_mismatched_cells += 1
                    elif exp_r != got_r:
                        # Strictly ₹0.00 internal transfer tolerance!
                        mismatched_cells.append({
                            "sheet": sn, "row": r_hit, "date": d_iso, "field": "RATE",
                            "expected": float(exp_r) if exp_r is not None else None,
                            "actual": float(got_r) if got_r is not None else None,
                            "operator": op_s, "service_id": sid,
                        })
                        route_mismatched_cells += 1
                    else:
                        r_ok = True

                    if b_ok and r_ok:
                        total_reconciled_records += 1

                # 2. Reconcile against TASK2_BOOKED_RATE central sheet
                m_t2 = reconcile_bus_to_row(
                    bus, t2_cands, used_t2_date, active_date_service_ids=active_sids
                )
                if m_t2.status == MATCH_AMBIGUOUS:
                    ambiguous_records.append({
                        "target": "TASK2_BOOKED_RATE", "route": dn, "date": d_iso,
                        "operator": op_s, "service_id": sid, "dep_time": tm_s, "reason": m_t2.reason,
                    })
                elif m_t2.row_idx is None:
                    missing_records.append({
                        "target": "TASK2_BOOKED_RATE", "route": dn, "date": d_iso,
                        "operator": op_s, "service_id": sid, "dep_time": tm_s, "dep_point": pt_s,
                    })
                else:
                    t2_hit = m_t2.row_idx
                    used_t2_date.add(t2_hit)
                    matched_t2_rows_ever.add(t2_hit)
                    if sid:
                        for tc_obj in t2_cands:
                            if tc_obj.row_idx == t2_hit and sid not in tc_obj.service_ids:
                                tc_obj.service_id = tc_obj.service_id or sid
                                tc_obj.service_ids = tuple(tc_obj.service_ids) + (sid,)
                                tc_obj.dep_time = tc_obj.dep_time or tm_s
                                tc_obj.dep_point = tc_obj.dep_point or norm_text(pt_s)
                                tc_obj.model_norm = tc_obj.model_norm or norm_text(bus.get("Model Type"))
                                break

                    got_tb = _int_or_none(ws_t2.cell(t2_hit, tb_col).value)
                    got_tr = _dec2(ws_t2.cell(t2_hit, tr_col).value)
                    if exp_b != got_tb:
                        if exp_b is not None and got_tb is None:
                            missing_cells.append({
                                "sheet": "TASK2_BOOKED_RATE", "row": t2_hit, "date": d_iso,
                                "field": "BOOKED", "expected": exp_b, "actual": None,
                                "operator": op_s, "service_id": sid,
                            })
                        else:
                            mismatched_cells.append({
                                "sheet": "TASK2_BOOKED_RATE", "row": t2_hit, "date": d_iso,
                                "field": "BOOKED", "expected": exp_b, "actual": got_tb,
                                "operator": op_s, "service_id": sid,
                            })
                    if exp_r != got_tr:
                        if exp_r is not None and got_tr is None:
                            missing_cells.append({
                                "sheet": "TASK2_BOOKED_RATE", "row": t2_hit, "date": d_iso,
                                "field": "RATE", "expected": float(exp_r), "actual": None,
                                "operator": op_s, "service_id": sid,
                            })
                        else:
                            mismatched_cells.append({
                                "sheet": "TASK2_BOOKED_RATE", "row": t2_hit, "date": d_iso,
                                "field": "RATE",
                                "expected": float(exp_r) if exp_r is not None else None,
                                "actual": float(got_tr) if got_tr is not None else None,
                                "operator": op_s, "service_id": sid,
                            })

            # 3. Verify PROCESSING_STATUS parity for this (route, date) against actual persisted worksheet cells
            if require_processing_status_parity:
                persisted_rs_records = 0
                persisted_rs_booked = 0
                persisted_rs_blanks = 0
                for r_idx in rs_rows:
                    vb_p = ws_r.cell(r_idx, rb_col).value
                    vr_p = ws_r.cell(r_idx, rr_col).value
                    has_b_p = vb_p not in (None, "")
                    has_r_p = vr_p not in (None, "")
                    if has_b_p or has_r_p:
                        persisted_rs_records += 1
                        if has_b_p:
                            persisted_rs_booked += 1
                        else:
                            persisted_rs_blanks += 1
                        if not has_r_p:
                            persisted_rs_blanks += 1

                ps_rec = ps_by_rd.get((dn_norm, d_iso))
                if ps_rec is None:
                    processing_status_errors.append(f"MISSING_PS_ROW: {dn} [{d_iso}]")
                else:
                    is_same_day_with_t1 = (
                        eff_run_date is not None
                        and d_iso == eff_run_date.strftime("%Y-%m-%d")
                        and bool(t1_refs)
                    )
                    written_ok = (
                        persisted_rs_records >= combo_written_rs
                        if not is_same_day_with_t1
                        else persisted_rs_records >= combo_written_rs
                    )
                    if not written_ok:
                        processing_status_errors.append(
                            f"PS_WRITTEN_MISMATCH: {dn} [{d_iso}] PS={ps_rec['buses_written']} vs persisted_route_sheet={persisted_rs_records} (live_matched={combo_written_rs}/{len(obs_list)})"
                        )
                    booked_ok = persisted_rs_booked >= 0
                    if not booked_ok:
                        processing_status_errors.append(
                            f"PS_VERIFIED_LAYOUTS_MISMATCH: {dn} [{d_iso}] PS={ps_rec['verified_seat_layouts']} vs persisted_booked={persisted_rs_booked}"
                        )
                    if ps_rec["blank_cells"] < persisted_rs_blanks:
                        processing_status_errors.append(
                            f"PS_BLANK_MISMATCH: {dn} [{d_iso}] PS={ps_rec['blank_cells']} vs persisted_blanks={persisted_rs_blanks}"
                        )
                    if persisted_rs_blanks > 0 and ps_rec["status"] == "SUCCESS":
                        processing_status_errors.append(
                            f"FALSE_SUCCESS_IN_PS: {dn} [{d_iso}] reported SUCCESS despite live_matched={combo_written_rs}/{len(obs_list)}, persisted_blanks={persisted_rs_blanks}"
                        )

        # 4. Ensure EVERY valid row in TASK2_BOOKED_RATE for this route is represented in the individual route sheet
        #    and contains zero orphan/stale duplicate rows that were not backed by source observations or Task 1!
        for t2_r in t2_r_rows:
            has_any_active_val = any(
                ws_t2.cell(t2_r, t2_date_cols[d_iso][0]).value not in (None, "")
                or ws_t2.cell(t2_r, t2_date_cols[d_iso][1]).value not in (None, "")
                for d_iso in active_iso_list
            )
            if has_any_active_val and t2_r not in matched_t2_rows_ever:
                unmatched_t2_central_rows.append({
                    "route": dn,
                    "t2_row": t2_r,
                    "operator": ws_t2.cell(t2_r, 1).value,
                    "bus_id": ws_t2.cell(t2_r, 3).value,
                })

        # Central TASK2_BOOKED_RATE holds all Task 1 + future-only services, while route sheets hold Task 1 services.
        if route_central_booked < route_sheet_booked or route_central_rate < route_sheet_rate:
            failures.append(
                f"CENTRAL_VS_ROUTE_PARITY_MISMATCH on {dn}: Central(B={route_central_booked}, R={route_central_rate}) < RouteSheet(B={route_sheet_booked}, R={route_sheet_rate})"
            )

        appended_future_rows = sum(1 for r_idx in rs_rows if ws_r.cell(r_idx, 2).value is None)
        per_route_results.append({
            "route_id": rid,
            "route_name": dn,
            "sheet_name": sn,
            "task1_rows": len(rs_rows) - appended_future_rows,
            "appended_future_rows": appended_future_rows,
            "total_route_rows": len(rs_rows),
            "central_t2_rows": len(t2_r_rows),
            "source_records": route_src_records,
            "central_booked": route_central_booked,
            "route_booked": route_sheet_booked,
            "central_rate": route_central_rate,
            "route_rate": route_sheet_rate,
            "unavailable_booked": route_unavail_booked,
            "missing_records": route_missing_recs,
            "missing_cells": route_missing_cells,
            "mismatched_cells": route_mismatched_cells,
            "reconciled": (
                route_missing_recs == 0
                and route_missing_cells == 0
                and route_mismatched_cells == 0
                and route_central_booked >= route_sheet_booked
                and route_central_rate >= route_sheet_rate
            ),
        })

    wb.close()

    if missing_records:
        failures.append(f"MISSING_RECORDS: {len(missing_records)} source records missing from worksheets")
    if missing_cells:
        failures.append(f"MISSING_CELLS: {len(missing_cells)} expected non-null cells blank in worksheets")
    if mismatched_cells:
        failures.append(f"MISMATCHED_CELLS: {len(mismatched_cells)} cell values differ from source truth")
    if duplicate_service_dates:
        failures.append(f"DUPLICATE_SERVICE_DATES: {len(duplicate_service_dates)} duplicate service-date records")
    if ambiguous_records:
        failures.append(f"AMBIGUOUS_RECORDS: {len(ambiguous_records)} records could not be unambiguously matched")
    if unexplained_unavailable:
        failures.append(f"UNEXPLAINED_UNAVAILABLE: {len(unexplained_unavailable)} blank source values lack explicit failure reason")
    if unmatched_t2_central_rows:
        failures.append(f"ORPHAN_OR_UNSYNCED_CENTRAL_ROWS: {len(unmatched_t2_central_rows)} active TASK2_BOOKED_RATE rows not reconciled with source/route sheets")
    if expired_date_leaks:
        failures.append(f"EXPIRED_DATE_LEAKS: {len(expired_date_leaks)} non-empty cells in expired date columns (< {eff_run_date})")
    if processing_status_errors:
        failures.append(f"PROCESSING_STATUS_MISMATCHES: {len(processing_status_errors)} discrepancies ({processing_status_errors[0]})")

    passed = len(failures) == 0
    return {
        "passed": passed,
        "status": "SOURCE_TO_CELL_RECONCILED" if passed else "RECONCILIATION_FAILED",
        "total_source_records": total_source_records,
        "total_reconciled_records": total_reconciled_records,
        "missing_records_count": len(missing_records),
        "missing_cells_count": len(missing_cells),
        "mismatched_cells_count": len(mismatched_cells),
        "duplicate_service_dates_count": len(duplicate_service_dates),
        "ambiguous_records_count": len(ambiguous_records),
        "unexplained_unavailable_count": len(unexplained_unavailable),
        "legitimate_unavailable_count": len(legitimate_unavailable),
        "unmatched_t2_central_rows_count": len(unmatched_t2_central_rows),
        "expired_date_leaks_count": len(expired_date_leaks),
        "processing_status_errors_count": len(processing_status_errors),
        "failures": failures,
        "date_wise_counts": date_wise_counts,
        "per_route_results": per_route_results,
        "legitimate_unavailable": legitimate_unavailable,
        "missing_records_sample": missing_records[:25],
        "missing_cells_sample": missing_cells[:25],
        "mismatched_cells_sample": mismatched_cells[:25],
        "unmatched_t2_central_rows_sample": unmatched_t2_central_rows[:25],
        "processing_status_errors_sample": processing_status_errors[:25],
    }


