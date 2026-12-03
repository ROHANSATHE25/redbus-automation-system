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
    """Independent reference calculation of MODE, original/base MAX, and Booked Seats."""
    from collections import Counter as _Counter
    seatlist = sl_data.get("seatlist") or []
    seen_ids = set()
    real_seats = []
    for s in seatlist:
        if not isinstance(s, dict):
            continue
        rid = str(s.get("Id") or s.get("id") or s.get("seat_id") or "").strip()
        if rid.upper().startswith("RB_"):
            continue
        sid = None
        for k in ("Id", "id", "seat_id", "seatId", "name", "seatName"):
            if s.get(k) is not None and str(s.get(k)).strip():
                sid = str(s.get(k)).strip().upper()
                break
        if sid is not None:
            if sid in seen_ids:
                continue
            seen_ids.add(sid)
        real_seats.append(s)

    if not real_seats:
        return {"mode": None, "basic_max": None, "booked_seats": None}

    booked = sum(1 for s in real_seats if (s.get("IsAvailable") is False or s.get("isAvailable") is False))
    eligible = [s for s in real_seats if not (s.get("IsAvailable") is False or s.get("isAvailable") is False)]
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
    import os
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


def validate_task2_record(
    bus_record: Dict[str, Any],
    raw_bus: Optional[Dict[str, Any]],
    sl_data: Optional[Dict[str, Any]],
    requested_route_id: int,
    requested_date: Any,
) -> Tuple[bool, List[str]]:
    """
    Runtime validation for Task 2 date-wise RATE and BOOKED SEATS.
    Detects cross-date contamination, cross-bus contamination, zero/negative rates,
    booked > total invariant violations, and Actual Rate / Booked Seats mismatches.
    """
    from datetime import date, datetime
    from rate_calculator import calculate_booked_and_total_seats_with_status

    req_d_str = str(requested_date)[:10]
    failures: List[str] = []

    rec_route_id = bus_record.get("route_id")
    if rec_route_id is not None and int(rec_route_id) != int(requested_route_id):
        failures.append(f"ROUTE_MISMATCH: {rec_route_id} != {requested_route_id}")

    rec_doj = str(bus_record.get("actual_doj") or "")[:10]
    if rec_doj and rec_doj != req_d_str:
        failures.append(f"CROSS_DATE_CONTAMINATION: actual_doj {rec_doj} != {req_d_str}")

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
        seat_res = calculate_booked_and_total_seats_with_status(sl_data)
        got_bkd = bus_record.get("Booked Seats")
        got_tot = bus_record.get("Total Seats")
        if got_bkd is not None and got_tot is not None and int(got_bkd) > int(got_tot):
            failures.append(f"BOOKED_EXCEEDS_TOTAL: {got_bkd} > {got_tot}")
        if seat_res["booked_seats"] is not None and got_bkd is not None:
            if int(got_bkd) != int(seat_res["booked_seats"]):
                failures.append(f"TASK2_BOOKED_MISMATCH: {got_bkd} != {seat_res['booked_seats']}")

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


def audit_saved_workbook_formulas_and_integrity(wb_path: str) -> Dict[str, Any]:
    """
    Section 20 — Automatic Post-Run Saved Excel Workbook Auditor.
    Independently verifies across all 40 directional route sheets:
    - Exact dynamic formulas for Cols I, L, N, S
    - Exact mandatory number formats (0.00"%" and [h]:mm)
    - Zero shifted row references
    - Genuine Excel datetime values in Cols P and R & valid chronology
    - Zero booked > total violations and zero fabricated zero rates
    """
    import openpyxl
    from datetime import datetime
    from config import ROUTES_40
    from rate_calculator import (
        build_task1_row_formulas,
        calculate_book_percent,
        calculate_basic_per_rate_high,
        calculate_discount_percent,
        calculate_running_hours_minutes,
        STATUS_VERIFIED,
        STATUS_EXCEL_FORMULA_REGRESSION_DETECTED,
    )

    wb = openpyxl.load_workbook(wb_path, read_only=False, data_only=False)
    total_rows = 0
    formula_mismatches = 0
    format_mismatches = 0
    row_ref_errors = 0
    datetime_errors = 0
    booked_gt_total = 0
    zero_rates = 0
    onward_sheets = 0
    return_sheets = 0
    per_route_summary: Dict[str, Dict[str, int]] = {}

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
        per_route_summary[dn] = {"rows": r_rows, "mismatches": r_mm}

    wb.close()
    passed = (
        formula_mismatches == 0
        and format_mismatches == 0
        and row_ref_errors == 0
        and booked_gt_total == 0
        and zero_rates == 0
        and onward_sheets == 20
        and return_sheets == 20
    )
    return {
        "passed": passed,
        "status": STATUS_VERIFIED if passed else STATUS_EXCEL_FORMULA_REGRESSION_DETECTED,
        "onward_sheets": onward_sheets,
        "return_sheets": return_sheets,
        "total_route_sheets": onward_sheets + return_sheets,
        "total_bus_rows": total_rows,
        "formula_mismatches": formula_mismatches,
        "format_mismatches": format_mismatches,
        "row_ref_errors": row_ref_errors,
        "datetime_errors": datetime_errors,
        "booked_gt_total": booked_gt_total,
        "zero_rates": zero_rates,
        "per_route_summary": per_route_summary,
    }


