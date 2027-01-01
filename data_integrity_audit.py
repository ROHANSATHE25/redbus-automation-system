"""
Independent Data Integrity & Accuracy Audit Engine for RedBus Automation.

Isolated from Protected Core (`rate_calculator.py` v2.1.0):
- Computes independent first-principles reference values (never calls production
  extraction functions as the sole source of expected values).
- Enforces transparent denominators (returns 'N/A' when denominator == 0).
- Supports Offline Validation, Authorized Bounded Live Validation (with safe
  cancellation & circuit-breaker compliance), and Audit Report Export.
- Uses explicit Phase J statuses (never counts unverifiable records as PASS).
"""

import asyncio
import glob
import json
import math
import os
import sqlite3
import time
from collections import Counter
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import ROUTES_40, get_india_today, resolve_date_config
from config_task3 import TASK3_ROUTES_40
from paths import DESKTOP_DIR, PROJECT_DIR
from validation_pipeline import verify_rate_freeze_manifest

# Phase J Explicit Statuses
ALL_AUDIT_STATUSES: Tuple[str, ...] = (
    "PASS",
    "FAIL",
    "PARTIALLY_VERIFIED",
    "NOT_VERIFIABLE",
    "REFERENCE_MISSING",
    "SOURCE_UNAVAILABLE",
    "SOURCE_ACCESS_BLOCKED",
    "INCOMPLETE_DATA",
    "INCOMPLETE_PAGINATION",
    "TEMPORAL_RATE_DIFFERENCE_UNCONFIRMED",
    "DYNAMIC_PRICE_CHANGE_CONFIRMED",
    "STALE_DATA",
    "VALIDATION_FAILED",
    "UNKNOWN",
)


def fmt_pct(num: int, den: int) -> str:
    """Transparent denominator formatter: returns 'N/A' when denominator <= 0."""
    if den is None or den <= 0:
        return "N/A"
    return f"{(num / den) * 100.0:.2f}%"


def _indep_pos_fare(val: Any) -> Optional[float]:
    if val is None or isinstance(val, bool):
        return None
    try:
        fv = float(str(val).replace("₹", "").replace("Rs.", "").replace("INR", "").replace(",", "").strip())
    except (TypeError, ValueError):
        return None
    if math.isnan(fv) or math.isinf(fv) or fv <= 0.0:
        return None
    return round(fv, 2)


def independent_actual_rate(raw_bus: Dict[str, Any]) -> Optional[float]:
    """First-principles listing card Actual Rate extractor (independent of rate_calculator.py)."""
    if not isinstance(raw_bus, dict):
        return None
    camp = raw_bus.get("operatorOfferCampaign")
    if isinstance(camp, dict) and camp.get("Vld") is True:
        vals = [
            fv
            for c in (camp.get("CmpgList") or [])
            if isinstance(c, dict)
            for p in (c.get("DiscountedPrices") or [])
            if (fv := _indep_pos_fare(p)) is not None
        ]
        if vals:
            return min(vals)
    fd = raw_bus.get("fareDetailsBySeatType")
    if isinstance(fd, dict):
        dvals = [
            fv
            for items in fd.values()
            if isinstance(items, list)
            for it in items
            if isinstance(it, dict) and (fv := _indep_pos_fare(it.get("discountedPrice"))) is not None
        ]
        if dvals:
            return min(dvals)
    for k in ("finalDiscountedFare", "discountedFare", "discountedPrice", "cardFare", "finalFare", "minFare"):
        fv = _indep_pos_fare(raw_bus.get(k))
        if fv is not None:
            return fv
    if isinstance(fd, dict):
        bvals = [
            fv
            for items in fd.values()
            if isinstance(items, list)
            for it in items
            if isinstance(it, dict)
            and (fv := _indep_pos_fare(it.get("basePrice") if it.get("basePrice") is not None else it.get("fare"))) is not None
        ]
        if bvals:
            return min(bvals)
    fl = raw_bus.get("fareList")
    if isinstance(fl, list):
        vals = [fv for x in fl if (fv := _indep_pos_fare(x)) is not None]
        if vals:
            return min(vals)
    return None


def independent_seat_metrics(sl_data: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    """First-principles seat layout evaluator (independent of rate_calculator.py)."""
    empty = {"booked": None, "total": None, "avg_mode": None, "basic_max": None, "blocked": 0, "unknown": 0}
    if not isinstance(sl_data, dict) or not isinstance(sl_data.get("seatlist"), list):
        return empty
    seen = set()
    real = []
    non_pass_pref = ("RB_", "AISLE", "DRIVER", "STAIRS", "EMPTY", "GANGWAY", "WALKWAY", "EXIT")
    non_pass_types = ("AISLE", "DRIVER", "NON_SEAT", "EMPTY", "STAIRS", "WALKWAY", "GANGWAY", "EXIT")
    blk_statuses = ("BLOCKED", "RESERVED", "QUOTA_BLOCKED", "LADIES_BLOCKED", "UNAVAILABLE_BLOCKED", "HOLD", "LOCKED", "OPERATOR_BLOCKED")

    for s in sl_data["seatlist"]:
        if not isinstance(s, dict):
            continue
        if s.get("isSeat") is False or s.get("IsSeat") is False:
            continue
        rid = str(s.get("Id") or s.get("id") or s.get("seat_id") or s.get("name") or "").strip().upper()
        if any(rid.startswith(p) for p in non_pass_pref):
            continue
        fo = s.get("fares")
        st_type = str(s.get("seatType") or (fo.get("seatType") if isinstance(fo, dict) else "") or "").strip().upper()
        if st_type in non_pass_types:
            continue
        if s.get("Width", s.get("width")) == 0 and s.get("Height", s.get("height")) == 0:
            continue
        dk = None
        for dkey in ("Z", "zIndex", "z", "deck", "Deck"):
            if s.get(dkey) is not None and str(s.get(dkey)).strip() != "":
                dk = str(s.get(dkey)).strip().upper()
                break
        key = f"D{dk}::{rid}" if (rid and dk is not None) else (rid or None)
        if key:
            if key in seen:
                continue
            seen.add(key)
        real.append(s)
    if not real:
        return empty

    bkd = blk = unk = 0
    avail_seats = []
    for s in real:
        raw_st = str(s.get("seatStatus") or s.get("status") or "").strip().upper()
        if (
            s.get("IsBlocked") is True or s.get("isBlocked") is True
            or s.get("isBlockedSeat") is True or s.get("IsReserved") is True or s.get("isReserved") is True
            or raw_st in blk_statuses
        ):
            blk += 1
        elif s.get("IsAvailable") is True or s.get("isAvailable") is True:
            avail_seats.append(s)
        elif s.get("IsAvailable") is False or s.get("isAvailable") is False:
            bkd += 1
        else:
            unk += 1

    target = avail_seats if avail_seats else real
    cur_fares, bas_fares = [], []
    for s in target:
        fo = s.get("fares") if isinstance(s.get("fares"), dict) else {}
        tax = sum(
            float(fo.get(tk) or 0)
            for tk in ("BusOperatorGST", "GST", "gst", "tax", "taxAmount")
            if isinstance(fo.get(tk), (int, float)) and float(fo.get(tk)) > 0
        )
        dp = _indep_pos_fare(fo.get("DP")) or _indep_pos_fare(s.get("DP"))
        cf = dp
        if cf is None:
            for k in ("amount", "net", "totalFare", "fare", "Fare", "price"):
                v = _indep_pos_fare(fo.get(k))
                if v is not None:
                    cf = round(v - tax, 2) if (k in ("amount", "totalFare") and tax > 0 and v > tax) else v
                    break
        if cf is not None:
            cur_fares.append(cf)
        bf = None
        for k in ("OP", "originalFare", "originalPrice", "basicFare", "baseFare", "basePrice", "mrp"):
            v = _indep_pos_fare(fo.get(k)) or _indep_pos_fare(s.get(k))
            if v is not None:
                bf = v
                break
        is_disc = dp is not None or s.get("IsOffer") is True or s.get("isOffr") is True
        if bf is None and not is_disc:
            bf = cf
        if bf is not None:
            bas_fares.append(bf)

    mode_v = None
    if cur_fares:
        c = Counter(cur_fares)
        mf = max(c.values())
        mode_v = sorted(k for k, v in c.items() if v == mf)[0]

    return {
        "booked": None if unk > 0 else bkd,
        "total": len(real),
        "avg_mode": mode_v,
        "basic_max": max(bas_fares) if bas_fares else None,
        "blocked": blk,
        "unknown": unk,
    }


class DataIntegrityAuditor:
    """
    Isolated Offline + Authorized Live Data Integrity Audit Engine.
    Safe to invoke from Control Panel background threads with cancellation support.
    """

    def __init__(
        self,
        project_dir: Optional[str] = None,
        stop_event: Optional[Any] = None,
        progress_callback: Optional[Callable[[str], None]] = None,
    ):
        self.project_dir = Path(project_dir) if project_dir else PROJECT_DIR
        self.stop_event = stop_event
        self.progress_callback = progress_callback

    def _emit(self, msg: str) -> None:
        if self.progress_callback:
            try:
                self.progress_callback(msg)
            except Exception:
                pass

    def _is_cancelled(self) -> bool:
        return bool(self.stop_event is not None and self.stop_event.is_set())

    def run_offline_audit(self) -> Dict[str, Any]:
        """Executes fast, read-only offline DB, checkpoint, SHA-256, and Excel audit."""
        t0 = time.perf_counter()
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._emit("Running offline integrity audit (SHA-256 + DB + checkpoints + Excel)...")

        sha_ok, sha_mm = verify_rate_freeze_manifest(str(self.project_dir))
        records: List[Dict[str, Any]] = []

        # 1. Task 1 latest checkpoint inspection
        t1_dbs = sorted(glob.glob(str(self.project_dir / "task1_checkpoint_*.db")), key=os.path.getmtime, reverse=True)
        t1_success = t1_total = t1_missing_records = 0
        last_success_ts = "N/A"
        if t1_dbs:
            with sqlite3.connect(t1_dbs[0], timeout=10) as c1:
                for rid, rname, st, lj, upd in c1.execute(
                    "SELECT route_id, route_name, status, listings_json, updated_at FROM task1_routes"
                ):
                    t1_total += 1
                    cnt = len(json.loads(lj) if lj else [])
                    if st == "SUCCESS":
                        t1_success += 1
                        if upd and (last_success_ts == "N/A" or str(upd) > last_success_ts):
                            last_success_ts = str(upd)
                        ast = "PASS"
                    elif st == "VALIDATION_FAILED":
                        ast = "VALIDATION_FAILED"
                        t1_missing_records += 1
                    else:
                        ast = "INCOMPLETE_DATA"
                        t1_missing_records += 1
                    records.append({
                        "task": "TASK1", "route": rname, "date": os.path.basename(t1_dbs[0])[17:25],
                        "bus_id": f"ROUTE_{rid}", "operator": "ALL", "metric": "Route Completeness",
                        "expected": "SUCCESS", "actual": f"{st} ({cnt})", "status": ast, "timestamp": str(upd or ts),
                    })

        # 2. Task 2 latest checkpoint inspection
        t2_dbs = sorted(glob.glob(str(self.project_dir / "task2_checkpoint_*.db")), key=os.path.getmtime, reverse=True)
        t2_success = t2_total = t2_blocked = 0
        if t2_dbs:
            with sqlite3.connect(t2_dbs[0], timeout=10) as c2:
                tbl = c2.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchone()
                if tbl:
                    tname = tbl[0]
                    cols = [r[1] for r in c2.execute(f"PRAGMA table_info({tname})").fetchall()]
                    d_col = "travel_date" if "travel_date" in cols else ("requested_date" if "requested_date" in cols else "combo_key")
                    for rid, dt_s, st, upd in c2.execute(f"SELECT route_id, {d_col}, status, updated_at FROM {tname}"):
                        t2_total += 1
                        rname = next((r["display_route"] for r in ROUTES_40 if int(r["id"]) == int(rid)), str(rid))
                        if st in ("SUCCESS", "SUCCESS_COMPLETE", "NO_LISTINGS", "VERIFIED_NO_SERVICE"):
                            t2_success += 1
                            ast = "PASS"
                        elif "BLOCKED" in str(st):
                            t2_blocked += 1
                            ast = "SOURCE_ACCESS_BLOCKED"
                        elif "PAGINATION" in str(st):
                            ast = "INCOMPLETE_PAGINATION"
                        else:
                            ast = "INCOMPLETE_DATA"
                        if ast != "PASS":
                            records.append({
                                "task": "TASK2", "route": rname, "date": str(dt_s),
                                "bus_id": f"ROUTE_{rid}", "operator": "ALL", "metric": "Combo Status",
                                "expected": "SUCCESS", "actual": str(st), "status": ast, "timestamp": str(upd or ts),
                            })

        # 3. Task 3 historical DB integrity & duplicate check
        db_path = self.project_dir / "redbus_master_store.db"
        t3_obs = t3_routes = t3_dupes = t3_missing_mdl = 0
        t3_ok = False
        if db_path.exists():
            with sqlite3.connect(str(db_path), timeout=10) as cm:
                ic = cm.execute("PRAGMA integrity_check").fetchone()
                t3_ok = bool(ic and str(ic[0]).lower() == "ok")
                t3_obs, t3_routes = cm.execute(
                    "SELECT COUNT(*), COUNT(DISTINCT route_id) FROM task3_historical_observations"
                ).fetchone()
                t3_missing_mdl = cm.execute(
                    "SELECT COUNT(DISTINCT route_id||'|'||bus_id) FROM task3_historical_observations "
                    "WHERE model_name IS NULL OR TRIM(model_name)=''"
                ).fetchone()[0]
                t3_dupes = cm.execute(
                    "SELECT COUNT(*) FROM (SELECT route_id, bus_id, collection_date, journey_date, COUNT(*) c "
                    "FROM task3_historical_observations GROUP BY 1,2,3,4 HAVING c > 1)"
                ).fetchone()[0]

        elapsed = round(time.perf_counter() - t0, 3)
        return {
            "mode": "OFFLINE",
            "cancelled": False,
            "verified_at": ts,
            "last_successful_run": last_success_ts,
            "elapsed_sec": elapsed,
            "sha256_intact": sha_ok,
            "sha256_mismatches": sha_mm,
            "actual_rate_accuracy": "N/A",
            "average_rate_accuracy": "N/A",
            "basic_rate_accuracy": "N/A",
            "booked_seat_accuracy": "N/A",
            "task1_completeness": f"{t1_success}/{t1_total} ({fmt_pct(t1_success, t1_total)})",
            "task2_completeness": f"{t2_success}/{t2_total} ({fmt_pct(t2_success, t2_total)})",
            "task3_reconciliation": f"{'PASS' if t3_ok else 'FAIL'} ({t3_obs:,} obs, {t3_routes}/40 routes)",
            "live_route_coverage": f"0/40 (0.00%)",
            "missing_records": int(t1_missing_records + t3_missing_mdl),
            "duplicate_records": int(t3_dupes),
            "source_access_blocked": int(t2_blocked),
            "records": records,
        }

    async def run_authorized_live_audit(
        self,
        route_ids: Optional[List[int]] = None,
        travel_date: Optional[date] = None,
    ) -> Dict[str, Any]:
        """
        Executes bounded, authorized single-worker live validation against independent
        first-principles parsers. Supports safe cancellation and circuit-breaker halts.
        """
        from crawler_task1 import RedBusTask1Crawler
        from crawler_task2 import Task2RedBusCrawler

        offline = self.run_offline_audit()
        if self._is_cancelled():
            offline["cancelled"] = True
            return offline

        target_ids = route_ids or [1, 2]  # Safe bounded default (2 routes) unless expanded
        t_date = travel_date or get_india_today()
        t0 = time.perf_counter()
        counts = Counter()
        live_records: List[Dict[str, Any]] = []
        verified_routes = 0
        blocked_live = 0

        crawler = RedBusTask1Crawler(headless=True)
        await crawler.start()
        try:
            t2c = Task2RedBusCrawler()
            for rid in target_ids:
                if self._is_cancelled():
                    break
                r_info = next((r for r in ROUTES_40 if int(r["id"]) == int(rid)), None)
                if not r_info:
                    continue
                self._emit(f"Live auditing {r_info['display_route']} ({t_date})...")
                res = await crawler.fetch_route(r_info, t_date)
                st = res.get("status", "FAILED")
                ts_now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                if st in ("BLOCKED", "SOURCE_ACCESS_BLOCKED"):
                    blocked_live += 1
                    live_records.append({
                        "task": "LIVE_AUDIT", "route": r_info["display_route"], "date": t_date.isoformat(),
                        "bus_id": "-", "operator": "-", "metric": "Source Access",
                        "expected": "HTTP 200", "actual": st, "status": "SOURCE_ACCESS_BLOCKED", "timestamp": ts_now,
                    })
                    break
                verified_routes += 1
                raw_map = res.get("raw_buses_by_id") or {}
                sl_map = res.get("seat_layouts_by_id") or {}
                for rec in (res.get("listings") or []):
                    sid = str(rec.get("service_id") or "")
                    rb = raw_map.get(sid) or {}
                    sl = sl_map.get(sid)
                    exp_act = independent_actual_rate(rb)
                    sm = independent_seat_metrics(sl)
                    t2_rec = t2c._parse_bus_record(rb, sl, r_info, t_date)
                    for m_key, exp_v, got_v in (
                        ("actual", exp_act, rec.get("Actual Rate")),
                        ("average", sm["avg_mode"], rec.get("Average Rate")),
                        ("basic", sm["basic_max"], rec.get("Basic Rate")),
                        ("booked", sm["booked"], rec.get("Booked Seats")),
                    ):
                        if exp_v is None and got_v is None:
                            m_st = "INCOMPLETE_DATA"
                        elif exp_v is not None and got_v is not None and abs(float(exp_v) - float(got_v)) <= 0.01:
                            m_st = "PASS"
                            counts[f"{m_key}_pass"] += 1
                        else:
                            m_st = "FAIL"
                            counts[f"{m_key}_fail"] += 1
                        live_records.append({
                            "task": "LIVE_AUDIT", "route": r_info["display_route"], "date": t_date.isoformat(),
                            "bus_id": sid, "operator": rec.get("Operator", ""), "metric": m_key.upper(),
                            "expected": exp_v, "actual": got_v, "status": m_st, "timestamp": ts_now,
                        })
        finally:
            await crawler.close()

        offline["mode"] = "LIVE+OFFLINE"
        offline["cancelled"] = self._is_cancelled()
        offline["elapsed_sec"] = round(offline["elapsed_sec"] + (time.perf_counter() - t0), 3)
        offline["actual_rate_accuracy"] = fmt_pct(counts["actual_pass"], counts["actual_pass"] + counts["actual_fail"])
        offline["average_rate_accuracy"] = fmt_pct(counts["average_pass"], counts["average_pass"] + counts["average_fail"])
        offline["basic_rate_accuracy"] = fmt_pct(counts["basic_pass"], counts["basic_pass"] + counts["basic_fail"])
        offline["booked_seat_accuracy"] = fmt_pct(counts["booked_pass"], counts["booked_pass"] + counts["booked_fail"])
        offline["live_route_coverage"] = f"{verified_routes}/40 ({fmt_pct(verified_routes, 40)})"
        offline["source_access_blocked"] = offline["source_access_blocked"] + blocked_live
        offline["records"] = live_records + offline["records"]
        return offline

    def export_audit_report(self, result: Dict[str, Any], out_path: Optional[str] = None) -> str:
        """Exports current audit result to an Excel workbook cleanly."""
        out_dir = self.project_dir.parent / "Audit_Reports"
        out_dir.mkdir(parents=True, exist_ok=True)
        fp = out_path or str(out_dir / f"CONTROL_PANEL_AUDIT_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "AUDIT_RESULTS"
        headers = ["Task", "Route", "Date", "Bus ID", "Operator", "Metric", "Expected", "Actual", "Status", "Timestamp"]
        hdr_fill = PatternFill("solid", fgColor="17365D")
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        for ci, h in enumerate(headers, 1):
            c = ws.cell(1, ci, h)
            c.fill = hdr_fill; c.font = hdr_font
            ws.column_dimensions[get_column_letter(ci)].width = 20
        for ri, r in enumerate(result.get("records") or [], 2):
            vals = [r.get("task"), r.get("route"), r.get("date"), r.get("bus_id"), r.get("operator"),
                    r.get("metric"), r.get("expected"), r.get("actual"), r.get("status"), r.get("timestamp")]
            for ci, v in enumerate(vals, 1):
                ws.cell(ri, ci, v)
        wb.save(fp)
        return fp
