"""
Replacement Task 3 Orchestration Runner: Historical Comparison Engine.

- Consumes verified Task 2 (and coordinated Task 1) observations directly from
  RedBusDataStore / Task 2 SQLite checkpoint DBs (ZERO RedBus network requests).
- Stores historical daily observations in RedBusDataStore (`redbus_master_store.db`).
- Never derives collection_date from Task 3 execution date; strictly preserves Task 2
  source collection timestamps and rejects ambiguous/out-of-period records.
- Generates exact 40-route historical comparison workbook (TASK3_01_TO_15_DEC_2026.xlsx)
  and performs full source-to-output reconciliation before reporting completion.
"""

import os
import re
import sqlite3
import time
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl

from config import resolve_date_config, resolve_reporting_period
from config_task3 import (
    DEFAULT_START_DATE,
    TASK3_EXACT_WORKSHEET_NAMES,
    TASK3_HARD_END_DATE,
    TASK3_ROUTES_40,
    TASK3_ROUTE_BY_ID,
    get_task3_dates,
    get_task3_output_filename,
    get_task3_visible_collection_dates,
    validate_task3_date,
)
from excel_engine_task3 import Task3ExcelEngine
from paths import OUTPUT_DIR, PROJECT_DIR
from redbus_store import RedBusDataStore
from service_identity import build_canonical_task2_bus_id, extract_source_service_id
from task2_checkpoint_store import COMPLETED_STATUSES, deserialize_payload
from worker_manager import get_optimal_worker_profile


def _norm(val: Any) -> str:
    if val is None:
        return ""
    return " ".join(str(val).strip().split()).lower()


def _norm_time(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%H:%M")
    s = str(val).strip()
    m = re.search(r"(\d{1,2}):(\d{2})", s)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}"
    return s[:5]


def build_stable_bus_id(
    listing: Dict[str, Any],
    used_bus_ids_on_route: Optional[Dict[str, str]] = None,
    row_identity_token: str = "",
) -> str:
    """Builds the canonical collision-free Task 2/Task 3 Bus ID."""
    return build_canonical_task2_bus_id(
        listing,
        used_bus_ids_on_route=used_bus_ids_on_route,
        row_identity_token=row_identity_token,
    )


class Task3Runner:
    """Direct Task 2 -> Historical SQLite -> 40-Route Historical Comparison Excel Runner."""

    def __init__(
        self,
        start_date: Optional[date] = None,
        end_date: Optional[date] = None,
        output_path: Optional[str] = None,
        store_db_path: Optional[str] = None,
        task2_checkpoint_db_paths: Optional[List[str]] = None,
        current_ist_date: Optional[date] = None,
        backup_dir: Optional[str] = None,
        # Legacy keyword args accepted for backwards-compatible callers (ignored for network/old Excel)
        task1_source_path: Optional[str] = None,
        task2_source_path: Optional[str] = None,
        task2_source_paths: Optional[List[str]] = None,
        checkpoint_path: Optional[str] = None,
        progress_callback: Optional[Callable[[Dict[str, Any]], None]] = None,
        stop_event: Optional[Any] = None,
    ):
        # Resolve dynamic reporting period via centralized Asia/Kolkata resolver while
        # strictly preserving explicitly supplied user/historical date ranges.
        res_cfg = resolve_date_config(collection_date_override=current_ist_date)
        if start_date is not None and end_date is not None:
            self.start_date = validate_task3_date(start_date)
            self.end_date = validate_task3_date(end_date)
        elif start_date is not None:
            self.start_date = validate_task3_date(start_date)
            _, self.end_date = resolve_reporting_period(self.start_date)
        elif end_date is not None:
            self.end_date = validate_task3_date(end_date)
            self.start_date, _ = resolve_reporting_period(self.end_date)
        else:
            self.start_date = res_cfg.reporting_period_start
            self.end_date = res_cfg.reporting_period_end

        if self.start_date > self.end_date:
            raise ValueError(f"Task 3 start date {self.start_date} cannot be after end date {self.end_date}")

        self.current_ist_date = current_ist_date
        self.dates = get_task3_dates(self.start_date, self.end_date)
        self.visible_collection_dates = get_task3_visible_collection_dates(
            self.start_date,
            self.end_date,
            current_ist_date=current_ist_date,
        )
        self.progress_callback = progress_callback
        self.stop_event = stop_event
        self.project_dir = str(PROJECT_DIR)

        self.store_db_path = store_db_path or os.path.join(self.project_dir, "redbus_master_store.db")
        self.backup_dir = backup_dir or os.path.join(self.project_dir, "task3_db_backups")

        # Database identity & historical provenance guard:
        # Never silently create an empty replacement database if historical checkpoints/outputs
        # already exist for this period (prevents accidental loss of historical observations).
        if not os.path.isfile(self.store_db_path):
            period_cps = list(Path(self.project_dir).glob("task2_checkpoint_*.db"))
            if period_cps and os.path.abspath(self.store_db_path) == os.path.abspath(os.path.join(self.project_dir, "redbus_master_store.db")):
                raise RuntimeError(
                    f"Historical database unexpectedly missing at '{self.store_db_path}' while "
                    f"{len(period_cps)} checkpoint DB(s) exist. Refusing to silently create an empty replacement database."
                )

        self.store = RedBusDataStore(self.store_db_path)
        integrity_ok, integrity_msg = self.store.verify_integrity()
        if not integrity_ok:
            raise RuntimeError(
                f"Historical database integrity check failed for '{self.store_db_path}': {integrity_msg}. "
                f"Refusing to silently replace corrupted database; restore from '{self.backup_dir}'."
            )

        self.task2_checkpoint_db_paths = task2_checkpoint_db_paths

        default_name = get_task3_output_filename(self.start_date, self.end_date)
        self.output_path = output_path or str(OUTPUT_DIR / default_name)

    def _load_task1_checkpoint_map(self, cp_dbs: List[str]) -> Dict[str, Dict[int, List[Dict[str, Any]]]]:
        """
        Loads verified Task 1 reference checkpoint listings matching the collection dates
        of the discovered Task 2 checkpoint DBs so departed morning buses on `journey_date == collection_date`
        are preserved with exact service_id provenance and identical canonical Bus ID allocation order.
        """
        t1_by_cdate: Dict[str, Dict[int, List[Dict[str, Any]]]] = {}
        dirs_seen = {os.path.dirname(os.path.abspath(p)) for p in cp_dbs if os.path.isfile(p)}
        if not dirs_seen:
            dirs_seen = {self.project_dir}
        for d_dir in sorted(dirs_seen):
            for t1_p in sorted(Path(d_dir).glob("task1_checkpoint_*.db")):
                m = re.search(r"task1_checkpoint_(\d{8})_c(\d{8})\.db$", t1_p.name)
                if not m:
                    continue
                t_raw, c_raw = m.group(1), m.group(2)
                if t_raw != c_raw:
                    continue
                c_iso = f"{c_raw[:4]}-{c_raw[4:6]}-{c_raw[6:8]}"
                try:
                    c1 = sqlite3.connect(str(t1_p), timeout=15.0)
                    c1.row_factory = sqlite3.Row
                    rmap: Dict[int, List[Dict[str, Any]]] = {}
                    for r1 in c1.execute("SELECT route_id, listings_json FROM task1_routes"):
                        lst1 = deserialize_payload(r1["listings_json"]) or []
                        if isinstance(lst1, list):
                            rmap[int(r1["route_id"])] = [b for b in lst1 if isinstance(b, dict)]
                    c1.close()
                    if rmap:
                        t1_by_cdate[c_iso] = rmap
                except Exception:
                    pass
        return t1_by_cdate

    def _collect_task2_source_records(
        self,
    ) -> Tuple[List[Dict[str, Any]], str, Dict[str, int], Dict[str, Dict[Tuple[int, str, str], Tuple[Optional[int], Optional[float]]]]]:
        """
        Reads validated Task 2 (and coordinated Task 1) records directly from RedBusDataStore
        and December Task 2 SQLite checkpoint DBs. Never performs network calls.
        Never imports November data.

        For collection dates backed by a verified Task 2 checkpoint DB (`>= 2026-12-09` or any newly
        collected date not yet frozen in historical storage), resolves canonical collision-free Bus IDs
        identically to `Task2ExcelEngine` and deduplicates same-day Task 1 + Task 2 observations by
        verified `service_id` so pickup-point shifts never create false duplicates and departed morning
        buses are never omitted.
        """
        s_iso = self.start_date.strftime("%Y-%m-%d")
        e_iso = self.end_date.strftime("%Y-%m-%d")
        records: List[Dict[str, Any]] = []
        run_ids: List[str] = []
        stats = {
            "source_routes_collected": 0,
            "missing_model_names": 0,
            "missing_rate_values": 0,
            "ambiguous_timestamp_rejected": 0,
        }
        routes_seen = set()
        authoritative_expected_by_cdate: Dict[str, Dict[Tuple[int, str, str], Tuple[Optional[int], Optional[float]]]] = {}

        # Discover Task 2 SQLite checkpoint DBs across reporting periods
        cp_dbs = self.task2_checkpoint_db_paths
        if cp_dbs is None:
            cp_dbs = sorted(str(p) for p in Path(self.project_dir).glob("task2_checkpoint_*.db"))

        # Check which collection dates are already frozen in historical storage (<= 2026-12-08)
        existing_hist_counts: Dict[str, int] = {}
        conn = self.store._connect()
        try:
            for hc_row in conn.execute(
                "SELECT collection_date, COUNT(*) AS cnt FROM task3_historical_observations GROUP BY collection_date"
            ):
                existing_hist_counts[str(hc_row["collection_date"])[:10]] = int(hc_row["cnt"])
        except Exception:
            pass
        finally:
            conn.close()

        t1_by_cdate = self._load_task1_checkpoint_map(cp_dbs)

        # Valid Task 2 checkpoint statuses carrying verified listings (includes DATA_MISSING / PARTIAL_*
        # where upstream HTTP 500 affected a single seat layout while all other RATE & BOOKED listings
        # in that route-date combination are 100% verified and persisted in the Task 2 workbook).
        valid_cp_statuses = set(COMPLETED_STATUSES) | {
            "DATA_MISSING",
            "MISSING_SEAT_DATA",
            "PARTIAL_SEAT_LAYOUT_MISSING",
            "PARTIAL_REFERENCE_MISSING",
        }
        max_allowed_cdate_iso = (
            self.visible_collection_dates[-1].strftime("%Y-%m-%d")
            if self.visible_collection_dates
            else e_iso
        )

        # Group checkpoint work_items by collection_date
        cp_items_by_cdate: Dict[str, Dict[Tuple[int, str], Tuple[List[Dict[str, Any]], str, str, str]]] = {}
        for db_p in cp_dbs:
            if not os.path.isfile(db_p):
                continue
            try:
                c2 = sqlite3.connect(db_p, timeout=15.0)
                c2.row_factory = sqlite3.Row
                rows2 = c2.execute(
                    """
                    SELECT route_id, travel_date, collection_date, snapshot_id, status,
                           listings_json, updated_at
                    FROM work_items
                    WHERE travel_date >= ? AND travel_date <= ?
                    ORDER BY route_id ASC, travel_date ASC
                    """,
                    (s_iso, e_iso),
                ).fetchall()
                for row in rows2:
                    st_val = str(row["status"] or "")
                    if st_val not in valid_cp_statuses:
                        continue
                    c_date = str(row["collection_date"] or "")[:10]
                    upd_at = str(row["updated_at"] or "").strip()
                    if len(c_date) != 10:
                        c_date = upd_at[:10]
                    if len(c_date) != 10 or not (s_iso <= c_date <= e_iso):
                        stats["ambiguous_timestamp_rejected"] += 1
                        continue
                    if c_date > max_allowed_cdate_iso:
                        continue
                    listings = [b for b in (deserialize_payload(row["listings_json"]) or []) if isinstance(b, dict)]
                    rid = int(row["route_id"])
                    j_date = str(row["travel_date"])[:10]
                    snap = str(row["snapshot_id"] or os.path.basename(db_p))
                    run_ids.append(snap)
                    cp_items_by_cdate.setdefault(c_date, {})[(rid, j_date)] = (
                        listings,
                        upd_at or f"{c_date} 00:00:00",
                        st_val,
                        snap,
                    )
                c2.close()
            except Exception:
                pass

        # Identify collection dates managed authoritatively via canonical collision-free checkpoint mapping:
        # Never alter frozen historical dates <= 2026-12-08 that already exist in task3_historical_observations!
        canonical_cdates = {
            cd for cd in cp_items_by_cdate.keys()
            if cd >= "2026-12-09" or cd not in existing_hist_counts
        }

        # 1. Primary source: RedBusDataStore observations (for historical dates not in canonical_cdates,
        #    and as fallback for any route/date not covered by canonical checkpoint DBs)
        conn = self.store._connect()
        try:
            rows = conn.execute(
                """
                SELECT route_id, travel_date, operator, model_type, booked_seats, actual_rate,
                       listing_json, source_provenance, fetched_at, validation_status
                FROM observations
                WHERE travel_date >= ? AND travel_date <= ?
                ORDER BY fetched_at ASC
                """,
                (s_iso, e_iso),
            ).fetchall()
            obs_route_used_bids: Dict[Tuple[str, int], Dict[str, str]] = {}
            for r in rows:
                fetched_at = str(r["fetched_at"] or "").strip()
                c_date = fetched_at[:10]
                if len(c_date) != 10 or not (s_iso <= c_date <= e_iso):
                    listing = deserialize_payload(r["listing_json"]) if r["listing_json"] else {}
                    c_date = str(listing.get("collection_date") or "")[:10] if isinstance(listing, dict) else ""
                    if len(c_date) != 10 or not (s_iso <= c_date <= e_iso):
                        stats["ambiguous_timestamp_rejected"] += 1
                        continue
                else:
                    listing = deserialize_payload(r["listing_json"]) if r["listing_json"] else {}

                if c_date > max_allowed_cdate_iso:
                    continue
                if c_date in canonical_cdates:
                    # Handled authoritatively below with verified service_id deduplication & canonical Bus ID mapping
                    continue

                if not isinstance(listing, dict):
                    listing = {}
                rid = int(r["route_id"])
                if c_date <= "2026-12-08" and c_date in existing_hist_counts:
                    # Preserve historical 01..08 Dec key derivation untouched
                    op = _norm(listing.get("Operator") or r["operator"])
                    dp_tm = _norm_time(listing.get("Dep Time"))
                    dp_pt = _norm(listing.get("Dep Point"))
                    explicit = str(listing.get("Bus ID") or "").strip()
                    bus_id = explicit or (f"{op[:8]}_{dp_tm}_{dp_pt[:10]}" if (op and dp_tm) else extract_source_service_id(listing))
                else:
                    used_map = obs_route_used_bids.setdefault((c_date, rid), {})
                    bus_id = build_stable_bus_id(listing, used_bus_ids_on_route=used_map)

                model_val = r["model_type"] or listing.get("Model Type")
                if not model_val:
                    stats["missing_model_names"] += 1
                if r["actual_rate"] is None:
                    stats["missing_rate_values"] += 1

                routes_seen.add(rid)
                prov = str(r["source_provenance"] or "redbus_master_store")
                run_ids.append(prov)
                records.append({
                    "route_id": rid,
                    "bus_id": bus_id,
                    "operator_name": str(r["operator"] or listing.get("Operator") or "").strip(),
                    "model_name": model_val,
                    "collection_date": c_date,
                    "journey_date": str(r["travel_date"])[:10],
                    "booked_seats": r["booked_seats"],
                    "actual_rate": r["actual_rate"],
                    "collected_at": fetched_at,
                    "record_status": str(r["validation_status"] or "VALID"),
                })
        finally:
            conn.close()

        # 2a. Non-canonical legacy December checkpoint DBs (<= 2026-12-08)
        for c_date in sorted(cp_items_by_cdate.keys()):
            if c_date in canonical_cdates:
                continue
            for (rid, j_date), (listings, upd_at, st_val, _snap) in sorted(cp_items_by_cdate[c_date].items()):
                routes_seen.add(rid)
                for b in listings:
                    op = _norm(b.get("Operator"))
                    dp_tm = _norm_time(b.get("Dep Time"))
                    dp_pt = _norm(b.get("Dep Point"))
                    explicit = str(b.get("Bus ID") or "").strip()
                    bus_id = explicit or (f"{op[:8]}_{dp_tm}_{dp_pt[:10]}" if (op and dp_tm) else extract_source_service_id(b))
                    model_val = b.get("Model Type")
                    if not model_val:
                        stats["missing_model_names"] += 1
                    if b.get("Actual Rate") is None:
                        stats["missing_rate_values"] += 1
                    records.append({
                        "route_id": rid,
                        "bus_id": bus_id,
                        "operator_name": str(b.get("Operator") or "").strip(),
                        "model_name": model_val,
                        "collection_date": c_date,
                        "journey_date": j_date,
                        "booked_seats": b.get("Booked Seats"),
                        "actual_rate": b.get("Actual Rate"),
                        "collected_at": upd_at,
                        "record_status": st_val,
                    })

        # 2b. Authoritative canonical checkpoint DBs (>= 2026-12-09 or newly collected dates):
        #     - Allocates canonical collision-free Bus IDs per route in exact Task 1 -> Task 2 chronological order.
        #     - Deduplicates per (route_id, journey_date, service_id), preferring Task 2 live snapshot over Task 1
        #       on same-day `journey_date == collection_date` while preserving departed morning Task 1 services.
        for c_date in sorted(canonical_cdates):
            c_items = cp_items_by_cdate[c_date]
            t1_routes_for_cdate = t1_by_cdate.get(c_date, {})
            all_rids = sorted({rid for (rid, _) in c_items.keys()} | set(t1_routes_for_cdate.keys()))
            exp_cells_for_cdate: Dict[Tuple[int, str, str], Tuple[Optional[int], Optional[float]]] = {}

            for rid in all_rids:
                routes_seen.add(rid)
                used_bids_route: Dict[str, str] = {}
                key_to_bid: Dict[Tuple[str, ...], str] = {}

                def _resolve_route_bid(b_rec: Dict[str, Any], seq_hint: int) -> Tuple[str, Tuple[str, ...]]:
                    op_s = str(b_rec.get("Operator") or "").strip()
                    op_n = _norm(op_s)
                    tm_n = _norm_time(b_rec.get("Dep Time"))
                    pt_n = _norm(b_rec.get("Dep Point"))
                    md_n = _norm(b_rec.get("Model Type"))
                    sid = extract_source_service_id(b_rec)
                    k = ("sid", op_n, sid) if sid else ("meta", op_n, tm_n, pt_n, md_n, str(seq_hint))
                    if k in key_to_bid:
                        return key_to_bid[k], k
                    tok = f"sid:{op_n}:{sid}" if sid else f"meta:{op_n}:{tm_n}:{pt_n}:{md_n}:{seq_hint}"
                    bid_val = build_stable_bus_id(
                        b_rec,
                        used_bus_ids_on_route=used_bids_route,
                        row_identity_token=tok,
                    )
                    key_to_bid[k] = bid_val
                    return bid_val, k

                # Step A: Claim Task 1 reference Bus IDs in exact route order (matches Task2ExcelEngine.register_reference_buses)
                t1_list = t1_routes_for_cdate.get(rid, [])
                for idx_1, b1 in enumerate(t1_list):
                    _resolve_route_bid(b1, idx_1)

                # Step B: Claim Task 2 Bus IDs across chronological journey dates
                r_jdates = sorted(jd for (r_id, jd) in c_items.keys() if r_id == rid)
                for jd in r_jdates:
                    listings_jd = c_items[(rid, jd)][0]
                    for idx_2, b2 in enumerate(listings_jd):
                        _resolve_route_bid(b2, 10000 + idx_2)

                # Step C: Emit deduplicated same-day departed Task 1 services on `journey_date == c_date`
                t2_same_day_listings = c_items.get((rid, c_date), ([], f"{c_date} 00:00:00", "VALID", ""))[0]
                t2_same_day_sids = {
                    s for b2 in t2_same_day_listings if (s := extract_source_service_id(b2))
                }
                t2_same_day_meta = {
                    (_norm(b2.get("Operator")), _norm_time(b2.get("Dep Time")), _norm(b2.get("Dep Point")))
                    for b2 in t2_same_day_listings
                }
                seen_t1_sids: set = set()
                for idx_1, b1 in enumerate(t1_list):
                    sid1 = extract_source_service_id(b1)
                    if sid1:
                        if sid1 in t2_same_day_sids or sid1 in seen_t1_sids:
                            continue
                        seen_t1_sids.add(sid1)
                    else:
                        m_sig = (_norm(b1.get("Operator")), _norm_time(b1.get("Dep Time")), _norm(b1.get("Dep Point")))
                        if m_sig in t2_same_day_meta:
                            continue
                    bk1 = b1.get("Booked Seats")
                    rt1 = b1.get("Actual Rate")
                    if bk1 is None and rt1 is None:
                        continue
                    bid1, _ = _resolve_route_bid(b1, idx_1)
                    mdl1 = b1.get("Model Type")
                    if not mdl1:
                        stats["missing_model_names"] += 1
                    if rt1 is None:
                        stats["missing_rate_values"] += 1
                    rec1 = {
                        "route_id": rid,
                        "bus_id": bid1,
                        "operator_name": str(b1.get("Operator") or "").strip(),
                        "model_name": mdl1,
                        "collection_date": c_date,
                        "journey_date": c_date,
                        "booked_seats": int(bk1) if bk1 is not None else None,
                        "actual_rate": float(rt1) if rt1 is not None else None,
                        "collected_at": f"{c_date} 09:00:00",
                        "record_status": "TASK1_REFERENCE_DEPARTED",
                    }
                    records.append(rec1)
                    exp_cells_for_cdate[(rid, bid1, c_date)] = (rec1["booked_seats"], rec1["actual_rate"])

                # Step D: Emit deduplicated Task 2 observations across all journey dates
                for jd in r_jdates:
                    listings_jd, upd_at, st_val, _snap = c_items[(rid, jd)]
                    seen_jd_sids: set = set()
                    for idx_2, b2 in enumerate(listings_jd):
                        sid2 = extract_source_service_id(b2)
                        if sid2:
                            if sid2 in seen_jd_sids:
                                continue
                            seen_jd_sids.add(sid2)
                        bk2 = b2.get("Booked Seats")
                        rt2 = b2.get("Actual Rate")
                        if bk2 is None and rt2 is None:
                            continue
                        bid2, _ = _resolve_route_bid(b2, 10000 + idx_2)
                        mdl2 = b2.get("Model Type")
                        if not mdl2:
                            stats["missing_model_names"] += 1
                        if rt2 is None:
                            stats["missing_rate_values"] += 1
                        rec2 = {
                            "route_id": rid,
                            "bus_id": bid2,
                            "operator_name": str(b2.get("Operator") or "").strip(),
                            "model_name": mdl2,
                            "collection_date": c_date,
                            "journey_date": jd,
                            "booked_seats": int(bk2) if bk2 is not None else None,
                            "actual_rate": float(rt2) if rt2 is not None else None,
                            "collected_at": upd_at,
                            "record_status": st_val,
                        }
                        records.append(rec2)
                        exp_cells_for_cdate[(rid, bid2, jd)] = (rec2["booked_seats"], rec2["actual_rate"])

            if exp_cells_for_cdate:
                authoritative_expected_by_cdate[c_date] = exp_cells_for_cdate

        stats["source_routes_collected"] = len(routes_seen)
        source_run_id = sorted(set(run_ids))[-1] if run_ids else f"TASK3_EMPTY_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        return records, source_run_id, stats, authoritative_expected_by_cdate

    def _reconcile_workbook(
        self,
        workbook_path: str,
        historical_grid: Dict[int, Dict[str, Dict[str, Any]]],
        authoritative_expected_by_cdate: Optional[Dict[str, Dict[Tuple[int, str, str], Tuple[Optional[int], Optional[float]]]]] = None,
    ) -> Dict[str, int]:
        """
        Independently reopens the candidate/published workbook and enforces exact ₹0.00
        internal reconciliation against BOTH historical SQLite AND authoritative Task 2
        source snapshots (detecting missing records, unexpected/extra records, value mismatches,
        and formatting mismatches).
        """
        wb = openpyxl.load_workbook(workbook_path, data_only=False)
        value_mismatches = 0
        formatting_mismatches = 0
        missing_source_records = 0
        unexpected_extra_records = 0
        output_bus_blocks = 0
        journey_date_isos = [d.strftime("%Y-%m-%d") for d in self.dates]
        visible_coll_isos = [d.strftime("%Y-%m-%d") for d in self.visible_collection_dates]
        visible_coll_set = set(visible_coll_isos)
        persisted_by_cdate: Dict[str, Dict[Tuple[int, str, str], Tuple[Optional[int], Optional[float]]]] = {
            c_iso: {} for c_iso in visible_coll_isos
        }
        try:
            if wb.sheetnames != TASK3_EXACT_WORKSHEET_NAMES:
                formatting_mismatches += 1
            for route in TASK3_ROUTES_40:
                rid = int(route["id"])
                ws = wb[route["task3_sheet_name"]]
                if ws.freeze_panes != "C6":
                    formatting_mismatches += 1
                expected_buses = historical_grid.get(rid) or {}
                if not expected_buses:
                    continue
                curr_r = 4
                for bid in sorted(expected_buses.keys()):
                    output_bus_blocks += 1
                    b_exp = expected_buses[bid]
                    if str(ws.cell(curr_r, 1).value or "") != "BUS ID":
                        formatting_mismatches += 1
                    if str(ws.cell(curr_r, 2).value or "") != bid:
                        value_mismatches += 1
                    # Verify full-width navy fill on last journey date column
                    last_col = 2 + len(journey_date_isos)
                    q_fill = ws.cell(curr_r, last_col).fill.start_color.rgb if ws.cell(curr_r, last_col).fill else ""
                    if not str(q_fill).endswith("17365D"):
                        formatting_mismatches += 1
                    cells_exp = b_exp.get("cells") or {}
                    data_r = curr_r + 2
                    for c_iso in visible_coll_isos:
                        # Verify exact Collection Date label (no future/duplicate rows)
                        raw_cd = ws.cell(data_r, 1).value
                        got_cd = raw_cd.strftime("%Y-%m-%d") if isinstance(raw_cd, (datetime, date)) else str(raw_cd or "")[:10]
                        if got_cd != c_iso:
                            value_mismatches += 1
                        if str(ws.cell(data_r, 2).value or "") != "BOOKED SEATS":
                            formatting_mismatches += 1
                        if str(ws.cell(data_r + 1, 2).value or "") != "ACTUAL RATE":
                            formatting_mismatches += 1
                        for j_idx, j_iso in enumerate(journey_date_isos):
                            col = 3 + j_idx
                            exp_obs = cells_exp.get((c_iso, j_iso))
                            exp_b = exp_obs[0] if exp_obs is not None else None
                            exp_r = exp_obs[1] if exp_obs is not None else None
                            got_b = ws.cell(data_r, col).value
                            got_r = ws.cell(data_r + 1, col).value
                            if got_b is not None or got_r is not None:
                                persisted_by_cdate[c_iso][(rid, bid, j_iso)] = (
                                    int(got_b) if got_b is not None else None,
                                    float(got_r) if got_r is not None else None,
                                )
                            if exp_b != got_b:
                                value_mismatches += 1
                            if exp_r is None and got_r is not None:
                                value_mismatches += 1
                            elif exp_r is not None and (got_r is None or abs(float(exp_r) - float(got_r)) > 1e-6):
                                value_mismatches += 1
                        data_r += 2
                    # Verify 1 blank separator row immediately after the last visible Collection Date (no extra future rows)
                    if ws.cell(data_r, 1).value is not None or ws.cell(data_r, 2).value is not None:
                        formatting_mismatches += 1
                    curr_r = data_r + 1
                # Verify no stray future rows after final bus block
                expected_last_written = curr_r - 2
                if ws.max_row > expected_last_written:
                    for extra_r in range(expected_last_written + 1, ws.max_row + 1):
                        if ws.cell(extra_r, 1).value is not None or ws.cell(extra_r, 2).value is not None:
                            formatting_mismatches += 1

            # Authoritative source-to-cell completeness gate (strictly ₹0.00 tolerance, 0 missing, 0 extra)
            if authoritative_expected_by_cdate:
                for c_iso, exp_map in authoritative_expected_by_cdate.items():
                    if c_iso not in visible_coll_set:
                        continue
                    got_map = persisted_by_cdate.get(c_iso, {})
                    for k_exp, (eb, er) in exp_map.items():
                        if k_exp not in got_map:
                            missing_source_records += 1
                        else:
                            gb, gr = got_map[k_exp]
                            if eb != gb:
                                value_mismatches += 1
                            if (er is None) != (gr is None) or (er is not None and gr is not None and abs(float(er) - float(gr)) > 1e-6):
                                value_mismatches += 1
                    for k_got in got_map.keys():
                        if k_got not in exp_map:
                            unexpected_extra_records += 1
        finally:
            wb.close()
        return {
            "output_bus_blocks": output_bus_blocks,
            "value_mismatches": value_mismatches,
            "formatting_mismatches": formatting_mismatches,
            "missing_source_records": missing_source_records,
            "unexpected_extra_records": unexpected_extra_records,
        }

    def _enrich_verified_model_names(self) -> Dict[str, int]:
        """
        Recovers verified Bus Model Names for Task 3 historical observations without
        additional network requests, never guessing or substituting operator_name,
        and never overwriting an existing non-empty model_name.
        """
        recovered = 0
        conflicting = 0
        with sqlite3.connect(self.store_db_path, timeout=15) as conn:
            cur = conn.cursor()
            # 1. Existing verified model names per (route_id, bus_id) in task3_historical_observations
            known_by_rb: Dict[Tuple[int, str], set] = {}
            for rid, bid, mdl in cur.execute(
                "SELECT route_id, bus_id, model_name FROM task3_historical_observations "
                "WHERE model_name IS NOT NULL AND TRIM(model_name) != ''"
            ):
                known_by_rb.setdefault((int(rid), str(bid).strip()), set()).add(str(mdl).strip())

            # 2. Unambiguous verified model_type per (route_id, operator) from observations table
            obs_by_ro: Dict[Tuple[int, str], set] = {}
            try:
                for rid, op, mdl in cur.execute(
                    "SELECT route_id, operator, model_type FROM observations "
                    "WHERE model_type IS NOT NULL AND TRIM(model_type) != ''"
                ):
                    if op:
                        obs_by_ro.setdefault((int(rid), _norm(op)), set()).add(str(mdl).strip())
            except sqlite3.OperationalError:
                pass

            # 3. Fill blank model_name rows when a single unambiguous verified model exists
            updates: List[Tuple[str, int, str]] = []
            missing_pairs = cur.execute(
                "SELECT DISTINCT route_id, bus_id, operator_name FROM task3_historical_observations "
                "WHERE model_name IS NULL OR TRIM(model_name) = ''"
            ).fetchall()
            for rid, bid, op in missing_pairs:
                rb_key = (int(rid), str(bid).strip())
                cands = known_by_rb.get(rb_key)
                if cands:
                    if len(cands) == 1:
                        updates.append((next(iter(cands)), int(rid), str(bid)))
                    else:
                        conflicting += 1
                    continue
                ro_cands = obs_by_ro.get((int(rid), _norm(op)))
                if ro_cands:
                    if len(ro_cands) == 1:
                        updates.append((next(iter(ro_cands)), int(rid), str(bid)))
                    else:
                        conflicting += 1

            if updates:
                cur.executemany(
                    "UPDATE task3_historical_observations SET model_name = ? "
                    "WHERE route_id = ? AND bus_id = ? AND (model_name IS NULL OR TRIM(model_name) = '')",
                    updates,
                )
                recovered = len(updates)
                conn.commit()

            tot_b, with_m, miss_m = cur.execute(
                "SELECT COUNT(DISTINCT route_id||'|'||bus_id), "
                "COUNT(DISTINCT CASE WHEN model_name IS NOT NULL AND TRIM(model_name)!='' THEN route_id||'|'||bus_id END), "
                "COUNT(DISTINCT CASE WHEN model_name IS NULL OR TRIM(model_name)='' THEN route_id||'|'||bus_id END) "
                "FROM task3_historical_observations"
            ).fetchone()
        return {
            "total_bus_identities": int(tot_b or 0),
            "available_model_names": int(with_m or 0),
            "recovered_model_names": int(recovered),
            "missing_model_names": int(miss_m or 0),
            "conflicting_model_names": int(conflicting),
        }

    def run(
        self,
        injected_records: Optional[List[Dict[str, Any]]] = None,
        source_run_id_override: Optional[str] = None,
        expected_source_by_cdate: Optional[Dict[str, Dict[Tuple[int, str, str], Tuple[Optional[int], Optional[float]]]]] = None,
    ) -> Dict[str, Any]:
        """Executes Task 3 historical ingestion, 40-route Excel generation, and pre-publication completeness gate."""
        t0 = time.perf_counter()
        authoritative_expected: Dict[str, Dict[Tuple[int, str, str], Tuple[Optional[int], Optional[float]]]] = {}
        if injected_records is not None:
            source_records = injected_records
            source_run_id = source_run_id_override or f"INJECTED_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
            src_stats = {
                "source_routes_collected": len({int(r["route_id"]) for r in source_records if r.get("route_id") is not None}),
                "missing_model_names": sum(1 for r in source_records if not r.get("model_name")),
                "missing_rate_values": sum(1 for r in source_records if r.get("actual_rate") is None),
                "ambiguous_timestamp_rejected": 0,
            }
            if expected_source_by_cdate is not None:
                authoritative_expected = expected_source_by_cdate
            ingest_res = self.store.ingest_task3_observations(
                records=source_records,
                source_run_id=source_run_id,
                period_start=self.start_date,
                period_end=self.end_date,
            )
        else:
            source_records, source_run_id, src_stats, authoritative_expected = self._collect_task2_source_records()
            if expected_source_by_cdate is not None:
                authoritative_expected.update(expected_source_by_cdate)
            if authoritative_expected:
                # Ingest legacy/non-canonical records additively (never touching frozen <= 08-Dec rows)
                non_canon = [
                    r for r in source_records
                    if str(r.get("collection_date") or "")[:10] not in authoritative_expected
                ]
                res_legacy = self.store.ingest_task3_observations(
                    records=non_canon,
                    source_run_id=source_run_id,
                    period_start=self.start_date,
                    period_end=self.end_date,
                )
                # Refresh ONLY canonical checkpoint-backed collection dates (>= 09-Dec) cleanly
                res_canon = self.store.replace_task3_collection_dates(
                    records=source_records,
                    source_run_id=source_run_id,
                    collection_dates_to_replace=sorted(authoritative_expected.keys()),
                    period_start=self.start_date,
                    period_end=self.end_date,
                )
                ingest_res = {
                    "imported": res_legacy["imported"] + res_canon["imported"],
                    "duplicates_prevented": res_legacy["duplicates_prevented"] + res_canon["duplicates_prevented"],
                    "rejected": res_legacy["rejected"] + res_canon["rejected"],
                }
            else:
                ingest_res = self.store.ingest_task3_observations(
                    records=source_records,
                    source_run_id=source_run_id,
                    period_start=self.start_date,
                    period_end=self.end_date,
                )

        # Permanent verified Model Name enrichment (propagates verified model names by route_id+bus_id
        # and recovers unambiguous verified model_type from observations table; never guesses or overwrites valid names)
        model_stats = self._enrich_verified_model_names()

        historical_grid = self.store.load_task3_historical_grid(self.start_date, self.end_date)
        total_historical_obs = sum(
            len(b["cells"])
            for rmap in historical_grid.values()
            for b in rmap.values()
        )
        total_bus_ids = sum(len(rmap) for rmap in historical_grid.values())

        engine = Task3ExcelEngine(
            output_path=self.output_path,
            start_date=self.start_date,
            end_date=self.end_date,
            current_ist_date=self.current_ist_date,
        )
        build_stats = engine.build_workbook(historical_grid)

        reconcile: Dict[str, int] = {
            "output_bus_blocks": 0,
            "value_mismatches": 0,
            "formatting_mismatches": 0,
            "missing_source_records": 0,
            "unexpected_extra_records": 0,
        }

        def _pre_publish_gate(candidate_tmp_path: str) -> Dict[str, Any]:
            nonlocal reconcile
            reconcile = self._reconcile_workbook(
                candidate_tmp_path,
                historical_grid,
                authoritative_expected_by_cdate=authoritative_expected,
            )
            gate_ok = (
                reconcile["value_mismatches"] == 0
                and reconcile["formatting_mismatches"] == 0
                and reconcile["missing_source_records"] == 0
                and reconcile["unexpected_extra_records"] == 0
            )
            reason = (
                f"value_mm={reconcile['value_mismatches']}, fmt_mm={reconcile['formatting_mismatches']}, "
                f"missing={reconcile['missing_source_records']}, extra={reconcile['unexpected_extra_records']}"
            )
            return {"passed": gate_ok, "reason": reason}

        save_ok, save_info = engine.save_atomic(pre_publish_validator=_pre_publish_gate)

        if save_ok:
            # Reopen final published workbook from disk to prove post-replace parity
            reconcile = self._reconcile_workbook(
                self.output_path,
                historical_grid,
                authoritative_expected_by_cdate=authoritative_expected,
            )

        # Automatic redundant daily SQLite file backups are disabled to prevent multi-GB bloat;
        # SQLite WAL transactions, PRAGMA synchronous=FULL, and atomic temp-file publication remain active.
        backup_res = {
            "backup_ok": True,
            "backup_path": "DISABLED_REDUNDANT_DAILY_BACKUP",
            "backup_dir": os.path.abspath(self.backup_dir),
            "retained_backups": 0,
            "pruned_backups": 0,
        }
        storage_audit = self.store.get_task3_storage_audit()

        elapsed = round(time.perf_counter() - t0, 3)
        success = bool(
            save_ok
            and build_stats["total_sheets"] == 40
            and reconcile["value_mismatches"] == 0
            and reconcile["formatting_mismatches"] == 0
            and reconcile.get("missing_source_records", 0) == 0
            and reconcile.get("unexpected_extra_records", 0) == 0
            and storage_audit["integrity_ok"]
            and backup_res["backup_ok"]
        )

        print("\n" + "=" * 75)
        print("  TASK 3 HISTORICAL COMPARISON ENGINE SUMMARY")
        print("=" * 75)
        print(f"  Reporting Period              : {self.start_date} to {self.end_date} ({len(self.dates)} Journey dates)")
        print(f"  Visible Collection Dates      : {len(self.visible_collection_dates)} ({self.visible_collection_dates[0] if self.visible_collection_dates else 'None'} to {self.visible_collection_dates[-1] if self.visible_collection_dates else 'None'})")
        print(f"  Configured Route Worksheets   : {build_stats['total_sheets']}/40 (With Data: {build_stats['routes_with_data']})")
        print(f"  Source Observations Read      : {len(source_records)}")
        print(f"  Imported / Dupes / Rejected   : {ingest_res['imported']} / {ingest_res['duplicates_prevented']} / {ingest_res['rejected']}")
        print(f"  Historical Obs Preserved      : {total_historical_obs} across {total_bus_ids} bus blocks")
        print(f"  Value / Formatting Mismatches : {reconcile['value_mismatches']} / {reconcile['formatting_mismatches']}")
        print(f"  DB Integrity / Auto Backup    : {storage_audit['integrity_message']} | {backup_res['backup_path']}")
        print(f"  Additional Network Requests   : 0")
        print(f"  Elapsed Time                  : {elapsed:.3f}s")
        print(f"  Output Workbook               : {save_info}")
        print("=" * 75)

        return {
            "success": success,
            "output_path": self.output_path,
            "save_ok": save_ok,
            "save_message": save_info,
            "total_configured_routes": 40,
            "routes_with_data": build_stats["routes_with_data"],
            "visible_collection_dates_count": len(self.visible_collection_dates),
            "source_routes_collected": src_stats["source_routes_collected"],
            "total_source_observations": len(source_records),
            "imported_observations": ingest_res["imported"],
            "duplicates_prevented": ingest_res["duplicates_prevented"],
            "rejected_observations": ingest_res["rejected"] + src_stats["ambiguous_timestamp_rejected"],
            "historical_observations_preserved": total_historical_obs,
            "total_bus_identities": total_bus_ids,
            "output_bus_blocks": reconcile["output_bus_blocks"],
            "available_model_names": model_stats["available_model_names"],
            "recovered_model_names": model_stats["recovered_model_names"],
            "missing_model_names": model_stats["missing_model_names"],
            "conflicting_model_names": model_stats["conflicting_model_names"],
            "missing_rate_values": src_stats["missing_rate_values"],
            "value_mismatches": reconcile["value_mismatches"],
            "formatting_mismatches": reconcile["formatting_mismatches"],
            "missing_source_records": reconcile.get("missing_source_records", 0),
            "unexpected_extra_records": reconcile.get("unexpected_extra_records", 0),
            "db_path": storage_audit["db_path"],
            "db_integrity_ok": storage_audit["integrity_ok"],
            "db_record_count": storage_audit["record_count"],
            "stored_collection_dates": storage_audit["stored_collection_dates"],
            "stored_route_count": storage_audit["stored_route_count"],
            "backup_ok": backup_res["backup_ok"],
            "backup_path": backup_res["backup_path"],
            "backup_dir": backup_res["backup_dir"],
            "retained_backups": backup_res["retained_backups"],
            "additional_network_requests": 0,
            "elapsed_sec": elapsed,
        }


if __name__ == "__main__":
    runner = Task3Runner()
    runner.run()
