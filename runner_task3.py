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

from config_task3 import (
    DEFAULT_START_DATE,
    TASK3_EXACT_WORKSHEET_NAMES,
    TASK3_HARD_END_DATE,
    TASK3_ROUTES_40,
    TASK3_ROUTE_BY_ID,
    get_task3_dates,
    get_task3_output_filename,
    get_task3_visible_collection_dates,
)
from excel_engine_task3 import Task3ExcelEngine
from paths import OUTPUT_DIR, PROJECT_DIR
from redbus_store import RedBusDataStore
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


def build_stable_bus_id(listing: Dict[str, Any]) -> str:
    """Builds the stable Task 2 Bus ID format matching TASK3_DEC_01_TO_15_2026_FINAL_REFERENCE.xlsx."""
    explicit = str(listing.get("Bus ID") or "").strip()
    if explicit:
        return explicit
    op = _norm(listing.get("Operator"))
    dp_tm = _norm_time(listing.get("Dep Time"))
    dp_pt = _norm(listing.get("Dep Point"))
    if op and dp_tm:
        return f"{op[:8]}_{dp_tm}_{dp_pt[:10]}"
    raw_id = str(listing.get("service_id") or listing.get("serviceId") or listing.get("routeId") or "").strip()
    if raw_id:
        return raw_id
    return f"{op[:8]}_{dp_tm}_{dp_pt[:10]}"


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
        # Permanently pin Task 3 cumulative reporting period to 01-Dec-2026 .. 15-Dec-2026
        # Never shift start_date forward to current_ist_date (prevents dropping 01-Dec or
        # generating daily-only files like TASK3_02_TO_15_DEC_2026.xlsx).
        if start_date is not None and start_date < DEFAULT_START_DATE:
            raise ValueError(f"Task 3 start date {start_date} cannot be before {DEFAULT_START_DATE}")
        self.start_date = DEFAULT_START_DATE
        self.end_date = TASK3_HARD_END_DATE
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

        # Never silently recreate an empty DB if historical DB unexpectedly disappeared while verified backups exist
        if not os.path.isfile(self.store_db_path) and os.path.isdir(self.backup_dir):
            existing_backups = sorted(
                f for f in os.listdir(self.backup_dir)
                if f.startswith("task3_history_backup_") and f.endswith(".sqlite")
            )
            if existing_backups:
                latest_bk = os.path.join(self.backup_dir, existing_backups[-1])
                raise RuntimeError(
                    f"Historical database unexpectedly missing at '{self.store_db_path}'. "
                    f"Refusing to silently create an empty replacement database. "
                    f"Recover from verified backup: '{latest_bk}'."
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

    def _collect_task2_source_records(self) -> Tuple[List[Dict[str, Any]], str, Dict[str, int]]:
        """
        Reads validated Task 2 (and coordinated Task 1) records directly from RedBusDataStore
        and December Task 2 SQLite checkpoint DBs. Never performs network calls.
        Never imports November data.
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

        # 1. Primary source: RedBusDataStore (observations + collection_jobs for TASK2 and TASK1)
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
            for r in rows:
                fetched_at = str(r["fetched_at"] or "").strip()
                c_date = fetched_at[:10]
                if len(c_date) != 10 or not (s_iso <= c_date <= e_iso):
                    # Check if listing_json carries explicit December collection_date
                    listing = deserialize_payload(r["listing_json"]) if r["listing_json"] else {}
                    c_date = str(listing.get("collection_date") or "")[:10] if isinstance(listing, dict) else ""
                    if len(c_date) != 10 or not (s_iso <= c_date <= e_iso):
                        stats["ambiguous_timestamp_rejected"] += 1
                        continue
                else:
                    listing = deserialize_payload(r["listing_json"]) if r["listing_json"] else {}

                if not isinstance(listing, dict):
                    listing = {}
                bus_id = build_stable_bus_id(listing)
                model_val = r["model_type"] or listing.get("Model Type")
                if not model_val:
                    stats["missing_model_names"] += 1
                if r["actual_rate"] is None:
                    stats["missing_rate_values"] += 1

                rid = int(r["route_id"])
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

        # 2. Supplementary direct Task 2 SQLite checkpoint DBs (December only)
        cp_dbs = self.task2_checkpoint_db_paths
        if cp_dbs is None:
            cp_dbs = sorted(str(p) for p in Path(self.project_dir).glob("task2_checkpoint_202612*.db"))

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
                    """,
                    (s_iso, e_iso),
                ).fetchall()
                for row in rows2:
                    if str(row["status"] or "") not in COMPLETED_STATUSES:
                        continue
                    c_date = str(row["collection_date"] or "")[:10]
                    upd_at = str(row["updated_at"] or "").strip()
                    if len(c_date) != 10:
                        c_date = upd_at[:10]
                    if len(c_date) != 10 or not (s_iso <= c_date <= e_iso):
                        stats["ambiguous_timestamp_rejected"] += 1
                        continue
                    listings = deserialize_payload(row["listings_json"]) or []
                    rid = int(row["route_id"])
                    routes_seen.add(rid)
                    snap = str(row["snapshot_id"] or os.path.basename(db_p))
                    run_ids.append(snap)
                    for b in listings:
                        if not isinstance(b, dict):
                            continue
                        model_val = b.get("Model Type")
                        if not model_val:
                            stats["missing_model_names"] += 1
                        if b.get("Actual Rate") is None:
                            stats["missing_rate_values"] += 1
                        records.append({
                            "route_id": rid,
                            "bus_id": build_stable_bus_id(b),
                            "operator_name": str(b.get("Operator") or "").strip(),
                            "model_name": model_val,
                            "collection_date": c_date,
                            "journey_date": str(row["travel_date"])[:10],
                            "booked_seats": b.get("Booked Seats"),
                            "actual_rate": b.get("Actual Rate"),
                            "collected_at": upd_at or f"{c_date} 00:00:00",
                            "record_status": str(row["status"]),
                        })
                c2.close()
            except Exception:
                pass

        stats["source_routes_collected"] = len(routes_seen)
        source_run_id = sorted(set(run_ids))[-1] if run_ids else f"TASK3_EMPTY_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        return records, source_run_id, stats

    def _reconcile_workbook(
        self,
        workbook_path: str,
        historical_grid: Dict[int, Dict[str, Dict[str, Any]]],
    ) -> Dict[str, int]:
        """Independently reopens the published workbook and reconciles every cell against historical SQLite."""
        wb = openpyxl.load_workbook(workbook_path, data_only=False)
        value_mismatches = 0
        formatting_mismatches = 0
        output_bus_blocks = 0
        journey_date_isos = [d.strftime("%Y-%m-%d") for d in self.dates]
        visible_coll_isos = [d.strftime("%Y-%m-%d") for d in self.visible_collection_dates]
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
                    # Verify full-width navy fill on last column Q (17)
                    q_fill = ws.cell(curr_r, 17).fill.start_color.rgb if ws.cell(curr_r, 17).fill else ""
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
        finally:
            wb.close()
        return {
            "output_bus_blocks": output_bus_blocks,
            "value_mismatches": value_mismatches,
            "formatting_mismatches": formatting_mismatches,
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
    ) -> Dict[str, Any]:
        """Executes Task 3 historical ingestion, 40-route Excel generation, and reconciliation."""
        t0 = time.perf_counter()
        if injected_records is not None:
            source_records = injected_records
            source_run_id = source_run_id_override or f"INJECTED_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
            src_stats = {
                "source_routes_collected": len({int(r["route_id"]) for r in source_records if r.get("route_id") is not None}),
                "missing_model_names": sum(1 for r in source_records if not r.get("model_name")),
                "missing_rate_values": sum(1 for r in source_records if r.get("actual_rate") is None),
                "ambiguous_timestamp_rejected": 0,
            }
        else:
            source_records, source_run_id, src_stats = self._collect_task2_source_records()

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
        save_ok, save_info = engine.save_atomic()

        reconcile = {"output_bus_blocks": 0, "value_mismatches": 0, "formatting_mismatches": 0}
        if save_ok:
            reconcile = self._reconcile_workbook(self.output_path, historical_grid)

        # Transaction-consistent automatic daily SQLite backup (retains latest 7 daily backups)
        backup_res = self.store.create_task3_backup(
            backup_dir=self.backup_dir,
            retention_count=7,
            as_of_date=self.current_ist_date,
        )
        storage_audit = self.store.get_task3_storage_audit()

        elapsed = round(time.perf_counter() - t0, 3)
        success = bool(
            save_ok
            and build_stats["total_sheets"] == 40
            and reconcile["value_mismatches"] == 0
            and reconcile["formatting_mismatches"] == 0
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
