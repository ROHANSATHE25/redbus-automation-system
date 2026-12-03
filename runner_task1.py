"""
Execution Orchestrator for Task 1: Complete RedBus Extraction for a Selected Travel Date.
Permitted Range: 17 November 2026 through 30 November 2026 inclusive (Default: 17 November 2026).
Supports resuming from checkpoint, processes all 40 route directions, updates Excel,
saves rolling checkpoints, and produces verified workbooks.
"""

import asyncio
import os
import sys
import time
from paths import PROJECT_DIR, DESKTOP_DIR, MASTER_WORKBOOK, BACKUP_DIR
from datetime import datetime, date
from typing import List, Dict, Any, Optional, Callable, Awaitable

from config import (
    START_DATE as TASK1_MIN_DATE,
    END_DATE as TASK1_MAX_DATE,
    TASK1_DEFAULT_DATE,
    DateResolution,
    resolve_date_config,
    validate_date,
)
from config_task1 import ROUTES_40, TARGET_DATE, BROWSER_CONFIG
from crawler_task1 import RedBusTask1Crawler
from excel_engine_task1 import Task1ExcelEngine
from instance_lock import InstanceLock
from isolated_worker_pool import IsolatedWorkerPool
from performance_profiler import PerformanceProfiler
from redbus_store import RedBusDataStore
from request_coordinator import RequestCoordinator
from task1_checkpoint_store import Task1CheckpointStore, TASK1_COMPLETED_STATUSES
from validation_pipeline import validate_task1_record
from worker_manager import get_optimal_worker_profile


def validate_task1_date(d: date) -> date:
    """Enforces permitted December 2026 range from config.py (1-Dec-2026 through 30-Dec-2026 inclusive)."""
    return validate_date(d, allow_past_in_window=True)


class Task1Runner:
    def __init__(
        self,
        target_date: Optional[date] = None,
        route_ids: Optional[List[int]] = None,
        headless: bool = True,
        output_desktop_file: Optional[str] = None,
        project_master_file: Optional[str] = None,
        progress_callback: Optional[Callable[[Dict[str, Any]], None]] = None,
        stop_event: Optional[Any] = None,
        max_workers: Optional[int] = None,
        checkpoint_db_path: Optional[str] = None,
        profiler: Optional[PerformanceProfiler] = None,
        coordinator: Optional[RequestCoordinator] = None,
        on_route_committed: Optional[Callable[[Dict[str, Any], List[Dict[str, Any]]], Awaitable[None]]] = None,
        date_config: Optional[DateResolution] = None,
        store_db_path: Optional[str] = None,
        skip_prerun_gate: bool = False,
    ):
        self._skip_prerun_gate = bool(skip_prerun_gate)
        # Freeze resolved December 2026 date configuration for the active run
        self.date_config = date_config or resolve_date_config()
        self.worker_profile = get_optimal_worker_profile("TASK1")
        self.collection_date: date = self.date_config.collection_date
        self.snapshot_id: str = self.date_config.snapshot_id
        self.snapshot_timestamp: str = self.date_config.snapshot_timestamp.strftime("%Y-%m-%d %H:%M:%S")
        self.target_date = validate_task1_date(target_date or self.date_config.task1_default_date)
        self.headless = headless
        self.progress_callback = progress_callback
        self.stop_event = stop_event
        self.max_workers = max(1, int(max_workers if max_workers is not None else self.worker_profile.network_workers))
        self.profiler = profiler or PerformanceProfiler(run_label="task1", mode="cold_live")
        self.coordinator = coordinator or RequestCoordinator(
            max_concurrent_requests=max(2, self.max_workers),
            max_requests_per_sec=6.0,
            profiler=self.profiler,
        )
        self.on_route_committed = on_route_committed

        self.project_dir = os.path.dirname(os.path.abspath(__file__))
        d_tag = self.target_date.strftime("%Y%m%d")
        c_tag = self.collection_date.strftime("%Y%m%d")
        self.checkpoint_db_path = checkpoint_db_path or os.path.join(
            self.project_dir, f"task1_checkpoint_{d_tag}_c{c_tag}.db"
        )
        self.checkpoint_store = Task1CheckpointStore(self.checkpoint_db_path)
        self.store = RedBusDataStore(
            store_db_path or os.path.join(self.project_dir, "redbus_master_store.db")
        )

        self.master_source = str(MASTER_WORKBOOK)
        if not os.path.exists(self.master_source):
            candidates = [
                str(DESKTOP_DIR / 'BUS ROUTE ANALYSIS.xlsx'),
                str(MASTER_WORKBOOK),
                str(DESKTOP_DIR / 'DUPLICATE OWNWARD.xlsx'),
            ]
            self.master_source = next((c for c in candidates if os.path.exists(c)), self.master_source)

        ts_date = self.target_date.strftime("%d%b%Y")
        default_output_name = f"Master_Bus_Route_Analysis_{ts_date}.xlsx"
        self.output_desktop = output_desktop_file or os.path.join(str(DESKTOP_DIR), default_output_name)
        self.project_master = project_master_file  # None by default so no extra timestamped backup is made

        if route_ids:
            self.routes = [r for r in ROUTES_40 if r["id"] in route_ids]
        else:
            self.routes = ROUTES_40

        self.excel_engine = Task1ExcelEngine(
            master_path=self.master_source,
            output_path=self.output_desktop,
            project_master_path=self.project_master,
            active_task2_dates=list(self.date_config.task2_active_dates),
        )
        self.crawler = RedBusTask1Crawler(headless=self.headless)
        self.audit_records: List[Dict[str, Any]] = []
        self.validation_failures_total: int = 0

    def _load_existing_audit(self) -> set:
        """
        Loads completed routes from PROCESSING_STATUS ONLY if collected on the SAME
        collection_date (today IST) for the same target_date. Never reuses yesterday's
        collection as today's fresh run.
        """
        completed_names = set()
        today_iso = self.collection_date.strftime("%Y-%m-%d")
        target_iso = self.target_date.strftime("%Y-%m-%d")
        if "PROCESSING_STATUS" in self.excel_engine.wb.sheetnames:
            ws_st = self.excel_engine.wb["PROCESSING_STATUS"]
            for r in range(2, ws_st.max_row + 1):
                r_name = ws_st.cell(r, 1).value
                st = ws_st.cell(r, 6).value
                req_d = ws_st.cell(r, 4).value
                ts_val = str(ws_st.cell(r, 15).value or "").strip()
                # Match route name, target date, AND same-day collection timestamp
                req_norm = str(req_d)[:10]
                if len(req_norm) == 10 and req_norm[2] == "-" and req_norm[5] == "-":
                    try:
                        req_norm = datetime.strptime(req_norm, "%d-%m-%Y").strftime("%Y-%m-%d")
                    except ValueError:
                        pass
                if (
                    r_name
                    and st == "SUCCESS"
                    and req_norm == target_iso
                    and ts_val[:10] == today_iso
                ):
                    completed_names.add(str(r_name).strip().lower())
                    self.audit_records.append({
                        "route_name": str(r_name).strip(),
                        "origin": str(ws_st.cell(r, 2).value or "").strip(),
                        "destination": str(ws_st.cell(r, 3).value or "").strip(),
                        "requested_date": self.target_date,
                        "redbus_doj": str(ws_st.cell(r, 5).value or target_iso).strip(),
                        "status": st,
                        "buses_reported": int(ws_st.cell(r, 7).value or 0),
                        "buses_collected": int(ws_st.cell(r, 8).value or 0),
                        "buses_written": int(ws_st.cell(r, 9).value or 0),
                        "new_rows_added": int(ws_st.cell(r, 10).value or 0),
                        "existing_rows_updated": int(ws_st.cell(r, 11).value or 0),
                        "verified_actual_fares": int(ws_st.cell(r, 12).value or 0),
                        "verified_seat_layouts": int(ws_st.cell(r, 13).value or 0),
                        "error_details": str(ws_st.cell(r, 14).value or "").strip(),
                        "timestamp": ts_val,
                    })
        return completed_names

    async def run(self) -> Dict[str, Any]:
        # Automatic Pre-Run Pricing & Booked-Seats Integrity Gate (Section 14)
        if not getattr(self, "_skip_prerun_gate", False):
            from validation_pipeline import run_prerun_integrity_gate
            gate = run_prerun_integrity_gate(os.path.dirname(os.path.abspath(__file__)), task_type="TASK1")
            if not gate["passed"]:
                print(f"[Task1Runner] BLOCKED by Integrity Gate ({gate['status']}): {gate['failures']}", flush=True)
                return {
                    "success": False,
                    "status": gate["status"],
                    "failures": gate["failures"],
                    "desktop_output": self.output_desktop,
                }

        n_routes = len(self.routes)
        t_str = self.target_date.strftime('%d-%b-%Y')
        t_iso = self.target_date.strftime('%Y-%m-%d')

        print("=" * 75)
        print("  REDBUS EXTRACTION ENGINE — TASK 1 (BUS LISTING COLLECTION)")
        print("=" * 75)
        print(f"  Selected Travel Date : {t_str}")
        print(f"  Total Directions     : {n_routes} (20 Onward, 20 Return)")
        print(f"  Desktop Output       : {self.output_desktop}")
        print(f"  Project Master       : {self.project_master}")
        print(f"  Browser Mode         : {'Headless' if self.headless else 'Headful'}")
        print("=" * 75)

        completed_routes = self._load_existing_audit()
        # Merge durable SQLite checkpoint records ONLY for today's collection_date (never reuse yesterday's run)
        pending_excel_route_keys: List[str] = []
        sqlite_rows = self.checkpoint_store.load_routes_for_date(
            self.target_date, collection_date=self.collection_date
        )
        routes_by_id = {r["id"]: r for r in self.routes}
        audit_by_route = {str(a.get("route_name", "")).strip().lower(): a for a in self.audit_records}

        def _sheet_has_rows_for_date(sheet_name: str, target_iso_str: str) -> bool:
            if sheet_name not in self.excel_engine.wb.sheetnames:
                return False
            ws_check = self.excel_engine.wb[sheet_name]
            for row_i in range(3, ws_check.max_row + 1):
                op_v = ws_check.cell(row_i, 1).value
                dt_v = ws_check.cell(row_i, 2).value
                if op_v and dt_v is not None and str(dt_v)[:10] == target_iso_str:
                    return True
            return False

        replayed_from_sqlite = 0
        for item in sqlite_rows:
            r_name_l = str(item["route_name"]).strip().lower()
            route_obj = routes_by_id.get(item["route_id"])
            if item["audit_entry"]:
                audit_by_route[r_name_l] = item["audit_entry"]
            if item["is_completed"] and item["status"] in TASK1_COMPLETED_STATUSES:
                completed_routes.add(r_name_l)
            if route_obj is not None and item["listings"]:
                needs_replay = (not item["excel_committed"]) or (
                    not _sheet_has_rows_for_date(route_obj["sheet_name"], t_iso)
                )
                if needs_replay:
                    self.excel_engine.update_route_listings(
                        route_obj["sheet_name"], item["listings"], self.target_date
                    )
                    replayed_from_sqlite += 1
                    pending_excel_route_keys.append(item["route_key"])
                    if self.on_route_committed:
                        await self.on_route_committed(route_obj, item["listings"])
        if replayed_from_sqlite > 0:
            print(f"  [SQLite Replay] Restored {replayed_from_sqlite} completed route sheet(s) into workbook for {t_str}.")

        self.audit_records = list(audit_by_route.values())
        print(f"  [Resume Status] Found {len(completed_routes)} already completed routes for {t_str} (SQLite DB: {os.path.basename(self.checkpoint_db_path)}).")

        total_buses_collected = sum(r["buses_collected"] for r in self.audit_records)
        total_seat_layouts = sum(r["verified_seat_layouts"] for r in self.audit_records)
        completed = len(completed_routes)

        pending_routes = [r for r in self.routes if r["display_route"].strip().lower() not in completed_routes]
        commit_lock = asyncio.Lock()
        source_blocked_event = asyncio.Event()
        consecutive_blocked_count = 0

        async def _process_one_route(crawler_inst: RedBusTask1Crawler, route: Dict[str, Any], worker_id: int = 0) -> None:
            nonlocal completed, total_buses_collected, total_seat_layouts, consecutive_blocked_count
            if self.stop_event and self.stop_event.is_set():
                return
            if source_blocked_event.is_set():
                # Circuit breaker open: record SOURCE_ACCESS_BLOCKED without making further blocked requests
                async with commit_lock:
                    r_name = route["display_route"]
                    audit_entry = {
                        "route_name": r_name,
                        "origin": route["from_city"],
                        "destination": route["to_city"],
                        "requested_date": self.target_date,
                        "redbus_doj": "",
                        "status": "SOURCE_ACCESS_BLOCKED",
                        "buses_reported": 0,
                        "buses_collected": 0,
                        "buses_written": 0,
                        "new_rows_added": 0,
                        "existing_rows_updated": 0,
                        "verified_actual_fares": 0,
                        "verified_seat_layouts": 0,
                        "error_details": "Collection halted by source-access circuit breaker after explicit RedBus Access Denied.",
                        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    }
                    audit_by_route[r_name.strip().lower()] = audit_entry
                    self.audit_records = list(audit_by_route.values())
                return

            r_id = route["id"]
            r_name = route["display_route"]
            s_name = route["sheet_name"]
            direction = route["direction"]

            t0 = time.perf_counter()
            await self.coordinator.acquire()
            try:
                fetch_res = await crawler_inst.fetch_route(route, self.target_date)
                st_raw = fetch_res.get("status", "FAILED")
                if st_raw in ("SUCCESS", "NO_LISTINGS", "PARTIAL_SEAT_LAYOUT_MISSING", "PARTIAL_RATE_UNVERIFIED"):
                    self.coordinator.record_success()
                    consecutive_blocked_count = 0
                elif st_raw in ("BLOCKED", "SOURCE_ACCESS_BLOCKED"):
                    self.coordinator.record_rate_limit(status_code=403)
                    consecutive_blocked_count += 1
                    if consecutive_blocked_count >= 2:
                        source_blocked_event.set()
                        print("    [Circuit Breaker] Explicit RedBus Access Denied detected. Halting further requests and preserving verified data.")
                else:
                    self.coordinator.record_rate_limit(status_code=500)
            finally:
                self.coordinator.release()
            self.profiler.record_duration("task1_route_fetch_sec", time.perf_counter() - t0)

            status = fetch_res["status"]
            raw_listings = fetch_res.get("listings") or []
            reported = fetch_res.get("buses_reported", 0)
            sl_ok = fetch_res.get("verified_seat_layouts", 0)
            redbus_doj = fetch_res.get("redbus_doj", "")
            err_detail = fetch_res.get("error_details", "")

            # Date Verification: reject listings whose verified date does not match selected date
            verified_listings = []
            for b in raw_listings:
                b_time = b.get("Booking Time")
                if b.get("doj_mismatch") or (b_time and str(b_time)[:10] != t_iso):
                    v_doj = b.get("actual_doj") or (str(b_time)[:10] if b_time else "UNKNOWN")
                    print(f"    [Date Mismatch Rejected] Bus '{b.get('Operator')}' date {v_doj} != requested {t_iso}")
                    continue
                verified_listings.append(b)

            collected = len(verified_listings)
            raw_buses_by_id = fetch_res.get("raw_buses_by_id") or {}
            seat_layouts_by_id = fetch_res.get("seat_layouts_by_id") or {}
            # Permanent Independent Rate & Provenance Quality Gate
            validated_listings = []
            val_failures_count = 0
            for b in verified_listings:
                svc_key = str(b.get("service_id") or "")
                raw_b = raw_buses_by_id.get(svc_key)
                sl_d = seat_layouts_by_id.get(svc_key)
                is_valid, reasons = validate_task1_record(
                    bus_record=b,
                    raw_bus=raw_b,
                    sl_data=sl_d,
                    requested_route_id=r_id,
                    requested_date=self.target_date,
                    execution_id=self.snapshot_id,
                )
                b["collection_date"] = self.collection_date.strftime("%Y-%m-%d")
                b["snapshot_id"] = self.snapshot_id
                b["snapshot_timestamp"] = self.snapshot_timestamp
                b["origin"] = route["from_city"]
                b["destination"] = route["to_city"]
                b["direction"] = route["direction"]
                b["validation_status"] = "VERIFIED" if is_valid else "UNVERIFIED"
                if not is_valid:
                    val_failures_count += 1
                    print(f"    [Validation Notice] Bus '{b.get('Operator')}': {'; '.join(reasons)}")
                validated_listings.append(b)
            if val_failures_count > 0:
                self.validation_failures_total += val_failures_count
                if status == "SUCCESS":
                    status = "VALIDATION_FAILED"
                    err_detail = f"{val_failures_count} record(s) failed independent rate validation"

            actual_fares_count = sum(1 for b in validated_listings if b.get("Actual Rate") is not None)

            async with commit_lock:
                completed += 1
                pct = (completed / n_routes) * 100
                print(f"\n[{completed:2d}/{n_routes} {pct:5.1f}%] [W{worker_id}] [{direction}] {r_name} (Sheet: '{s_name}')")
                print(f"    Status: {status} | Reported: {reported} | Collected: {collected} | Seat Layouts: {sl_ok}")

                write_stats = {"written": 0, "new_rows": 0, "existing_updated": 0}
                if verified_listings:
                    write_stats = self.excel_engine.update_route_listings(
                        s_name, verified_listings, self.target_date
                    )
                    total_buses_collected += collected
                    total_seat_layouts += sl_ok
                    print(f"    Excel Staged: {write_stats['written']} rows (New: {write_stats['new_rows']}, Updated: {write_stats['existing_updated']})")

                audit_entry = {
                    "route_name": r_name,
                    "origin": route["from_city"],
                    "destination": route["to_city"],
                    "requested_date": self.target_date,
                    "redbus_doj": redbus_doj or "",
                    "status": status,
                    "buses_reported": reported,
                    "buses_collected": collected,
                    "buses_written": write_stats["written"],
                    "new_rows_added": write_stats["new_rows"],
                    "existing_rows_updated": write_stats["existing_updated"],
                    "verified_actual_fares": actual_fares_count,
                    "verified_seat_layouts": sl_ok,
                    "error_details": err_detail,
                    "timestamp": fetch_res.get("timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
                }
                audit_by_route[r_name.strip().lower()] = audit_entry
                self.audit_records = list(audit_by_route.values())

                # Durable transactional SQLite commit per route (eliminates mid-run full Excel saves)
                with self.profiler.measure("task1_sqlite_commit_sec"):
                    self.checkpoint_store.persist_route(
                        route_id=r_id,
                        route_name=r_name,
                        target_date=self.target_date,
                        status=status,
                        listings=validated_listings,
                        audit_entry=audit_entry,
                        collection_date=self.collection_date,
                        snapshot_id=self.snapshot_id,
                    )
                    # Persist verified snapshot to shared Single Source of Truth store for Task 2 sync
                    # (Preserves exact route status: SUCCESS, PARTIAL_SEAT_LAYOUT_MISSING, RETRYABLE_FAILURE)
                    if validated_listings or status in TASK1_COMPLETED_STATUSES:
                        self.store.upsert_observations_and_job(
                            task_scope="TASK1",
                            route_id=r_id,
                            travel_date=self.target_date,
                            listings=validated_listings,
                            status=status,
                            source_provenance=f"task1_live:{self.snapshot_id}",
                            audit_entry=audit_entry,
                            buses_reported=reported,
                            seat_layouts_verified=sl_ok,
                            pagination_complete=(status in TASK1_COMPLETED_STATUSES),
                            last_error=err_detail,
                            fetched_at=self.snapshot_timestamp,
                        )
                c_iso = self.collection_date.strftime("%Y-%m-%d")
                pending_excel_route_keys.append(f"{r_id}_{t_iso}_{c_iso}")

                if self.progress_callback:
                    self.progress_callback({
                        "status": status,
                        "route_id": r_id,
                        "route_name": r_name,
                        "travel_date": self.target_date,
                        "completed_count": completed,
                        "total_count": n_routes,
                        "buses_collected": collected,
                        "buses_written": write_stats["written"],
                        "verified_seat_layouts": sl_ok,
                        "message": f"Completed Route #{r_id} {r_name} for {t_str}: {status}",
                    })

            if self.on_route_committed and status in TASK1_COMPLETED_STATUSES:
                await self.on_route_committed(route, verified_listings)

        try:
            if not pending_routes:
                print("  All routes already completed for this date.")
            elif self.max_workers <= 1 or len(pending_routes) == 1:
                await self.crawler.start()
                try:
                    for route in pending_routes:
                        if self.stop_event and self.stop_event.is_set():
                            print("\n[Task1Runner] Safe-Stop requested. Stopping safely...")
                            break
                        await _process_one_route(self.crawler, route, 0)
                finally:
                    await self.crawler.close()
            else:
                pool = IsolatedWorkerPool(
                    worker_factory=lambda wid: RedBusTask1Crawler(headless=self.headless),
                    worker_start=lambda c: c.start(),
                    worker_close=lambda c: c.close(),
                    max_workers=self.max_workers,
                    stop_event=self.stop_event,
                )
                await pool.run(pending_routes, _process_one_route)

        finally:
            # Single coordinated final Excel publication
            print("\nFinalizing Task 1 workbook (single coordinated write)...")
            with self.profiler.measure("task1_excel_finalize_sec"):
                self.excel_engine.finalize(self.audit_records, target_date=self.target_date)
            if pending_excel_route_keys:
                self.checkpoint_store.mark_excel_committed(pending_excel_route_keys)

        # Automatic Post-Run Saved Workbook Validation Gate (Section 20)
        from validation_pipeline import audit_saved_workbook_formulas_and_integrity
        post_audit = audit_saved_workbook_formulas_and_integrity(self.output_desktop)
        print(
            f"  [Post-Run Workbook Audit] status={post_audit['status']} | "
            f"sheets={post_audit['total_route_sheets']}/40 | rows={post_audit['total_bus_rows']} | "
            f"formula_mm={post_audit['formula_mismatches']} | fmt_mm={post_audit['format_mismatches']} | "
            f"row_ref_err={post_audit['row_ref_errors']}",
            flush=True,
        )

        self._print_execution_summary(total_buses_collected, total_seat_layouts)
        all_success = (
            completed == n_routes
            and n_routes > 0
            and bool(post_audit.get("passed"))
            and all(r.get("status") in ("SUCCESS", "NO_LISTINGS") for r in self.audit_records)
        )
        return {
            "success": all_success,
            "completed_routes": completed,
            "total_routes": n_routes,
            "total_buses": total_buses_collected,
            "output_desktop": self.output_desktop,
            "final_workbook": self.output_desktop,
            "post_run_audit": {k: v for k, v in post_audit.items() if k != "per_route_summary"},
        }

    def _print_execution_summary(self, total_buses: int, total_layouts: int):
        status_counts = {}
        for r in self.audit_records:
            st = r["status"]
            status_counts[st] = status_counts.get(st, 0) + 1

        print("\n" + "=" * 75)
        print("  TASK 1 EXECUTION COMPLETE SUMMARY")
        print("=" * 75)
        print(f"  Travel Date                : {self.target_date.strftime('%d-%b-%Y')}")
        print(f"  Total Routes Processed     : {len(self.audit_records)}")
        print(f"  Total Bus Listings Saved   : {total_buses}")
        print(f"  Verified Seat Layouts      : {total_layouts}")
        print("\n  Status Breakdown:")
        for st, count in sorted(status_counts.items()):
            bar = "█" * min(count * 2, 40)
            print(f"    {st:<20} {count:3d}  {bar}")
        print("\n  Outputs Generated:")
        print(f"    1. Desktop Complete File : {self.output_desktop}")
        print(f"    2. Project Master File   : {self.project_master}")
        print("=" * 75)


if __name__ == "__main__":
    runner = Task1Runner()
    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())
    asyncio.run(runner.run())
