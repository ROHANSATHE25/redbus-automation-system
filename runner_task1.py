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
from coverage_ledger import (
    CoverageLedgerEntry,
    RouteDateCoverageLedger,
    classify_route_date_status,
    detect_duplicate_bus_identities,
)
from crawler_task1 import RedBusTask1Crawler
from website_verifier import build_dom_evidence_map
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
        execution_mode: str = "NEW_RUN",
        run_id: Optional[str] = None,
    ):
        from execution_modes import (
            validate_execution_mode,
            generate_run_id,
            generate_snapshot_id,
            EXEC_MODE_NEW_RUN,
        )

        self._skip_prerun_gate = bool(skip_prerun_gate)
        self.execution_mode = validate_execution_mode(execution_mode)
        # Freeze resolved December 2026 date configuration for the active run
        self.date_config = date_config or resolve_date_config()
        self.worker_profile = get_optimal_worker_profile("TASK1")
        self.collection_date: date = self.date_config.collection_date
        self.run_id: str = run_id or generate_run_id("T1")
        self.snapshot_id: str = (
            generate_snapshot_id("T1SNAP")
            if self.execution_mode == EXEC_MODE_NEW_RUN
            else self.date_config.snapshot_id
        )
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
        self._dom_evidence_map: Dict[Any, Dict[str, Any]] = {}
        self.coverage_ledger = RouteDateCoverageLedger()
        self.coverage_ledger_path = os.path.join(
            self.project_dir, f"task1_coverage_ledger_{d_tag}_c{c_tag}.json"
        )

    def _load_existing_audit(self) -> set:
        """
        Loads completed routes ONLY when execution_mode == RESUME_RUN and the record
        matches the same collection_date and target_date.
        In NEW_RUN mode, never reuses completed observations from an earlier independent run
        (while preserving historical checkpoints on disk).
        """
        if getattr(self, "execution_mode", "NEW_RUN") == "NEW_RUN":
            return set()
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

                # Wire live DOM listing cards captured during navigation into website verification evidence map
                dom_cards = fetch_res.get("dom_cards") or []
                if dom_cards:
                    route_dom_map = build_dom_evidence_map(
                        sheet_name=s_name,
                        dom_cards=dom_cards,
                        listings=validated_listings,
                        travel_date_iso=None,
                    )
                    self._dom_evidence_map.update(route_dom_map)

                # Record explicit route-date entry in production Coverage Ledger
                inv_meta = fetch_res.get("inventory_metadata") or {}
                dup_info = detect_duplicate_bus_identities(validated_listings)
                source_avail = status not in ("SOURCE_ACCESS_BLOCKED", "BLOCKED")
                resp_valid = status not in ("FAILED", "RETRYABLE_FAILURE", "DATE_NOT_VERIFIED", "SOURCE_ACCESS_BLOCKED", "BLOCKED")
                ledger_status = classify_route_date_status(
                    expected_source_count=reported if resp_valid else None,
                    retrieved_listing_count=collected,
                    extracted_rates_count=actual_fares_count,
                    retrieved_seat_layouts_count=sl_ok,
                    rate_mismatches=val_failures_count,
                    identity_mismatches=dup_info.get("duplicate_count", 0),
                    source_available=source_avail,
                    source_response_valid=resp_valid,
                    website_evidence_verified=bool(dom_cards),
                )
                self.coverage_ledger.record(
                    CoverageLedgerEntry(
                        route_id=r_id,
                        route_name=r_name,
                        journey_date=t_iso,
                        expected_source_count=reported if resp_valid else None,
                        retrieved_listing_count=collected,
                        unique_service_count=dup_info.get("unique_identities", collected),
                        extracted_rates_count=actual_fares_count,
                        retrieved_seat_layouts_count=sl_ok,
                        written_excel_records_count=write_stats["written"],
                        missing_records_count=max(0, (reported or 0) - collected),
                        rejected_records_count=max(0, len(raw_listings) - collected),
                        retry_count=0,
                        source_available=source_avail,
                        verification_status=ledger_status,
                        failure_reason=err_detail,
                        private_expected_count=inv_meta.get("private_count"),
                        rtc_collapsed_count=int(inv_meta.get("rtc_collapsed_count", 0) or 0),
                        duplicate_identities_count=dup_info.get("duplicate_count", 0),
                        website_dom_cards_captured=len(dom_cards),
                        website_verification_status="CAPTURED" if dom_cards else "UNAVAILABLE",
                    )
                )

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
            # Single coordinated final Excel publication via Pre-Publication Quality Gate
            print("\nFinalizing Task 1 workbook (staged pre-publication quality gate)...")
            from publication_gate import stage_and_publish_workbook
            from website_verifier import verify_task1_workbook_against_website

            web_ver_holder: Dict[str, Any] = {}

            def _t1_save_candidate(staging_path: str) -> None:
                orig_out = self.excel_engine.output_path
                try:
                    self.excel_engine.output_path = staging_path
                    self.excel_engine.finalize(self.audit_records, target_date=self.target_date)
                finally:
                    self.excel_engine.output_path = orig_out

            def _t1_extra_validator(candidate_path: str) -> Dict[str, Any]:
                wv = verify_task1_workbook_against_website(
                    candidate_path,
                    self.target_date,
                    self._dom_evidence_map,
                    collection_timestamp=self.snapshot_timestamp,
                )
                web_ver_holder["summary"] = wv
                return {
                    "passed": (wv.get("pricing_mismatches", 0) == 0 and wv.get("booked_seat_mismatches", 0) == 0),
                    "website_verification": {k: v for k, v in wv.items() if k != "records"},
                }

            with self.profiler.measure("task1_excel_finalize_sec"):
                pub_res = stage_and_publish_workbook(
                    save_candidate_fn=_t1_save_candidate,
                    final_path=self.output_desktop,
                    run_date=self.collection_date,
                    extra_validator=_t1_extra_validator,
                    store=self.store,
                    run_id=self.run_id,
                    snapshot_id=self.snapshot_id,
                )
            if pub_res.get("published") and pending_excel_route_keys:
                self.checkpoint_store.mark_excel_committed(pending_excel_route_keys)

        post_audit = pub_res.get("audit") or {"passed": False, "status": "AUDIT_FAILED", "total_route_sheets": 0, "total_bus_rows": 0, "formula_mismatches": 0, "format_mismatches": 0, "row_ref_errors": 0, "datetime_errors": 0}
        web_ver = web_ver_holder.get("summary") or {
            "final_status": "WEBSITE VERIFICATION UNAVAILABLE",
            "total_website_records_checked": 0,
            "total_records": 0,
            "website_verification_coverage_pct": 0.0,
            "exact_pricing_matches": 0,
            "acceptable_rate_differences": 0,
            "pricing_mismatches": 0,
            "booked_seat_mismatches": 0,
            "records": [],
        }
        try:
            self.store.record_website_verifications(self.run_id, self.snapshot_id, web_ver.get("records", []))
        except Exception as wv_err:
            print(f"  [Warning] Failed to persist Task 1 website verifications: {wv_err}", flush=True)

        # Ensure every configured route is accounted for in the Coverage Ledger (even resumed/blocked routes)
        for route_cfg in self.routes:
            lkey = f"{route_cfg['id']}_{t_iso}"
            if lkey not in self.coverage_ledger.entries:
                ae = audit_by_route.get(route_cfg["display_route"].strip().lower())
                if ae:
                    ae_st = str(ae.get("status") or "NOT_VERIFIED")
                    s_avail = ae_st not in ("SOURCE_ACCESS_BLOCKED", "BLOCKED")
                    r_valid = ae_st in ("SUCCESS", "NO_LISTINGS", "PARTIAL_SEAT_LAYOUT_MISSING", "PARTIAL_RATE_UNVERIFIED")
                    rep = int(ae.get("buses_reported", 0) or 0)
                    col = int(ae.get("buses_collected", 0) or 0)
                    rates_c = int(ae.get("verified_actual_fares", col) or 0)
                    sl_c = int(ae.get("verified_seat_layouts", 0) or 0)
                    l_st = classify_route_date_status(
                        expected_source_count=rep if r_valid else None,
                        retrieved_listing_count=col,
                        extracted_rates_count=rates_c,
                        retrieved_seat_layouts_count=sl_c,
                        source_available=s_avail,
                        source_response_valid=r_valid,
                        website_evidence_verified=False,
                    )
                    self.coverage_ledger.record(
                        CoverageLedgerEntry(
                            route_id=route_cfg["id"],
                            route_name=route_cfg["display_route"],
                            journey_date=t_iso,
                            expected_source_count=rep if r_valid else None,
                            retrieved_listing_count=col,
                            unique_service_count=col,
                            extracted_rates_count=rates_c,
                            retrieved_seat_layouts_count=sl_c,
                            written_excel_records_count=int(ae.get("buses_written", 0) or 0),
                            missing_records_count=max(0, rep - col),
                            rejected_records_count=0,
                            retry_count=0,
                            source_available=s_avail,
                            verification_status=l_st,
                            failure_reason=str(ae.get("error_details") or ""),
                            website_verification_status="UNAVAILABLE",
                        )
                    )
                else:
                    self.coverage_ledger.record(
                        CoverageLedgerEntry(
                            route_id=route_cfg["id"],
                            route_name=route_cfg["display_route"],
                            journey_date=t_iso,
                            expected_source_count=None,
                            retrieved_listing_count=0,
                            unique_service_count=0,
                            extracted_rates_count=0,
                            retrieved_seat_layouts_count=0,
                            written_excel_records_count=0,
                            missing_records_count=0,
                            rejected_records_count=0,
                            retry_count=0,
                            source_available=True,
                            verification_status="NOT_VERIFIED",
                            failure_reason="Route not executed in this run",
                            website_verification_status="UNAVAILABLE",
                        )
                    )
        ledger_summary = self.coverage_ledger.summary()
        try:
            self.coverage_ledger.export_json(self.coverage_ledger_path)
        except Exception as leg_err:
            print(f"  [Warning] Failed to export Task 1 coverage ledger: {leg_err}", flush=True)
        print(
            f"  [Pre-Publication Gate] published={pub_res['published']} | status={pub_res['status']} | "
            f"sheets={post_audit.get('total_route_sheets')}/40 | rows={post_audit.get('total_bus_rows')} | "
            f"formula_mm={post_audit.get('formula_mismatches')} | fmt_mm={post_audit.get('format_mismatches')} | "
            f"row_ref_err={post_audit.get('row_ref_errors')} | dt_err={post_audit.get('datetime_errors')}",
            flush=True,
        )
        print(
            f"  [Website-to-Excel Audit] status={web_ver['final_status']} | "
            f"checked={web_ver['total_website_records_checked']}/{web_ver['total_records']} "
            f"({web_ver['website_verification_coverage_pct']:.2f}%) | "
            f"exact={web_ver['exact_pricing_matches']} | within_30={web_ver.get('acceptable_rate_differences', 0)} | "
            f"rate_mm={web_ver['pricing_mismatches']} | booked_mm={web_ver['booked_seat_mismatches']}",
            flush=True,
        )

        self._print_execution_summary(total_buses_collected, total_seat_layouts)
        all_success = (
            completed == n_routes
            and n_routes > 0
            and bool(pub_res.get("published"))
            and bool(post_audit.get("passed"))
            and web_ver.get("pricing_mismatches", 0) == 0
            and web_ver.get("booked_seat_mismatches", 0) == 0
            and all(r.get("status") in ("SUCCESS", "NO_LISTINGS") for r in self.audit_records)
        )
        return {
            "success": all_success,
            "published": bool(pub_res.get("published")),
            "publication_status": pub_res.get("status"),
            "completed_routes": completed,
            "total_routes": n_routes,
            "total_buses": total_buses_collected,
            "output_desktop": self.output_desktop,
            "final_workbook": self.output_desktop,
            "post_run_audit": {k: v for k, v in post_audit.items() if k != "per_route_summary"},
            "website_verification": {k: v for k, v in web_ver.items() if k != "records"},
            "coverage_ledger_summary": ledger_summary,
            "coverage_ledger_path": self.coverage_ledger_path,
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
