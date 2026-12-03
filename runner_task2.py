"""
Orchestration Runner for Task 2: BOOKED and RATE Automation.
Dates: Selectable start date (default 20-Nov-2026) through 30-Nov-2026 inclusive.
Uses verified Task 1 records as reference population, performs bus matching,
extracts real-time BOOKED seats and actual RATE, persists each validated work item
to a transactional SQLite checkpoint store before marking complete, and writes
results via one coordinated atomic Excel save to TASK2_BOOKED_RATE.
"""

import asyncio
import json
import os
import re
import shutil
import sys
import time
from paths import PROJECT_DIR, DESKTOP_DIR, MASTER_WORKBOOK, BACKUP_DIR, get_final_workbook_path
from datetime import datetime, date
from typing import List, Dict, Any, Optional, Callable, Tuple

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from config import DateResolution, resolve_date_config
from config_task1 import ROUTES_40
from config_task2 import (
    START_DATE,
    END_DATE,
    TASK2_DEFAULT_START,
    TASK2_HARD_END_DATE,
    get_required_dates,
    validate_date,
)
from crawler_task2 import Task2RedBusCrawler, _sleep
from excel_engine_task2 import Task2ExcelEngine
from instance_lock import InstanceLock
from isolated_worker_pool import IsolatedWorkerPool
from performance_profiler import PerformanceProfiler
from redbus_store import RedBusDataStore
from request_coordinator import RequestCoordinator
from task2_checkpoint_store import Task2CheckpointStore, COMPLETED_STATUSES
from worker_manager import get_optimal_worker_profile


class Task2Runner:
    def __init__(
        self,
        start_date: Optional[date] = None,
        end_date: Optional[date] = None,
        task1_ref_date: Optional[date] = None,
        headless: bool = True,
        output_desktop_file: Optional[str] = None,
        batch_save_interval: int = 0,
        progress_callback: Optional[Callable[[Dict[str, Any]], None]] = None,
        stop_event: Optional[Any] = None,
        checkpoint_db_path: Optional[str] = None,
        max_workers: Optional[int] = None,
        route_ids: Optional[List[int]] = None,
        profiler: Optional[PerformanceProfiler] = None,
        coordinator: Optional[RequestCoordinator] = None,
        date_config: Optional[DateResolution] = None,
        store_db_path: Optional[str] = None,
        skip_prerun_gate: bool = False,
    ):
        self._skip_prerun_gate = bool(skip_prerun_gate)
        # Freeze resolved December 2026 date configuration for the active run
        self.date_config = date_config or resolve_date_config()
        self.worker_profile = get_optimal_worker_profile("TASK2")
        self.collection_date: date = self.date_config.collection_date
        self.snapshot_id: str = self.date_config.snapshot_id
        self.snapshot_timestamp: str = self.date_config.snapshot_timestamp.strftime("%Y-%m-%d %H:%M:%S")
        self.window_expired: bool = (start_date is None and self.date_config.task2_window_expired)

        eff_start = start_date or self.date_config.task2_effective_start_date or TASK2_DEFAULT_START
        eff_end = min(end_date or TASK2_HARD_END_DATE, TASK2_HARD_END_DATE)
        self.start_date = validate_date(eff_start)
        self.end_date = validate_date(eff_end)
        if self.start_date > self.end_date:
            raise ValueError(f"Task 2 start date {self.start_date} cannot be after end date {self.end_date}")

        self.task1_ref_date = task1_ref_date or self.start_date
        self.headless = headless
        self.batch_save_interval = max(0, int(batch_save_interval))
        self.progress_callback = progress_callback
        self.stop_event = stop_event
        self.max_workers = max(1, int(max_workers if max_workers is not None else self.worker_profile.network_workers))
        self.route_ids = set(route_ids) if route_ids else None
        self.profiler = profiler or PerformanceProfiler(run_label="task2", mode="cold_live")
        self.coordinator = coordinator or RequestCoordinator(
            max_concurrent_requests=max(2, self.max_workers),
            max_requests_per_sec=6.0,
            profiler=self.profiler,
        )
        self.project_dir = os.path.dirname(os.path.abspath(__file__))
        range_tag = f"{self.start_date.strftime('%Y%m%d')}_to_{self.end_date.strftime('%Y%m%d')}_c{self.collection_date.strftime('%Y%m%d')}"
        self.checkpoint_file = os.path.join(
            self.project_dir,
            f"task2_checkpoint_{range_tag}.json",
        )
        self.checkpoint_db_path = checkpoint_db_path or os.path.join(
            self.project_dir,
            f"task2_checkpoint_{range_tag}.db",
        )
        self.checkpoint_store = Task2CheckpointStore(self.checkpoint_db_path)
        self.store = RedBusDataStore(
            store_db_path or os.path.join(self.project_dir, "redbus_master_store.db")
        )

        self.checkpoint_data = self._load_checkpoint()
        self.retry_metadata: Dict[str, Any] = self.checkpoint_data.setdefault("retry_metadata", {})
        self.route_date_status: Dict[str, str] = {}
        for rec in self.checkpoint_data.get("audit_records", []):
            rid = rec.get("route_id")
            req_d = str(rec.get("requested_date") or "")[:10]
            if rid is not None and req_d:
                self.route_date_status[f"{rid}_{req_d}"] = str(rec.get("status") or "")

        # Merge authoritative transactional SQLite checkpoint items into in-memory state
        self._uncommitted_sqlite_items: List[Dict[str, Any]] = []
        self._merge_sqlite_checkpoint()

        # Single designated final workbook
        default_name = f"Master_Bus_Route_Analysis_{self.start_date.strftime('%d%b%Y')}.xlsx"
        self.desktop_output = output_desktop_file or str(DESKTOP_DIR / default_name)

        self.crawler = Task2RedBusCrawler(headless=self.headless)
        self.excel_engine = Task2ExcelEngine(
            self.desktop_output,
            start_date=self.start_date,
            end_date=self.end_date,
        )

        for rec in self.checkpoint_data.get("audit_records", []):
            self.excel_engine.record_audit_entry(rec)

    def _merge_sqlite_checkpoint(self) -> None:
        """Merges durable SQLite checkpoint records ONLY for today's collection_date."""
        sqlite_items = self.checkpoint_store.load_items_in_range(
            self.start_date, self.end_date, collection_date=self.collection_date
        )
        if not sqlite_items:
            return

        completed_set = set(self.checkpoint_data.get("completed_keys", []))
        audit_by_key: Dict[str, Dict[str, Any]] = {}
        for rec in self.checkpoint_data.get("audit_records", []):
            rid = rec.get("route_id")
            req_d = str(rec.get("requested_date") or "")[:10]
            if rid is not None and req_d:
                audit_by_key[f"{rid}_{req_d}"] = rec

        uncommitted: List[Dict[str, Any]] = []
        for item in sqlite_items:
            ck = item["combo_key"]
            st = item["status"]
            self.route_date_status[ck] = st
            self.retry_metadata[ck] = {
                "attempts": item["attempts"],
                "last_attempt": item["updated_at"],
                "last_status": st,
            }
            if item["audit_entry"]:
                audit_by_key[ck] = item["audit_entry"]
            if item["is_completed"] and st in COMPLETED_STATUSES:
                completed_set.add(ck)
            else:
                completed_set.discard(ck)
            if not item["excel_committed"]:
                uncommitted.append(item)

        self.checkpoint_data["completed_keys"] = sorted(completed_set)
        self.checkpoint_data["audit_records"] = list(audit_by_key.values())
        self.checkpoint_data["retry_metadata"] = self.retry_metadata
        self._uncommitted_sqlite_items = uncommitted
        print(
            f"[Task2Runner] Loaded SQLite checkpoint ({os.path.basename(self.checkpoint_db_path)}): "
            f"{len(sqlite_items)} persisted items, {len(uncommitted)} pending Excel replay."
        )

    async def _replay_uncommitted_sqlite_items(self) -> List[str]:
        """
        Replays durably persisted SQLite work items that were not yet committed to Excel
        (e.g., after an interrupted run) into the in-memory workbook so no work is lost.
        Returns the list of replayed combo_keys awaiting coordinated Excel commit.
        """
        if not self._uncommitted_sqlite_items:
            return []

        routes_by_id = {r["id"]: r for r in ROUTES_40}
        replayed_keys: List[str] = []
        registered_routes: set = set()

        for item in self._uncommitted_sqlite_items:
            route = routes_by_id.get(item["route_id"])
            if not route:
                continue
            if route["id"] not in registered_routes:
                ref_listings = await self._ensure_task1_reference_data(route)
                self.excel_engine.register_reference_buses(route, ref_listings)
                registered_routes.add(route["id"])

            travel_date = datetime.strptime(item["travel_date"][:10], "%Y-%m-%d").date()
            self.excel_engine.update_route_date_data(route, item["listings"], travel_date)
            if item["audit_entry"]:
                self.excel_engine.record_audit_entry(item["audit_entry"])
            replayed_keys.append(item["combo_key"])

        self._uncommitted_sqlite_items = []
        if replayed_keys:
            print(f"[Task2Runner] Replayed {len(replayed_keys)} uncommitted SQLite items into workbook.")
        return replayed_keys

    async def _commit_excel_and_sync_checkpoint(self, pending_excel_keys: List[str]) -> bool:
        """
        Performs one coordinated atomic Excel write and marks all pending SQLite items
        as excel_committed only after atomic replacement succeeds.
        """
        save_ok = await asyncio.to_thread(self.excel_engine.save_atomic)
        if save_ok:
            if pending_excel_keys:
                self.checkpoint_store.mark_excel_committed(list(pending_excel_keys))
                pending_excel_keys.clear()
            self._save_checkpoint()
        return save_ok

    def _load_checkpoint(self) -> Dict[str, Any]:
        """Loads and validates range-specific checkpoint file against start_date and end_date bounds."""
        if os.path.exists(self.checkpoint_file):
            try:
                with open(self.checkpoint_file, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    raw_keys = data.get("completed_keys", []) or data.get("completed_combos", [])
                    raw_recs = data.get("audit_records", [])

                    # Boundary validation: ensure records from other ranges are excluded
                    valid_recs = []
                    for rec in raw_recs:
                        r_d_str = str(rec.get("requested_date") or "")[:10]
                        try:
                            r_d = datetime.strptime(r_d_str, "%Y-%m-%d").date()
                            if self.start_date <= r_d <= self.end_date:
                                valid_recs.append(rec)
                        except ValueError:
                            pass

                    valid_keys = []
                    for k in raw_keys:
                        parts = k.split("_")
                        if len(parts) >= 2:
                            try:
                                kd = datetime.strptime(parts[1], "%Y-%m-%d").date()
                                if self.start_date <= kd <= self.end_date:
                                    valid_keys.append(k)
                            except ValueError:
                                pass

                    # Cleanse completed_keys: remove any keys that had failed/persistent upstream failure status
                    latest_audit_status = {}
                    for r in valid_recs:
                        if r.get("route_id") and r.get("requested_date"):
                            latest_audit_status[f"{r.get('route_id')}_{r.get('requested_date')}"] = r.get("status")

                    sanitized_keys = [
                        k for k in valid_keys
                        if latest_audit_status.get(k) not in ("PERSISTENT_UPSTREAM_FAILURE", "FAILED", "SOURCE_ACCESS_BLOCKED")
                    ]

                    # Prevent old checkpoint metadata from incorrectly exhausting a new operation's retry budget
                    retry_meta = data.get("retry_metadata", {})
                    for k, st in latest_audit_status.items():
                        if st in ("PERSISTENT_UPSTREAM_FAILURE", "FAILED", "SOURCE_ACCESS_BLOCKED") and k in retry_meta:
                            retry_meta[k]["attempts"] = 0

                    print(f"[Task2Runner] Loaded checkpoint ({os.path.basename(self.checkpoint_file)}) with {len(sanitized_keys)} valid completed entries.")
                    return {
                        "completed_keys": sanitized_keys,
                        "audit_records": valid_recs,
                        "retry_metadata": retry_meta,
                    }
            except Exception as e:
                print(f"[Warning] Failed to load checkpoint {self.checkpoint_file}: {e}")
        return {
            "completed_keys": [],
            "audit_records": [],
            "retry_metadata": {},
        }

    def _should_rerun_combo(self, route: Dict[str, Any], d: date, completed_set: set) -> bool:
        """Returns True if route+date is incomplete/failed or not yet persisted in completed_set."""
        combo_key = f"{route['id']}_{d.strftime('%Y-%m-%d')}"
        st = self.route_date_status.get(combo_key, "")

        # Definitively completed
        if st in (
            "SUCCESS",
            "SUCCESS_COMPLETE",
            "SUCCESS_REFERENCE_COMPLETE_WITH_EXTRA_INVENTORY_DISCREPANCY",
            "VERIFIED_NO_SERVICE",
            "NO_LISTINGS",
        ):
            return False

        # Bounded retry: if maximum attempts exhausted, do not retry
        meta = self.checkpoint_data.get("retry_metadata", {}).get(combo_key, {})
        if meta.get("attempts", 0) >= 3:
            return False

        if st in (
            "INCOMPLETE",
            "FAILED",
            "DATE_NOT_VERIFIED",
            "RETRYABLE_FAILURE",
            "INCOMPLETE_PAGINATION",
            "PARTIAL_REFERENCE_MISSING",
            "MISSING_RATE",
            "MISSING_SEAT_DATA",
            "DATA_MISSING",
            "BLOCKED_403",
            "RATE_LIMITED_429",
            "TRANSIENT_UPSTREAM_FAILURE",
            "SOURCE_ACCESS_BLOCKED",
        ):
            return True

        if combo_key not in completed_set:
            return True

        return False

    def _save_checkpoint(self):
        try:
            self.checkpoint_data["retry_metadata"] = self.retry_metadata
            pid = os.getpid()
            now_ms = int(time.time() * 1000)
            tmp_file = f"{self.checkpoint_file}.tmp_{pid}_{now_ms}"
            with open(tmp_file, "w", encoding="utf-8") as f:
                json.dump(self.checkpoint_data, f, indent=2, default=str)
            for attempt in range(5):
                try:
                    os.replace(tmp_file, self.checkpoint_file)
                    break
                except PermissionError:
                    time.sleep(0.05 * (attempt + 1))
            else:
                os.replace(tmp_file, self.checkpoint_file)
        except Exception as e:
            print(f"[Warning] Failed to save checkpoint: {e}")

    @staticmethod
    def _parse_date_component(val: Any) -> Tuple[Optional[date], bool]:
        """
        Attempts to parse a date component from a cell value.
        Returns (parsed_date, is_explicit_date_present).
        - If val is None or empty string: returns (None, False).
        - If val is datetime or date: returns (val.date() if isinstance(val, datetime) else val, True).
        - If val is a string:
            - Tries standard date formats. If matched, returns (parsed_date, True).
            - If it is clearly just a time (e.g. '21:00', '09:30 PM'): returns (None, False).
            - If it contains text that is neither a pure time nor a valid date: returns (None, True) [invalid date].
        """
        if val is None:
            return None, False
        if isinstance(val, datetime):
            return val.date(), True
        if isinstance(val, date):
            return val, True

        s = str(val).strip()
        if not s:
            return None, False

        # Pure time pattern: HH:MM, HH:MM:SS, HH:MM AM/PM
        if re.match(r"^\d{1,2}:\d{2}(:\d{2})?\s*(?:AM|PM|am|pm)?$", s):
            return None, False

        # Formats with or without time
        date_formats = [
            "%Y-%m-%d",
            "%Y-%m-%d %H:%M:%S",
            "%Y-%m-%d %H:%M",
            "%d-%b-%Y",
            "%d-%b-%Y %H:%M:%S",
            "%d-%b-%Y %H:%M",
            "%d-%b-%y",
            "%d-%m-%Y",
            "%d-%m-%Y %H:%M:%S",
            "%d-%m-%Y %H:%M",
            "%m/%d/%Y",
            "%m/%d/%Y %H:%M:%S",
            "%Y/%m/%d",
        ]
        for fmt in date_formats:
            try:
                return datetime.strptime(s, fmt).date(), True
            except ValueError:
                pass

        # Check prefix of 10 or 11 characters
        if len(s) >= 10:
            for fmt in ["%Y-%m-%d", "%d-%b-%Y", "%d-%m-%Y", "%m/%d/%Y", "%Y/%m/%d"]:
                try:
                    return datetime.strptime(s[:10], fmt).date(), True
                except ValueError:
                    pass
            if len(s) >= 11:
                try:
                    return datetime.strptime(s[:11], "%d-%b-%Y").date(), True
                except ValueError:
                    pass

        # Non-empty string that is neither pure time nor a valid date -> invalid explicit date representation
        return None, True

    @classmethod
    def _verify_row_reference_date(cls, b_time: Any, dep_time: Any, ref_date: date) -> bool:
        """
        Validates that a row from Task 1 reference belongs to ref_date.
        Rules:
        1. Parse date component from Column 2 (b_time) and Column 16 (dep_time).
        2. If either field has an explicit date component that does not match ref_date, reject.
        3. If either field has an invalid/ambiguous date format, reject.
        4. If neither field has explicit date information, reject (unverified date).
        5. Accept if and only if at least one field has an explicit date matching ref_date and neither conflicts.
        """
        b_date, b_has_date = cls._parse_date_component(b_time)
        dep_date, dep_has_date = cls._parse_date_component(dep_time)

        if b_has_date:
            if b_date is None or b_date != ref_date:
                return False

        if dep_has_date:
            if dep_date is None or dep_date != ref_date:
                return False

        if not b_has_date and not dep_has_date:
            return False

        return True

    def _get_existing_task1_buses_for_route(self, sheet_name: str) -> List[Dict[str, Any]]:
        """Extracts existing Task 1 listings for the reference date from the workbook route sheet."""
        if sheet_name not in self.excel_engine.wb.sheetnames:
            return []
        ws = self.excel_engine.wb[sheet_name]
        buses = []
        for r in range(3, ws.max_row + 1):
            op = ws.cell(r, 1).value
            b_time = ws.cell(r, 2).value
            dep_val = ws.cell(r, 16).value
            if not op:
                continue
            # Strict reference date validation: requires verified reference date match; rejects missing or mismatched dates
            if not self._verify_row_reference_date(b_time, dep_val, self.task1_ref_date):
                continue
            buses.append({
                "Operator": str(op).strip(),
                "Booking Time": b_time,
                "Route": str(ws.cell(r, 3).value or "").strip(),
                "Dep Point": str(ws.cell(r, 15).value or "").strip(),
                "Dep Time": dep_val,
                "Arr Point": str(ws.cell(r, 17).value or "").strip(),
                "Arr Time": ws.cell(r, 18).value,
                "Total Seats": ws.cell(r, 8).value,
                "Booked Seats": ws.cell(r, 7).value,
                "Actual Rate": ws.cell(r, 13).value,
                "Bus ID": "",
            })
        return buses

    async def _ensure_task1_reference_data(self, route: Dict[str, Any]) -> List[Dict[str, Any]]:
        """
        Consumes Task 1 reference records strictly through read-only access.
        If reference data is absent from active workbook and Task 1 output workbook:
        Reports missing reference without invoking Task 1 crawler or fabricating data.
        """
        s_name = route["sheet_name"]
        existing = self._get_existing_task1_buses_for_route(s_name)
        if existing:
            return existing

        # Read-only check in external Task 1 final output workbook if distinct
        ref_path = get_final_workbook_path(self.task1_ref_date)
        if os.path.exists(ref_path) and os.path.abspath(ref_path) != os.path.abspath(self.desktop_output):
            try:
                import openpyxl
                ref_wb = openpyxl.load_workbook(str(ref_path), read_only=True, data_only=True)
                if s_name in ref_wb.sheetnames:
                    ref_ws = ref_wb[s_name]
                    for row_vals in ref_ws.iter_rows(min_row=3, values_only=True):
                        if not row_vals or not row_vals[0]:
                            continue
                        op = row_vals[0]
                        b_time = row_vals[1] if len(row_vals) > 1 else None
                        dep_val = row_vals[15] if len(row_vals) > 15 else None
                        if not self._verify_row_reference_date(b_time, dep_val, self.task1_ref_date):
                            continue
                        existing.append({
                            "Operator": str(op).strip(),
                            "Booking Time": b_time,
                            "Route": str(row_vals[2] if len(row_vals) > 2 else "").strip(),
                            "Dep Point": str(row_vals[14] if len(row_vals) > 14 else "").strip(),
                            "Dep Time": dep_val,
                            "Arr Point": str(row_vals[16] if len(row_vals) > 16 else "").strip(),
                            "Arr Time": row_vals[17] if len(row_vals) > 17 else None,
                            "Total Seats": row_vals[7] if len(row_vals) > 7 else None,
                            "Booked Seats": row_vals[6] if len(row_vals) > 6 else None,
                            "Actual Rate": row_vals[12] if len(row_vals) > 12 else None,
                            "Bus ID": "",
                        })
                ref_wb.close()
                if existing:
                    print(f"    [Task 2 Isolation] Loaded {len(existing)} reference buses from read-only Task 1 workbook {ref_path.name}")
                    return existing
            except Exception as e:
                print(f"    [Task 2 Isolation Warning] Could not read reference file {ref_path}: {e}")

        print(f"    [Task 2 Isolation] Reference data unavailable for {route['display_route']} on {self.task1_ref_date}. Task 1 crawler will NOT be automatically invoked.")
        return []

    @staticmethod
    def _print_run_summary_table(summary_rows: List[Dict[str, Any]]):
        """Prints post-run summary table: route, date, buses found, BOOKED filled, RATE filled, blanks remaining, reason per blank."""
        print(f"\n{'='*130}")
        print("  TASK 2 RUN SUMMARY TABLE")
        print(f"{'='*130}")
        header = (
            f"{'Route':<24} | {'Date':<10} | {'Buses Found':>11} | "
            f"{'BOOKED Filled':>13} | {'RATE Filled':>11} | {'Blanks Rem.':>11} | {'Reason per Blank'}"
        )
        print(header)
        print("-" * 130)
        for row in summary_rows:
            reasons = row.get("reasons") or "-"
            print(
                f"{str(row.get('route', ''))[:24]:<24} | "
                f"{str(row.get('date', '')):<10} | "
                f"{int(row.get('buses_found', 0)):>11} | "
                f"{int(row.get('booked_filled', 0)):>13} | "
                f"{int(row.get('rate_filled', 0)):>11} | "
                f"{int(row.get('blanks_remaining', 0)):>11} | "
                f"{reasons}"
            )
        print(f"{'='*130}\n", flush=True)

    async def run(self) -> Dict[str, Any]:
        # Automatic Pre-Run Pricing & Booked-Seats Integrity Gate (Section 14)
        if not getattr(self, "_skip_prerun_gate", False):
            from validation_pipeline import run_prerun_integrity_gate
            gate = run_prerun_integrity_gate(os.path.dirname(os.path.abspath(__file__)), task_type="TASK2")
            if not gate["passed"]:
                print(f"[Task2Runner] BLOCKED by Integrity Gate ({gate['status']}): {gate['failures']}", flush=True)
                return {
                    "success": False,
                    "status": gate["status"],
                    "failures": gate["failures"],
                    "final_workbook": self.desktop_output,
                }

        if self.window_expired:
            print(
                f"[Task2Runner] Task 2 December window expired on {self.collection_date} "
                f"(fixed end date {TASK2_HARD_END_DATE}). Not extending automatically."
            )
            return {
                "success": True,
                "status": "WINDOW_EXPIRED",
                "completed_combos": 0,
                "total_combos": 0,
                "final_workbook": self.desktop_output,
            }

        dates = get_required_dates(self.start_date, self.end_date)
        active_routes = [r for r in ROUTES_40 if self.route_ids is None or r["id"] in self.route_ids]
        n_routes = len(active_routes)
        n_dates = len(dates)
        total_combos = n_routes * n_dates

        print(f"\n{'='*75}")
        print(f"  REDBUS AUTOMATION TASK 2 — BOOKED & RATE ENGINE")
        print(f"  Travel Dates Range : {dates[0]} to {dates[-1]} ({n_dates} dates inclusive)")
        print(f"  Reference Date     : {self.task1_ref_date}")
        print(f"  Target Routes      : {n_routes} routes (Isolated Workers: {self.max_workers})")
        print(f"  Total Combinations : {total_combos}")
        print(f"  Checkpoint DB      : {self.checkpoint_db_path}")
        print(f"  Checkpoint Summary : {self.checkpoint_file}")
        print(f"  Final Output File  : {self.desktop_output}")
        print(f"{'='*75}\n", flush=True)

        # Replay any durably persisted SQLite work items not yet committed to Excel
        pending_excel_commit_keys: List[str] = await self._replay_uncommitted_sqlite_items()

        start_time = time.time()

        completed_set = set(self.checkpoint_data.get("completed_keys", []))
        completed_count = sum(
            1 for r in active_routes for d in dates if not self._should_rerun_combo(r, d, completed_set)
        )

        total_buses_updated = 0
        total_layouts_verified = 0
        run_summary_rows: List[Dict[str, Any]] = []
        pending_saves = 0
        commit_lock = asyncio.Lock()
        source_blocked_event = asyncio.Event()
        consecutive_blocked_count = 0

        # Phase 1: Register reference buses upfront (single-threaded openpyxl setup) & build route job list
        route_jobs: List[Tuple[int, Dict[str, Any], List[date], set, set]] = []
        for r_idx, route in enumerate(active_routes, 1):
            route_name = route["display_route"]
            ref_listings = await self._ensure_task1_reference_data(route)
            reg_count = self.excel_engine.register_reference_buses(route, ref_listings)
            ws_t2 = self.excel_engine.wb["TASK2_BOOKED_RATE"]
            has_ref = any(
                ws_t2.cell(r, 1).value and str(ws_t2.cell(r, 2).value or "").strip().lower() == route_name.strip().lower()
                for r in range(3, ws_t2.max_row + 1)
            )
            if not has_ref:
                print(f"    [Task 2 Warning] Skipping route {route_name}: Missing Task 1 reference data for date {self.task1_ref_date}.", flush=True)
                for d in dates:
                    d_iso = d.strftime("%Y-%m-%d")
                    combo_key = f"{route['id']}_{d_iso}"
                    audit_entry = {
                        "task_name": "Task 2 - Booked/Rate",
                        "route_id": route["id"],
                        "route_name": route_name,
                        "origin": route["from_city"],
                        "destination": route["to_city"],
                        "requested_date": d_iso,
                        "redbus_doj": "",
                        "status": "MISSING_REFERENCE_DATA",
                        "buses_reported": 0,
                        "buses_collected": 0,
                        "buses_written": 0,
                        "new_rows_added": 0,
                        "existing_rows_updated": 0,
                        "verified_seat_layouts": 0,
                        "blank_cells": 0,
                        "error_details": f"Missing Task 1 reference data for route '{route_name}' on reference date {self.task1_ref_date}",
                        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    }
                    self.excel_engine.record_audit_entry(audit_entry)
                    self.route_date_status[combo_key] = "MISSING_REFERENCE_DATA"
                continue

            dates_to_run = [d for d in dates if self._should_rerun_combo(route, d, completed_set)]
            if not dates_to_run:
                print(f"  [{r_idx}/{n_routes}] Route already complete with zero blanks: {route_name}")
                continue
            if reg_count > 0:
                print(f"    [Reference Population] Registered {reg_count} buses in TASK2_BOOKED_RATE for {route_name}")

            target_keys, target_clean_ops = self.excel_engine.get_route_reference_keys(route)
            route_jobs.append((r_idx, route, dates_to_run, target_keys, target_clean_ops))

        async def _process_route_job(
            crawler_inst: Task2RedBusCrawler,
            job: Tuple[int, Dict[str, Any], List[date], set, set],
            worker_id: int = 0,
        ) -> None:
            nonlocal completed_count, total_buses_updated, total_layouts_verified, pending_saves, consecutive_blocked_count
            r_idx, route, dates_to_run, target_keys, target_clean_ops = job
            route_name = route["display_route"]
            s_name = route["sheet_name"]

            if self.stop_event and self.stop_event.is_set():
                return

            print(f"\n>>> [W{worker_id}] [{r_idx}/{n_routes}] Route: {route_name} (Sheet: '{s_name}')", flush=True)

            # Determine first date requiring live browser fetch (skipping same-day Task 1 snapshot date)
            live_dates = [d for d in dates_to_run if d != self.task1_ref_date]
            prep_date = live_dates[0] if live_dates else dates_to_run[0]
            route_prepared = False

            for d in dates_to_run:
                if self.stop_event and self.stop_event.is_set():
                    print(f"\n[Task2Runner] Safe-stop requested. Stopping worker {worker_id} before next date...", flush=True)
                    break

                d_iso = d.strftime("%Y-%m-%d")
                combo_key = f"{route['id']}_{d_iso}"

                async with commit_lock:
                    if not self._should_rerun_combo(route, d, completed_set):
                        continue
                    meta = self.retry_metadata.setdefault(combo_key, {"attempts": 0, "last_attempt": None, "last_status": None})
                    meta["attempts"] = meta.get("attempts", 0) + 1
                    meta["last_attempt"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    attempt_num = meta["attempts"]

                if self.progress_callback:
                    self.progress_callback({
                        "status": "CRAWLING",
                        "route_id": route["id"],
                        "route_name": route_name,
                        "travel_date": d,
                        "completed_count": completed_count,
                        "total_count": total_combos,
                        "message": f"[W{worker_id}] Crawling {route_name} for {d_iso}...",
                    })

                # Single Source of Truth Sync: if travel_date == task1_ref_date and a verified
                # same-day Task 1 snapshot exists in RedBusDataStore, consume it directly
                # (guarantees Task 1 Actual Rate == Task 2 RATE & Booked Seats == BOOKED, zero duplicate fetch).
                fetch_res = None
                if d == self.task1_ref_date:
                    t1_jobs = self.store.get_jobs_for_scope("TASK1", d, d)
                    t1_job = t1_jobs.get((int(route["id"]), d_iso))
                    today_iso = self.collection_date.strftime("%Y-%m-%d")
                    if t1_job and str(t1_job.get("fetched_at") or "")[:10] == today_iso:
                        snap_listings = self.store.get_observations_for_route_date(int(route["id"]), d)
                        if snap_listings or t1_job.get("status") == "NO_LISTINGS":
                            snap_st = str(t1_job.get("status") or "SUCCESS")
                            fetch_res = {
                                "status": "SUCCESS" if snap_st in COMPLETED_STATUSES else (
                                    "PARTIAL_SEAT_LAYOUT_MISSING" if snap_st == "PARTIAL_SEAT_LAYOUT_MISSING" else "SUCCESS"
                                ),
                                "redbus_doj": d_iso,
                                "buses_reported": int(t1_job.get("buses_reported", len(snap_listings))),
                                "buses_collected": len(snap_listings),
                                "verified_seat_layouts": int(t1_job.get("seat_layouts_verified", 0)),
                                "listings": snap_listings,
                                "blank_cells": sum(1 for x in snap_listings if x.get("Booked Seats") is None or x.get("Actual Rate") is None),
                                "error_details": str(t1_job.get("last_error") or ""),
                                "timestamp": str(t1_job.get("fetched_at") or self.snapshot_timestamp),
                                "snapshot_reused": True,
                            }

                if fetch_res is None:
                    if source_blocked_event.is_set():
                        fetch_res = {
                            "status": "SOURCE_ACCESS_BLOCKED",
                            "redbus_doj": "",
                            "buses_reported": 0,
                            "buses_collected": 0,
                            "verified_seat_layouts": 0,
                            "listings": [],
                            "blank_cells": 0,
                            "error_details": "Collection halted by source-access circuit breaker after explicit RedBus Access Denied.",
                            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                        }
                    else:
                        if not route_prepared:
                            await self.coordinator.acquire()
                            try:
                                prep_ok = await crawler_inst.prepare_route(route, prep_date)
                                route_prepared = True
                            finally:
                                self.coordinator.release()
                            if not prep_ok:
                                print(f"    [Warning] Route preparation fallback active for {route_name}", flush=True)

                        if not crawler_inst.is_healthy():
                            print(f"    [Task2Runner Lifecycle] Crawler W{worker_id} unhealthy before {route_name} ({d_iso}). Restoring session...", flush=True)
                            await crawler_inst.ensure_healthy_session(route, d)

                        t0 = time.perf_counter()
                        await self.coordinator.acquire()
                        try:
                            fetch_res = await crawler_inst.fetch_route_date(
                                route, d, target_keys=target_keys, target_operators=target_clean_ops
                            )
                            if "connection closed" in str(fetch_res.get("error_details", "")).lower():
                                print(f"    [Task2Runner Recovery] W{worker_id} {route_name} on {d_iso} driver disconnect. Recycling browser...", flush=True)
                                await crawler_inst.close()
                                await crawler_inst.ensure_healthy_session(route, d)
                                fetch_res = await crawler_inst.fetch_route_date(
                                    route, d, target_keys=target_keys, target_operators=target_clean_ops
                                )
                            r_st = fetch_res.get("status") or "FAILED"
                            if r_st in COMPLETED_STATUSES:
                                self.coordinator.record_success()
                                consecutive_blocked_count = 0
                            elif r_st == "RATE_LIMITED_429":
                                self.coordinator.record_rate_limit(status_code=429)
                            elif r_st in ("BLOCKED_403", "SOURCE_ACCESS_BLOCKED"):
                                self.coordinator.record_rate_limit(status_code=403)
                                consecutive_blocked_count += 1
                                if consecutive_blocked_count >= 3:
                                    source_blocked_event.set()
                                    print("    [Task2 Circuit Breaker] Repeated explicit RedBus 403/Access Denied. Halting further blocked requests and preserving verified data.", flush=True)
                            elif r_st in ("TRANSIENT_UPSTREAM_FAILURE", "FAILED", "RETRYABLE_FAILURE"):
                                self.coordinator.record_rate_limit(status_code=500)
                                if fetch_res.get("buses_collected", 0) == 0:
                                    consecutive_blocked_count += 1
                                    if consecutive_blocked_count >= 5:
                                        source_blocked_event.set()
                                        print("    [Task2 Circuit Breaker] 5 consecutive zero-result upstream failures detected (likely upstream block). Halting further requests and preserving verified data.", flush=True)
                        finally:
                            self.coordinator.release()
                        self.profiler.record_duration("task2_route_date_fetch_sec", time.perf_counter() - t0)

                listings = fetch_res.get("listings", [])

                # Serialize in-memory openpyxl updates + SQLite transactional commit
                async with commit_lock:
                    upd_res = self.excel_engine.update_route_date_data(route, listings, d)
                    buses_written = upd_res.get("buses_written", 0)
                    booked_filled = upd_res.get("booked_filled", 0)
                    rate_filled = upd_res.get("rate_filled", 0)
                    blank_cells = max(upd_res.get("blank_cells", 0), fetch_res.get("blank_cells", 0))
                    blank_reasons = upd_res.get("blank_reasons") or []

                    total_buses_updated += buses_written
                    total_layouts_verified += fetch_res.get("verified_seat_layouts", 0)

                    raw_status = fetch_res.get("status") or "FAILED"
                    err_parts = []
                    if fetch_res.get("error_details"):
                        err_parts.append(str(fetch_res["error_details"]))
                    if blank_reasons:
                        err_parts.append("; ".join(blank_reasons[:10]))
                    combined_error = " | ".join(dict.fromkeys(err_parts))

                    if raw_status in (
                        "INCOMPLETE_PAGINATION",
                        "DATE_NOT_VERIFIED",
                        "FAILED",
                        "BLOCKED_403",
                        "SOURCE_ACCESS_BLOCKED",
                        "RATE_LIMITED_429",
                        "TRANSIENT_UPSTREAM_FAILURE",
                        "RETRYABLE_FAILURE",
                    ):
                        if raw_status in ("TRANSIENT_UPSTREAM_FAILURE", "FAILED") and attempt_num >= 3:
                            effective_status = "PERSISTENT_UPSTREAM_FAILURE"
                        else:
                            effective_status = raw_status
                    elif raw_status in ("SUCCESS_REFERENCE_COMPLETE_WITH_EXTRA_INVENTORY_DISCREPANCY", "SUCCESS_COMPLETE"):
                        effective_status = raw_status
                    elif fetch_res.get("buses_reported", 0) == 0:
                        effective_status = "VERIFIED_NO_SERVICE"
                    elif blank_cells > 0:
                        effective_status = "DATA_MISSING"
                    else:
                        effective_status = "SUCCESS"

                    meta["last_status"] = effective_status
                    self.route_date_status[combo_key] = effective_status

                    audit_entry = {
                        "task_name": "Task 2 - Booked/Rate",
                        "route_id": route["id"],
                        "route_name": route_name,
                        "origin": route["from_city"],
                        "destination": route["to_city"],
                        "requested_date": d_iso,
                        "redbus_doj": fetch_res.get("redbus_doj", ""),
                        "status": effective_status,
                        "buses_reported": fetch_res.get("buses_reported", 0),
                        "buses_collected": fetch_res.get("buses_collected", 0),
                        "buses_written": buses_written,
                        "new_rows_added": upd_res.get("new_rows_added", 0),
                        "existing_rows_updated": upd_res.get("existing_updated", 0),
                        "verified_seat_layouts": fetch_res.get("verified_seat_layouts", 0),
                        "blank_cells": blank_cells,
                        "error_details": combined_error,
                        "timestamp": fetch_res.get("timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
                    }
                    if fetch_res.get("reference_accounting"):
                        audit_entry["reference_accounting"] = fetch_res.get("reference_accounting")
                    self.excel_engine.record_audit_entry(audit_entry)
                    self.checkpoint_data["audit_records"] = list(self.excel_engine.audit_records)

                    is_completed = effective_status in COMPLETED_STATUSES

                    # Durable transactional checkpoint persistence BEFORE marking work item complete
                    with self.profiler.measure("task2_sqlite_commit_sec"):
                        persisted_ok = self.checkpoint_store.persist_work_item(
                            combo_key=combo_key,
                            route_id=route["id"],
                            route_name=route_name,
                            travel_date=d_iso,
                            status=effective_status,
                            listings=listings,
                            audit_entry=audit_entry,
                            attempts=attempt_num,
                            is_completed=is_completed,
                            collection_date=self.collection_date,
                            snapshot_id=self.snapshot_id,
                        )
                        if persisted_ok and is_completed and not fetch_res.get("snapshot_reused"):
                            self.store.upsert_observations_and_job(
                                task_scope="TASK2",
                                route_id=route["id"],
                                travel_date=d,
                                listings=listings,
                                status=effective_status,
                                source_provenance=f"task2_live:{self.snapshot_id}",
                                audit_entry=audit_entry,
                                attempts=attempt_num,
                                buses_reported=fetch_res.get("buses_reported", 0),
                                seat_layouts_verified=fetch_res.get("verified_seat_layouts", 0),
                                pagination_complete=is_completed,
                                last_error=combined_error,
                                fetched_at=self.snapshot_timestamp,
                            )

                    if persisted_ok:
                        if combo_key not in pending_excel_commit_keys:
                            pending_excel_commit_keys.append(combo_key)
                        if is_completed:
                            if combo_key not in completed_set:
                                self.checkpoint_data.setdefault("completed_keys", []).append(combo_key)
                                completed_set.add(combo_key)
                                completed_count += 1
                        else:
                            if combo_key in completed_set:
                                completed_set.discard(combo_key)
                                self.checkpoint_data["completed_keys"] = [
                                    k for k in self.checkpoint_data.get("completed_keys", []) if k != combo_key
                                ]
                            print(f"    [Retryable] Status {effective_status} (blanks={blank_cells}, attempt={attempt_num}/3) will retry on next run.")

                        pending_saves += 1
                        if self.batch_save_interval > 0 and pending_saves >= self.batch_save_interval:
                            save_ok = await self._commit_excel_and_sync_checkpoint(pending_excel_commit_keys)
                            if save_ok:
                                pending_saves = 0
                    else:
                        print(f"    [Warning] Failed to durably persist {combo_key}; work item will NOT be marked complete.")

                    run_summary_rows.append({
                        "route": route_name,
                        "date": d_iso,
                        "buses_found": fetch_res.get("buses_collected", 0),
                        "booked_filled": booked_filled,
                        "rate_filled": rate_filled,
                        "blanks_remaining": blank_cells,
                        "reasons": combined_error or "-",
                    })

                    if self.progress_callback:
                        self.progress_callback({
                            "status": effective_status,
                            "route_id": route["id"],
                            "route_name": route_name,
                            "travel_date": d,
                            "completed_count": completed_count,
                            "total_count": total_combos,
                            "buses_collected": fetch_res.get("buses_collected", 0),
                            "buses_written": buses_written,
                            "verified_seat_layouts": fetch_res.get("verified_seat_layouts", 0),
                            "message": f"[W{worker_id}] Completed {route_name} for {d_iso}: {effective_status}",
                        })

                    print(
                        f"    [W{worker_id}] Date {d_iso}: {effective_status} | "
                        f"Found: {fetch_res['buses_collected']} | "
                        f"BOOKED: {booked_filled} | RATE: {rate_filled} | "
                        f"Blanks: {blank_cells}",
                        flush=True,
                    )
                # Avoid unconditional 30-second wait after every route/date.
                # Keep optional provider-compliant cooldown configurable.
                # Existing coordinator and crawler retry/backoff remain active.
                cooldown = max(0.0, float(os.getenv("TASK2_INTER_JOB_COOLDOWN_SEC", "0")))
                if cooldown:
                    await _sleep(cooldown)

        try:
            if not route_jobs:
                print("  No pending Task 2 route-date jobs to crawl.")
            elif self.max_workers <= 1 or len(route_jobs) == 1:
                await self.crawler.start()
                try:
                    for job in route_jobs:
                        if self.stop_event and self.stop_event.is_set():
                            break
                        await _process_route_job(self.crawler, job, 0)
                finally:
                    await self.crawler.close()
            else:
                pool = IsolatedWorkerPool(
                    worker_factory=lambda wid: Task2RedBusCrawler(headless=self.headless),
                    worker_start=lambda c: c.start(),
                    worker_close=lambda c: c.close(),
                    max_workers=self.max_workers,
                    stop_event=self.stop_event,
                )
                await pool.run(route_jobs, _process_route_job)

        finally:
            # One coordinated writer for the final atomic Excel output
            with self.profiler.measure("task2_excel_save_atomic_sec"):
                await self._commit_excel_and_sync_checkpoint(pending_excel_commit_keys)

        self._print_run_summary_table(run_summary_rows)

        elapsed_min = (time.time() - start_time) / 60.0
        print(f"\n{'='*75}")
        print("  TASK 2 EXECUTION COMPLETE")
        print(f"  Total Combinations Completed : {completed_count}/{total_combos}")
        print(f"  Total Buses Updated          : {total_buses_updated}")
        print(f"  Verified Seat Layouts        : {total_layouts_verified}")
        print(f"  Elapsed Time                 : {elapsed_min:.1f} minutes")
        print(f"  Designated Final Workbook    : {self.desktop_output}")
        print(f"{'='*75}\n", flush=True)

        # Automatic Post-Run Saved Workbook Validation Gate (Section 20 — confirms Task 2 preserved all Task 1 formulas)
        from validation_pipeline import audit_saved_workbook_formulas_and_integrity
        post_audit = audit_saved_workbook_formulas_and_integrity(self.desktop_output)
        print(
            f"  [Post-Run Workbook Audit] status={post_audit['status']} | "
            f"sheets={post_audit['total_route_sheets']}/40 | rows={post_audit['total_bus_rows']} | "
            f"formula_mm={post_audit['formula_mismatches']} | fmt_mm={post_audit['format_mismatches']} | "
            f"row_ref_err={post_audit['row_ref_errors']}",
            flush=True,
        )

        all_success = (
            completed_count == total_combos
            and total_combos > 0
            and bool(post_audit.get("passed"))
            and all(
                r.get("status") in ("SUCCESS", "NO_LISTINGS") and r.get("blank_cells", 0) == 0
                for r in self.checkpoint_data.get("audit_records", [])
            )
        )
        return {
            "success": all_success,
            "completed_combos": completed_count,
            "total_combos": total_combos,
            "total_buses_updated": total_buses_updated,
            "final_workbook": self.desktop_output,
            "summary_rows": run_summary_rows,
            "post_run_audit": {k: v for k, v in post_audit.items() if k != "per_route_summary"},
        }


if __name__ == "__main__":
    runner = Task2Runner(headless=True)
    asyncio.run(runner.run())
