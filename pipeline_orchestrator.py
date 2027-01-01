"""
Unified End-to-End Pipeline Orchestrator: Task 1 -> Task 2 -> Task 3.

Coordinates a single launch across all three tasks with:
- Pre-flight rate-freeze SHA-256 verification
- Shared global provider-aware RequestCoordinator and PerformanceProfiler
- Isolated concurrent browser workers for Task 1 and Task 2 (zero shared page state)
- Durable SQLite WAL checkpoints and single coordinated atomic Excel writes per workbook
- Consistent read-only snapshot handoff into Task 3
- Structured JSON benchmark report with p50/p95/p99 and wall-clock elapsed time
"""

import asyncio
import os
import sys
import time
from datetime import date
from typing import Any, Callable, Dict, List, Optional

from config import ROUTES_40, TASK1_DEFAULT_DATE, DateResolution, resolve_date_config, resolve_reporting_period
from config_task2 import TASK2_DEFAULT_START, TASK2_HARD_END_DATE, get_required_dates
from config_task3 import (
    DEFAULT_START_DATE as TASK3_DEFAULT_START,
    TASK3_HARD_END_DATE,
    get_task3_output_filename,
)
from execution_modes import EXEC_MODE_COORDINATED
from instance_lock import InstanceLock
from paths import PROJECT_DIR, DESKTOP_DIR, get_final_workbook_path
from performance_profiler import PerformanceProfiler
from redbus_store import RedBusDataStore
from report_adapters import Task1ReportAdapter, Task2ReportAdapter, Task3ReportAdapter
from request_coordinator import RequestCoordinator
from run_manifest import RunManifest
from runner_task1 import Task1Runner
from runner_task2 import Task2Runner
from runner_task3 import Task3Runner
from validation_pipeline import verify_rate_freeze_manifest

DEFAULT_PERFORMANCE_TARGET_SEC = 900.0  # 15-minute non-blocking performance objective


def evaluate_acceptance_gate(
    rate_freeze_ok: bool,
    data_complete: bool,
    total_elapsed_sec: float,
    mode: str,
    target_sec: float = DEFAULT_PERFORMANCE_TARGET_SEC,
) -> str:
    """
    Data-Accuracy-First Acceptance Gate (15-minute non-blocking performance policy):
      - RATE_REGRESSION                   if rate-freeze verification fails (HARD BLOCK)
      - DATA_INCOMPLETE                   if required routes/dates/observations fail (HARD BLOCK)
      - FULL_SUCCESS_PERFORMANCE_WARNING  if all quality/completeness gates pass, elapsed > target_sec
                                          (NON-BLOCKING: preserves results, checkpoints & logs warning)
      - FULL_SUCCESS                      when all quality/completeness gates pass within <= target_sec
    """
    if not rate_freeze_ok:
        return "RATE_REGRESSION"
    if not data_complete:
        return "DATA_INCOMPLETE"
    if total_elapsed_sec > target_sec:
        return "FULL_SUCCESS_PERFORMANCE_WARNING"
    return "FULL_SUCCESS"


class PipelineOrchestrator:
    """Orchestrates Task 1 -> Task 2 -> Task 3 from a single launch without workbook races."""

    def __init__(
        self,
        task1_date: Optional[date] = None,
        task2_start_date: Optional[date] = None,
        task2_end_date: Optional[date] = None,
        task3_start_date: Optional[date] = None,
        task3_end_date: Optional[date] = None,
        route_ids: Optional[List[int]] = None,
        headless: bool = True,
        max_workers: int = 3,
        output_workbook: Optional[str] = None,
        task3_output_workbook: Optional[str] = None,
        progress_callback: Optional[Callable[[Dict[str, Any]], None]] = None,
        stop_event: Optional[Any] = None,
        report_path: Optional[str] = None,
        execution_mode: str = "full_fresh",  # "fast_report" (Mode A) or "full_fresh" (Mode B)
        max_age_minutes: float = 60.0,
        store_db_path: Optional[str] = None,
    ):
        self.date_config: DateResolution = resolve_date_config()
        self.task1_date = task1_date or self.date_config.task1_default_date
        self.task2_start_date = task2_start_date or self.date_config.task2_effective_start_date or self.date_config.reporting_period_start
        if task2_end_date is not None:
            self.task2_end_date = task2_end_date
        elif task2_start_date is not None:
            _, p_end = resolve_reporting_period(self.task2_start_date)
            self.task2_end_date = p_end
        else:
            self.task2_end_date = self.date_config.task2_end_date
        self.task3_start_date = task3_start_date or self.date_config.reporting_period_start
        if task3_end_date is not None:
            self.task3_end_date = task3_end_date
        elif task3_start_date is not None:
            _, p3_end = resolve_reporting_period(self.task3_start_date)
            self.task3_end_date = p3_end
        else:
            self.task3_end_date = self.date_config.reporting_period_end
        self.route_ids = route_ids
        self.headless = headless
        self.max_workers = max(1, int(max_workers))
        self.progress_callback = progress_callback
        self.stop_event = stop_event
        self.execution_mode = execution_mode
        self.max_age_minutes = float(max_age_minutes)

        self.master_output = output_workbook or str(get_final_workbook_path(self.task1_date))
        self.task3_output = task3_output_workbook or str(
            DESKTOP_DIR / get_task3_output_filename(self.task3_start_date, self.task3_end_date)
        )
        self.report_path = report_path or os.path.join(str(PROJECT_DIR), "pipeline_benchmark_report.json")
        self.manifest_path = os.path.join(str(PROJECT_DIR), "run_manifest.json")
        self.store_db_path = store_db_path or os.path.join(str(PROJECT_DIR), "redbus_master_store.db")
        self.lock_path = os.path.join(str(PROJECT_DIR), "redbus_automation.lock")
        self.store = RedBusDataStore(self.store_db_path)

        prof_mode = "fast_verified_report" if execution_mode == "fast_report" else "cold_live"
        self.manifest = RunManifest(self.manifest_path, mode=prof_mode)
        self.manifest.set_resolved_dates({
            **self.date_config.to_metadata_dict(),
            "task1_date": self.task1_date.isoformat(),
            "task2_start_date": self.task2_start_date.isoformat(),
            "task2_end_date": self.task2_end_date.isoformat(),
            "task3_start_date": self.task3_start_date.isoformat(),
            "task3_end_date": self.task3_end_date.isoformat(),
        })
        self.profiler = PerformanceProfiler(run_label="run_all_3_tasks", mode=prof_mode)
        self.coordinator = RequestCoordinator(
            max_concurrent_requests=max(2, self.max_workers),
            max_requests_per_sec=6.0,
            profiler=self.profiler,
        )

    async def run(self) -> Dict[str, Any]:
        with InstanceLock(self.lock_path, owner_label=f"pipeline:{self.execution_mode}"):
            if self.execution_mode == "fast_report":
                return await self._run_mode_a_fast_report()
            return await self._run_mode_b_full_fresh()

    async def _run_mode_a_fast_report(self) -> Dict[str, Any]:
        """MODE A — FAST VERIFIED REPORT: Regenerates Task 1, 2, 3 strictly from RedBusDataStore (0 network calls)."""
        wall_start = time.perf_counter()
        started_wall = self.profiler.started_wall
        freeze_ok, freeze_errs = verify_rate_freeze_manifest(str(PROJECT_DIR))
        if not freeze_ok:
            return self._finalize_result(wall_start, None, None, None, stopped=False, rate_freeze_ok=False)

        active_routes = [r for r in ROUTES_40 if not self.route_ids or r["id"] in self.route_ids]
        t2_dates = get_required_dates(self.task2_start_date, self.task2_end_date)

        t1_adapter = Task1ReportAdapter(self.store)
        t2_adapter = Task2ReportAdapter(self.store)
        t3_adapter = Task3ReportAdapter()

        with self.profiler.measure("stage_task1_total_sec"):
            t1_res = await asyncio.to_thread(
                t1_adapter.generate, self.task1_date, self.master_output, active_routes, self.max_age_minutes
            )
        self.manifest.record_stage(
            stage="task1",
            output_path=self.master_output,
            date_range=str(self.task1_date),
            commit_status="COMMITTED" if os.path.isfile(self.master_output) else "FAILED",
            extra=t1_res,
        )

        with self.profiler.measure("stage_task2_total_sec"):
            t2_res = await asyncio.to_thread(
                t2_adapter.generate,
                self.task2_start_date,
                self.task2_end_date,
                t2_dates,
                self.master_output,
                active_routes,
                self.task1_date,
                self.max_age_minutes,
            )
        self.manifest.record_stage(
            stage="task2",
            output_path=self.master_output,
            date_range=f"{self.task2_start_date}..{self.task2_end_date}",
            commit_status="COMMITTED" if t2_res.get("save_ok") else "FAILED",
            source_inputs=[self.master_output],
            extra=t2_res,
        )

        with self.profiler.measure("stage_task3_total_sec"):
            t3_res = await asyncio.to_thread(
                t3_adapter.generate,
                self.task3_start_date,
                self.task3_end_date,
                self.master_output,
                self.task3_output,
            )
        self.manifest.record_stage(
            stage="task3",
            output_path=self.task3_output,
            date_range=f"{self.task3_start_date}..{self.task3_end_date}",
            commit_status="COMMITTED" if (t3_res.get("success") and os.path.isfile(self.task3_output)) else "FAILED",
            source_inputs=[self.master_output],
            extra={"success": t3_res.get("success")},
        )

        t1_res["success"] = bool(t1_res.get("complete"))
        t2_res["success"] = bool(t2_res.get("complete"))
        res = self._finalize_result(wall_start, t1_res, t2_res, t3_res, stopped=False, rate_freeze_ok=True)
        self.store.record_report_run(
            run_id=self.manifest.run_id,
            mode="MODE_A_FAST_VERIFIED_REPORT",
            gate_status=res["gate_status"],
            started_at=started_wall,
            finished_at=self.profiler.summary()["finished_wall"],
            elapsed_sec=res["total_elapsed_sec"],
            manifest=self.manifest.data,
        )
        return res

    async def _run_mode_b_full_fresh(self) -> Dict[str, Any]:
        wall_start = time.perf_counter()
        self.profiler.set_meta("task1_date", str(self.task1_date))
        self.profiler.set_meta("task2_range", f"{self.task2_start_date}..{self.task2_end_date}")
        self.profiler.set_meta("task3_range", f"{self.task3_start_date}..{self.task3_end_date}")
        self.profiler.set_meta("max_workers", self.max_workers)
        self.profiler.set_meta("route_count", len(self.route_ids) if self.route_ids else 40)

        # 0. Pre-flight rate-freeze integrity check
        freeze_ok, freeze_errs = verify_rate_freeze_manifest(str(PROJECT_DIR))
        if not freeze_ok:
            raise RuntimeError(f"Rate-freeze integrity check failed: {freeze_errs}")

        print("\n" + "=" * 78)
        print("  REDBUS AUTOMATION — UNIFIED END-TO-END PIPELINE (TASK 1 -> TASK 2 -> TASK 3)")
        print("=" * 78)
        print(f"  Task 1 Date        : {self.task1_date}")
        print(f"  Task 2 Date Range  : {self.task2_start_date} to {self.task2_end_date}")
        print(f"  Task 3 Date Range  : {self.task3_start_date} to {self.task3_end_date}")
        print(f"  Isolated Workers   : {self.max_workers}")
        print(f"  Master Output      : {self.master_output}")
        print(f"  Task 3 Output      : {self.task3_output}")
        print("=" * 78 + "\n", flush=True)

        # Stage 1: Task 1 (Bus Listings & Verified Reference Population)
        t1_t0 = time.perf_counter()
        t1_runner = Task1Runner(
            target_date=self.task1_date,
            route_ids=self.route_ids,
            headless=self.headless,
            output_desktop_file=self.master_output,
            progress_callback=self.progress_callback,
            stop_event=self.stop_event,
            max_workers=self.max_workers,
            profiler=self.profiler,
            coordinator=self.coordinator,
            date_config=self.date_config,
        )
        t1_res = await t1_runner.run()
        t1_elapsed = time.perf_counter() - t1_t0
        self.profiler.record_duration("stage_task1_total_sec", t1_elapsed)
        t1_prior = len(t1_runner.checkpoint_store.load_routes_for_date(self.task1_date, collection_date=self.date_config.collection_date))
        t1_committed = bool(t1_res.get("published") or t1_res.get("success")) and os.path.isfile(self.master_output)
        self.manifest.record_stage(
            stage="task1",
            output_path=self.master_output,
            date_range=str(self.task1_date),
            commit_status="COMMITTED" if t1_committed else "FAILED",
            extra={
                "success": bool(t1_res.get("success")),
                "published": bool(t1_res.get("published")),
                "routes": t1_res.get("completed_routes", 0),
                "run_id": self.manifest.run_id,
            },
        )

        if self.stop_event and self.stop_event.is_set():
            return self._finalize_result(wall_start, t1_res, None, None, stopped=True)

        # Stage 2: Route-Level Validated Task 2 Execution
        # Proceeds for all routes with verified Task 1 reference buses (never blocked globally by 1 partial route).
        verified_t1_wb = RunManifest.resolve_verified_workbook(self.manifest_path, "task1") or self.master_output
        t2_t0 = time.perf_counter()
        t2_runner = Task2Runner(
            start_date=self.task2_start_date,
            end_date=self.task2_end_date,
            task1_ref_date=self.task1_date,
            headless=self.headless,
            output_desktop_file=verified_t1_wb,
            batch_save_interval=0,
            progress_callback=self.progress_callback,
            stop_event=self.stop_event,
            max_workers=self.max_workers,
            route_ids=self.route_ids,
            profiler=self.profiler,
            coordinator=self.coordinator,
            date_config=self.date_config,
            execution_mode=EXEC_MODE_COORDINATED,
            coordinated_snapshot_id=t1_runner.snapshot_id,
        )
        # Forward live DOM evidence captured by Task 1 for the exact same travel date (0 extra requests)
        t1_iso = self.task1_date.strftime("%Y-%m-%d")
        for ev_k, ev_val in getattr(t1_runner, "_dom_evidence_map", {}).items():
            if isinstance(ev_k, tuple) and len(ev_k) >= 3:
                t2_runner._dom_evidence_map[(ev_k[0], t1_iso, *ev_k[1:])] = dict(ev_val)
        resumed_t2_items = len(t2_runner.checkpoint_data.get("completed_keys", []))
        if resumed_t2_items > 0:
            self.profiler.mode = "warm_resume"
            self.manifest.set_mode("warm_resume")
            self.profiler.set_meta("resumed_task2_combos", resumed_t2_items)

        t2_res = await t2_runner.run()
        t2_elapsed = time.perf_counter() - t2_t0
        self.profiler.record_duration("stage_task2_total_sec", t2_elapsed)
        t2_committed = bool(t2_res.get("published")) and os.path.isfile(verified_t1_wb)
        self.manifest.record_stage(
            stage="task2",
            output_path=verified_t1_wb,
            date_range=f"{self.task2_start_date}..{self.task2_end_date}",
            commit_status="COMMITTED" if t2_committed else "FAILED",
            source_inputs=[verified_t1_wb],
            extra={
                "success": bool(t2_res.get("success")),
                "published": bool(t2_res.get("published")),
                "completed_combos": t2_res.get("completed_combos", 0),
                "run_id": self.manifest.run_id,
            },
        )

        if self.stop_event and self.stop_event.is_set():
            return self._finalize_result(wall_start, t1_res, t2_res, None, stopped=True)

        # Stage 3: Task 3 (Read-only analytical integration strictly from verified current-run manifest workbook)
        verified_t2_wb = RunManifest.resolve_verified_workbook(self.manifest_path, "task2") or verified_t1_wb
        t3_t0 = time.perf_counter()
        t3_runner = Task3Runner(
            start_date=self.task3_start_date,
            end_date=self.task3_end_date,
            task1_source_path=verified_t2_wb,
            task2_source_paths=[verified_t2_wb],
            output_path=self.task3_output,
            progress_callback=self.progress_callback,
            stop_event=self.stop_event,
        )
        t3_res = await asyncio.to_thread(t3_runner.run)
        t3_elapsed = time.perf_counter() - t3_t0
        self.profiler.record_duration("stage_task3_total_sec", t3_elapsed)
        self.manifest.record_stage(
            stage="task3",
            output_path=self.task3_output,
            date_range=f"{self.task3_start_date}..{self.task3_end_date}",
            commit_status="COMMITTED" if os.path.isfile(self.task3_output) else "FAILED",
            source_inputs=[verified_t2_wb],
            extra={"success": bool(t3_res.get("success"))},
        )

        return self._finalize_result(wall_start, t1_res, t2_res, t3_res, stopped=False)

    def _finalize_result(
        self,
        wall_start: float,
        t1_res: Optional[Dict[str, Any]],
        t2_res: Optional[Dict[str, Any]],
        t3_res: Optional[Dict[str, Any]],
        stopped: bool = False,
        rate_freeze_ok: bool = True,
    ) -> Dict[str, Any]:
        total_elapsed = time.perf_counter() - wall_start
        self.profiler.finish()
        data_complete = (
            not stopped
            and bool(t1_res and t1_res.get("success"))
            and bool(t2_res and t2_res.get("success"))
            and bool(t3_res and t3_res.get("success"))
        )
        gate_status = evaluate_acceptance_gate(
            rate_freeze_ok=rate_freeze_ok,
            data_complete=data_complete,
            total_elapsed_sec=total_elapsed,
            mode=self.execution_mode,
            target_sec=DEFAULT_PERFORMANCE_TARGET_SEC,
        )
        perf_warning = gate_status == "FULL_SUCCESS_PERFORMANCE_WARNING"
        overall_success = gate_status in ("FULL_SUCCESS", "FULL_SUCCESS_PERFORMANCE_WARNING")
        self.profiler.set_meta("performance_target_sec", DEFAULT_PERFORMANCE_TARGET_SEC)
        self.profiler.set_meta("within_900s_target", total_elapsed <= DEFAULT_PERFORMANCE_TARGET_SEC)
        self.profiler.set_meta("within_600s_target", total_elapsed <= 600.0)
        self.profiler.set_meta("performance_warning", perf_warning)
        self.profiler.set_meta("stopped_early", stopped)
        self.profiler.set_meta("gate_status", gate_status)
        report_file = self.profiler.save_report(self.report_path)

        print("\n" + "=" * 78)
        print("  UNIFIED 3-TASK PIPELINE SUMMARY")
        print("=" * 78)
        print(f"  Execution Mode           : {self.execution_mode} ({self.profiler.mode})")
        print(f"  Combined Wall-Clock Time : {total_elapsed:.2f}s ({total_elapsed / 60.0:.2f} min)")
        print(f"  15-Min Objective (900s)  : {'MET' if total_elapsed <= DEFAULT_PERFORMANCE_TARGET_SEC else 'EXCEEDED (NON-BLOCKING WARNING — DATA PRESERVED)'}")
        print(f"  Data Quality Gate        : {gate_status}")
        print(f"  Benchmark Report         : {report_file}")
        print("=" * 78 + "\n", flush=True)

        return {
            "success": overall_success,
            "gate_status": gate_status,
            "performance_warning": perf_warning,
            "performance_target_sec": DEFAULT_PERFORMANCE_TARGET_SEC,
            "stopped": stopped,
            "total_elapsed_sec": round(total_elapsed, 3),
            "within_900s_target": total_elapsed <= DEFAULT_PERFORMANCE_TARGET_SEC,
            "within_600s_target": total_elapsed <= 600.0,
            "task1": t1_res,
            "task2": t2_res,
            "task3": t3_res,
            "final_workbook": self.master_output,
            "task3_workbook": self.task3_output,
            "benchmark_report": report_file,
            "manifest_path": self.manifest_path,
        }


if __name__ == "__main__":
    if sys.platform == "win32":
        asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())
    orch = PipelineOrchestrator(headless=True)
    asyncio.run(orch.run())
