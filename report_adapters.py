"""
Independent Report Adapters for Task 1, Task 2, and Task 3.

Separates network collection from Excel rendering:
Each adapter reads ONLY validated observations from RedBusDataStore (ZERO network
requests), preserves existing approved Excel layouts/formatting/formulas/colours,
and publishes workbooks atomically. Never fabricates data for missing records.
"""

import os
import time
from datetime import date, datetime
from typing import Any, Dict, List, Optional

from config import ROUTES_40
from excel_engine_task1 import Task1ExcelEngine
from excel_engine_task2 import Task2ExcelEngine
from excel_engine_task3 import Task3ExcelEngine
from incremental_sync import IncrementalSyncPlanner
from paths import MASTER_WORKBOOK
from redbus_store import RedBusDataStore
from runner_task3 import Task3Runner


class Task1ReportAdapter:
    """Generates Task 1 Excel workbook strictly from stored validated observations."""

    def __init__(self, store: RedBusDataStore):
        self.store = store

    def generate(
        self,
        target_date: date,
        output_path: str,
        routes: Optional[List[Dict[str, Any]]] = None,
        max_age_minutes: float = 1440.0,
    ) -> Dict[str, Any]:
        t0 = time.perf_counter()
        active_routes = routes or ROUTES_40
        planner = IncrementalSyncPlanner(self.store)
        plan = planner.plan_sync("TASK1", active_routes, [target_date], max_age_minutes=max_age_minutes)

        engine = Task1ExcelEngine(
            master_path=str(MASTER_WORKBOOK),
            output_path=output_path,
            project_master_path=None,
        )
        jobs = self.store.get_jobs_for_scope("TASK1", target_date, target_date)
        audit_records: List[Dict[str, Any]] = []
        total_buses = 0
        routes_populated = 0

        for route in active_routes:
            rid = int(route["id"])
            d_iso = target_date.strftime("%Y-%m-%d")
            listings = self.store.get_observations_for_route_date(rid, target_date)
            if listings:
                engine.update_route_listings(route["sheet_name"], listings, target_date)
                total_buses += len(listings)
                routes_populated += 1
            job = jobs.get((rid, d_iso))
            if job and job.get("audit_entry"):
                audit_records.append(job["audit_entry"])

        engine.finalize(audit_records, target_date=target_date)
        elapsed = time.perf_counter() - t0
        return {
            "output_path": output_path,
            "routes_expected": len(active_routes),
            "routes_populated": routes_populated,
            "total_buses": total_buses,
            "freshness_counts": plan["counts"],
            "complete": len(plan["needs_fetch"]) == 0,
            "elapsed_sec": round(elapsed, 4),
        }


class Task2ReportAdapter:
    """Generates Task 2 Excel sheets strictly from stored validated observations."""

    def __init__(self, store: RedBusDataStore):
        self.store = store

    def generate(
        self,
        start_date: date,
        end_date: date,
        dates: List[date],
        output_path: str,
        routes: Optional[List[Dict[str, Any]]] = None,
        ref_date: Optional[date] = None,
        max_age_minutes: float = 1440.0,
    ) -> Dict[str, Any]:
        t0 = time.perf_counter()
        active_routes = routes or ROUTES_40
        planner = IncrementalSyncPlanner(self.store)
        plan = planner.plan_sync("TASK2", active_routes, dates, max_age_minutes=max_age_minutes)

        engine = Task2ExcelEngine(
            output_path=output_path,
            start_date=start_date,
            end_date=end_date,
        )
        jobs = self.store.get_jobs_for_scope("TASK2", start_date, end_date)
        ref_d = ref_date or start_date
        combos_written = 0
        buses_written_total = 0
        source_map = {}
        t1_ref_map = {}

        for route in active_routes:
            rid = int(route["id"])
            ref_listings = self.store.get_observations_for_route_date(rid, ref_d)
            if ref_listings:
                t1_ref_map[rid] = list(ref_listings)
                engine.register_reference_buses(route, ref_listings)

            for d in dates:
                d_iso = d.strftime("%Y-%m-%d")
                listings = self.store.get_observations_for_route_date(rid, d)
                source_map[(rid, d_iso)] = list(listings)
                if listings:
                    upd = engine.update_route_date_data(route, listings, d)
                    buses_written_total += upd.get("buses_written", 0)
                    combos_written += 1
                job = jobs.get((rid, d_iso))
                if job and job.get("audit_entry"):
                    ae = dict(job["audit_entry"])
                    if listings:
                        rs_w = upd.get("route_sheet_matched", upd.get("buses_written", 0))
                        rs_n = upd.get("route_sheet_new_rows_added", upd.get("new_rows_added", 0))
                        ae["buses_written"] = min(upd.get("buses_written", 0), rs_w)
                        ae["new_rows_added"] = rs_n
                        ae["existing_rows_updated"] = max(0, ae["buses_written"] - rs_n)
                    engine.record_audit_entry(ae)

        from publication_gate import stage_and_publish_workbook
        from validation_pipeline import reconcile_task2_source_to_workbook_cells

        def _adapter_validator(cand_path: str) -> Dict[str, Any]:
            return reconcile_task2_source_to_workbook_cells(
                wb_path=cand_path,
                source_observations_by_route_date=source_map,
                active_dates=dates,
                task1_reference_by_route=t1_ref_map,
                run_date=start_date,
                routes=active_routes,
                require_processing_status_parity=False,
            )

        pub = stage_and_publish_workbook(
            save_candidate_fn=lambda p: engine.wb.save(p),
            final_path=output_path,
            run_date=start_date,
            extra_validator=_adapter_validator,
            store=self.store,
        )
        save_ok = bool(pub.get("published"))
        elapsed = time.perf_counter() - t0
        return {
            "output_path": output_path,
            "save_ok": save_ok,
            "publication_status": pub.get("status"),
            "combos_expected": len(active_routes) * len(dates),
            "combos_written": combos_written,
            "buses_written": buses_written_total,
            "freshness_counts": plan["counts"],
            "complete": save_ok and len(plan["needs_fetch"]) == 0,
            "elapsed_sec": round(elapsed, 4),
        }


class Task3ReportAdapter:
    """Generates approved Task 3 comparison workbook read-only from committed Task 1/2 output."""

    def generate(
        self,
        start_date: date,
        end_date: date,
        source_workbook: str,
        output_path: str,
    ) -> Dict[str, Any]:
        t0 = time.perf_counter()
        runner = Task3Runner(
            start_date=start_date,
            end_date=end_date,
            task1_source_path=source_workbook,
            task2_source_paths=[source_workbook],
            output_path=output_path,
        )
        res = runner.run()
        elapsed = time.perf_counter() - t0
        return {
            "output_path": output_path,
            "success": bool(res.get("success")),
            "elapsed_sec": round(elapsed, 4),
            "details": res,
        }
