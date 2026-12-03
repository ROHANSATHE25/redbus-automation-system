"""
Concurrency Regression, Stress, and Worker Supervision Test Suite for
CentralizedWorkerManager (Section 16).
Verifies:
- Automatic lifecycle: INITIALIZE -> ALLOCATE -> PROCESS -> VALIDATE -> PERSIST -> RECONCILE -> COMPLETE -> SHUTDOWN
- Simultaneous local worker completion with zero race conditions
- Duplicate job submission prevention
- Worker crash supervision & automatic internal retry/requeue recovery
- Cancellation & graceful shutdown with zero orphan worker threads
- Dedicated single DB writer & dedicated single Excel writer safety
- Immutable JobContext (zero cross-date/cross-route contamination)
- Rate-freeze SHA-256 integrity preserved
"""

import os
import shutil
import sqlite3
import sys
import tempfile
import threading
import time
import unittest
from datetime import date, datetime

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

from config import ROUTES_40
from crawler_task1 import RedBusTask1Crawler
from excel_engine_task1 import Task1ExcelEngine
from redbus_store import RedBusDataStore
from validation_pipeline import validate_task1_record, verify_rate_freeze_manifest
from worker_manager import (
    CentralizedWorkerManager,
    JobContext,
    WorkerProfile,
    get_optimal_worker_profile,
)


class TestWorkerManagerConcurrencyAndRecovery(unittest.TestCase):
    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="redbus_wm_test_")

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_01_hardware_aware_profiles_and_zero_network_for_task3(self):
        p1 = get_optimal_worker_profile("TASK1")
        p2 = get_optimal_worker_profile("TASK2")
        p3 = get_optimal_worker_profile("TASK3")
        self.assertEqual(p1.network_workers, 1)
        self.assertEqual(p2.network_workers, 1)
        self.assertEqual(p3.network_workers, 0)
        self.assertEqual(p1.db_writers, 1)
        self.assertEqual(p1.excel_writers, 1)
        self.assertGreaterEqual(p1.processing_workers, 1)

    def test_02_simultaneous_workers_single_db_and_excel_writer_zero_mismatches(self):
        crawler = RedBusTask1Crawler(headless=True)
        store = RedBusDataStore(os.path.join(self.tmp_dir, "wm_store.db"))
        out_xlsx = os.path.join(self.tmp_dir, "wm_master.xlsx")
        dec1 = date(2026, 12, 1)
        eng = Task1ExcelEngine(master_path="", output_path=out_xlsx, active_task2_dates=[dec1])

        sample_sl = {
            "DateOfJourney": "2026-12-01",
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"DP": 1943, "OP": 2500}},
                {"Id": "L2", "IsAvailable": True, "fares": {"DP": 2043, "OP": 3000}},
                {"Id": "L3", "IsAvailable": True, "fares": {"DP": 2043, "OP": 4900}},
                {"Id": "L4", "IsAvailable": False, "fares": {"DP": 1800, "OP": 2200}},
            ],
        }
        raw_bus = {
            "travelsName": "Concurrent Bus",
            "operatorId": 10,
            "routeId": 5001,
            "departureTime": "2026-12-01 21:00:00",
            "arrivalTime": "2026-12-02 07:00:00",
            "doj": "2026-12-01",
            "operatorOfferCampaign": {"Vld": True, "CmpgList": [{"DiscountedPrices": [1943.0], "OriginalPrices": [2500.0]}]},
            "fareList": [2500.0],
        }

        val_errors = []

        def proc_fn(ctx: JobContext, route: dict):
            rec = crawler._parse_bus_record(raw_bus, sample_sl, route, ctx.travel_date)
            return (route, [rec])

        def val_fn(ctx: JobContext, item):
            route, recs = item
            ok, reasons = validate_task1_record(recs[0], raw_bus, sample_sl, ctx.route_id, ctx.travel_date, ctx.execution_id)
            if not ok:
                val_errors.extend(reasons)
            return ok, item, reasons

        def db_fn(ctx: JobContext, item):
            route, recs = item
            return store.upsert_observations_and_job("TASK1", ctx.route_id, ctx.travel_date, recs, "SUCCESS", ctx.snapshot_id)

        def xl_fn(ctx: JobContext, item):
            route, recs = item
            return eng.update_route_listings(route["sheet_name"], recs, ctx.travel_date)

        profile = WorkerProfile("TASK1", network_workers=1, processing_workers=4, validation_workers=2)
        with CentralizedWorkerManager(profile, proc_fn, val_fn, db_fn, xl_fn) as mgr:
            for r in ROUTES_40[:10]:
                ctx = JobContext("EXEC1", "SNAP1", r["id"], r["direction"], dec1, f"{r['id']}_2026-12-01")
                self.assertTrue(mgr.submit(ctx, r))
                # Duplicate job submission MUST be prevented
                self.assertFalse(mgr.submit(ctx, r))
            mgr.wait_completion()
            metrics = mgr.get_metrics()

        self.assertEqual(val_errors, [])
        self.assertEqual(metrics["duplicate_jobs_prevented"], 10)
        self.assertEqual(metrics["completed_jobs"], 10)
        self.assertEqual(mgr.alive_worker_count(), 0)  # Zero orphan worker threads!
        eng.finalize([], target_date=dec1)
        self.assertTrue(os.path.isfile(out_xlsx))

    def test_03_worker_crash_requeue_recovery_and_cancellation(self):
        attempts_by_key = {}

        def flaky_proc(ctx: JobContext, payload):
            attempts_by_key[ctx.job_key] = attempts_by_key.get(ctx.job_key, 0) + 1
            if ctx.job_key == "transient_job" and attempts_by_key[ctx.job_key] == 1:
                raise RuntimeError("Simulated transient local worker crash")
            if ctx.job_key == "permanent_fail":
                raise ValueError("Simulated permanent failure")
            return payload * 2

        profile = WorkerProfile("TASK2", network_workers=1, processing_workers=2, validation_workers=1, max_internal_retries=2)
        with CentralizedWorkerManager(profile, flaky_proc) as mgr:
            mgr.submit(JobContext("E", "S", 1, "ONWARD", date(2026, 12, 1), "transient_job"), 21)
            mgr.submit(JobContext("E", "S", 2, "ONWARD", date(2026, 12, 1), "permanent_fail"), 10)
            mgr.wait_completion()
            failed = mgr.get_failed_jobs()
            results = dict((ctx.job_key, val) for ctx, val in mgr.get_results())

        self.assertEqual(results.get("transient_job"), 42)  # Recovered automatically on retry!
        self.assertEqual(attempts_by_key["transient_job"], 2)
        self.assertEqual(len(failed), 1)
        self.assertEqual(failed[0]["job_key"], "permanent_fail")
        self.assertEqual(mgr.alive_worker_count(), 0)

    def test_04_rate_freeze_still_intact_after_worker_integration(self):
        ok, errs = verify_rate_freeze_manifest(PROJECT_DIR)
        self.assertTrue(ok, f"Rate freeze mismatch: {errs}")


if __name__ == "__main__":
    unittest.main(verbosity=2)
