"""
Tests for High-Performance Pipeline Architecture, Rate-Freeze Integrity,
Isolated Concurrency, Pagination Contract, SQLite Checkpoints, and Profiler.
"""

import asyncio
import json
import os
import shutil
import tempfile
import time
import unittest
from datetime import date, datetime
from unittest.mock import AsyncMock, MagicMock, patch

import openpyxl

from config_task1 import ROUTES_40
from isolated_worker_pool import IsolatedWorkerPool
from performance_profiler import PerformanceProfiler
from pipeline_orchestrator import PipelineOrchestrator
from request_coordinator import RequestCoordinator
from runner_task1 import Task1Runner
from task1_checkpoint_store import Task1CheckpointStore
from validation_pipeline import (
    classify_zero_listings,
    validate_pagination_result,
    verify_rate_freeze_manifest,
)


class TestPipelineAndPerformanceArchitecture(unittest.TestCase):

    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="test_pipe_")

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_01_rate_freeze_manifest_intact(self):
        ok, errs = verify_rate_freeze_manifest(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        self.assertTrue(ok, f"Rate freeze violated: {errs}")
        self.assertEqual(errs, [])

    def test_02_performance_profiler_percentiles_and_report(self):
        prof = PerformanceProfiler(run_label="unit_test", mode="offline_benchmark")
        for v in [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1.0]:
            prof.record_duration("stage_a", v)
        prof.increment("provider_requests_ok", 10)
        prof.finish()
        summary = prof.summary()
        self.assertEqual(summary["stages"]["stage_a"]["count"], 10)
        self.assertAlmostEqual(summary["stages"]["stage_a"]["p50_sec"], 0.55, places=2)
        self.assertGreaterEqual(summary["stages"]["stage_a"]["p95_sec"], 0.95)
        self.assertEqual(summary["counters"]["provider_requests_ok"], 10)

        rep_path = os.path.join(self.tmp_dir, "bench.json")
        prof.save_report(rep_path)
        self.assertTrue(os.path.exists(rep_path))
        with open(rep_path, encoding="utf-8") as f:
            loaded = json.load(f)
        self.assertEqual(loaded["run_label"], "unit_test")

    def test_03_request_coordinator_rate_limit_and_circuit_breaker(self):
        prof = PerformanceProfiler(run_label="coord_test")
        coord = RequestCoordinator(
            max_concurrent_requests=2,
            max_requests_per_sec=100.0,
            circuit_failure_threshold=3,
            circuit_cooldown_sec=0.05,
            profiler=prof,
        )

        async def _run():
            await coord.acquire()
            coord.record_success()
            coord.release()

            b1 = coord.record_rate_limit(status_code=429, retry_after_sec=1.5)
            self.assertEqual(b1, 1.5)
            coord.record_rate_limit(status_code=500)
            coord.record_rate_limit(status_code=429)
            self.assertTrue(coord.stats()["circuit_open"])
            await asyncio.sleep(0.06)
            self.assertFalse(coord.stats()["circuit_open"])

        asyncio.run(_run())
        self.assertEqual(prof.summary()["counters"]["http_429"], 2)
        self.assertEqual(prof.summary()["counters"]["http_5xx"], 1)
        self.assertEqual(prof.summary()["counters"]["circuit_breaker_trips"], 1)

    def test_04_isolated_worker_pool_parallel_distinct_workers(self):
        created_workers = []
        active_by_worker = {}

        class DummyWorker:
            def __init__(self, wid):
                self.wid = wid
                self.started = False
                self.closed = False
                self.items_seen = []
                created_workers.append(self)

        async def start_w(w):
            w.started = True

        async def close_w(w):
            w.closed = True

        async def handle(w, item, wid):
            self.assertEqual(w.wid, wid)
            w.items_seen.append(item)
            await asyncio.sleep(0.03)
            return (wid, item)

        async def _run():
            pool = IsolatedWorkerPool(
                worker_factory=DummyWorker,
                worker_start=start_w,
                worker_close=close_w,
                max_workers=3,
            )
            t0 = time.perf_counter()
            res = await pool.run([1, 2, 3, 4, 5, 6], handle)
            elapsed = time.perf_counter() - t0
            return res, elapsed

        res, elapsed = asyncio.run(_run())
        self.assertEqual(len(res), 6)
        self.assertEqual(len(created_workers), 3)
        self.assertTrue(all(w.started and w.closed for w in created_workers))
        # 6 items x 30ms across 3 isolated workers should finish well under serial 180ms
        self.assertLess(elapsed, 0.16)

    def test_05_validation_pipeline_pagination_and_zero_listings(self):
        ok, reason = validate_pagination_result(50, 50, [])
        self.assertTrue(ok)
        ok_err, reason_err = validate_pagination_result(50, 20, [{"status": 429}])
        self.assertFalse(ok_err)
        self.assertIn("429", reason_err)

        # Zero listings is ONLY valid when HTTP is OK and DOJ is verified
        self.assertEqual(classify_zero_listings(True, True, 0, 0), "VERIFIED_NO_SERVICE")
        self.assertEqual(classify_zero_listings(False, True, 0, 0, "HTTP 500"), "RETRYABLE_FAILURE")
        self.assertEqual(classify_zero_listings(True, False, 0, 0), "DATE_NOT_VERIFIED")

    def test_06_task1_sqlite_checkpoint_durability_and_resume(self):
        db_path = os.path.join(self.tmp_dir, "t1_chk.db")
        out_xlsx = os.path.join(self.tmp_dir, "t1_out.xlsx")
        target_d = date(2026, 11, 20)
        r0, r1 = ROUTES_40[0], ROUTES_40[1]

        store = Task1CheckpointStore(db_path)
        sample_listing = [{
            "Operator": "VRL Travels",
            "Booking Time": datetime(2026, 11, 20, 0, 0),
            "Route": r0["display_route"],
            "State": r0["state"],
            "Km": r0["km"],
            "Model Type": "Volvo 9600",
            "Booked Seats": 10,
            "Total Seats": 36,
            "Average Rate": 2043.0,
            "Basic Rate": 4900.0,
            "Actual Rate": 1943.0,
            "Dep Point": "Swargate",
            "Dep Time": datetime(2026, 11, 20, 21, 0),
            "Arr Point": "Lakdikapul",
            "Arr Time": datetime(2026, 11, 21, 7, 0),
            "Washroom": "Yes",
            "Bus Routes": "Pune > Udaipur",
            "basic_rate_status": "VERIFIED_COMPLETE_LAYOUT",
        }]
        store.persist_route(
            route_id=r0["id"],
            route_name=r0["display_route"],
            target_date=target_d,
            status="SUCCESS",
            listings=sample_listing,
            audit_entry={
                "route_name": r0["display_route"],
                "origin": r0["from_city"],
                "destination": r0["to_city"],
                "requested_date": target_d,
                "redbus_doj": "2026-11-20",
                "status": "SUCCESS",
                "buses_reported": 1,
                "buses_collected": 1,
                "buses_written": 1,
                "new_rows_added": 1,
                "existing_rows_updated": 0,
                "verified_actual_fares": 1,
                "verified_seat_layouts": 1,
                "error_details": "",
                "timestamp": "2026-11-20 12:00:00",
            },
        )

        # Resume Task1Runner with routes [r0, r1]: r0 must be skipped from crawl and replayed to Excel!
        runner = Task1Runner(
            target_date=target_d,
            route_ids=[r0["id"], r1["id"]],
            output_desktop_file=out_xlsx,
            checkpoint_db_path=db_path,
            max_workers=1,
        )
        crawled_ids = []

        async def fake_fetch_route(route, td):
            crawled_ids.append(route["id"])
            return {
                "status": "SUCCESS",
                "buses_reported": 1,
                "buses_collected": 1,
                "verified_seat_layouts": 1,
                "redbus_doj": "2026-11-20",
                "listings": [{
                    **sample_listing[0],
                    "Route": route["display_route"],
                }],
            }

        runner.crawler.start = AsyncMock()
        runner.crawler.close = AsyncMock()
        runner.crawler.fetch_route = AsyncMock(side_effect=fake_fetch_route)

        res = asyncio.run(runner.run())
        self.assertTrue(res["success"])
        self.assertEqual(crawled_ids, [r1["id"]])  # r0 skipped!
        self.assertTrue(os.path.exists(out_xlsx))
        # Both routes now marked excel_committed = 1 in SQLite
        loaded = store.load_routes_for_date(target_d)
        self.assertEqual(len(loaded), 2)
        self.assertTrue(all(x["excel_committed"] for x in loaded))


if __name__ == "__main__":
    unittest.main(verbosity=2)
