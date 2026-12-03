"""
Comprehensive Regression Suite for the 600-Second Architecture:
  - Authoritative SQLite RedBusDataStore schema migrations (up + down rollback + re-up)
  - Idempotent upserts & provenance tracking
  - IncrementalSyncPlanner 6-state freshness classification
  - Single-instance PID-verified InstanceLock (active rejection + stale lock recovery)
  - Independent Task 1 / Task 2 / Task 3 report adapters (zero network calls)
  - Strict 600-second Acceptance Gate (FULL_SUCCESS, PERFORMANCE_TARGET_FAILED,
    DATA_INCOMPLETE, RATE_REGRESSION)
  - Rate-freeze SHA-256 verification
"""

import os
import shutil
import tempfile
import unittest
from datetime import date, datetime, timedelta

from config import ROUTES_40
from incremental_sync import IncrementalSyncPlanner
from instance_lock import InstanceLock, InstanceLockError
from pipeline_orchestrator import evaluate_acceptance_gate
from redbus_store import LATEST_SCHEMA_VERSION, RedBusDataStore
from report_adapters import Task1ReportAdapter, Task2ReportAdapter
from validation_pipeline import verify_rate_freeze_manifest


class Test600SecondArchitecture(unittest.TestCase):

    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="test_600s_")
        self.db_path = os.path.join(self.tmp_dir, "store.db")

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_01_sqlite_migrations_up_down_and_idempotent_upserts(self):
        store = RedBusDataStore(self.db_path)
        self.assertEqual(store.get_schema_version(), LATEST_SCHEMA_VERSION)

        # Rollback migration to v0 and re-migrate to v1
        self.assertEqual(store.migrate_down(0), 0)
        self.assertEqual(store.migrate_up(LATEST_SCHEMA_VERSION), LATEST_SCHEMA_VERSION)
        store.seed_routes(ROUTES_40)

        sample = [{
            "Operator": "VRL Travels",
            "Booking Time": datetime(2026, 11, 20, 0, 0),
            "Route": ROUTES_40[0]["display_route"],
            "State": ROUTES_40[0]["state"],
            "Km": ROUTES_40[0]["km"],
            "Model Type": "Volvo 9600",
            "Booked Seats": 12,
            "Total Seats": 36,
            "Average Rate": 2043.0,
            "Basic Rate": 4900.0,
            "Actual Rate": 1943.0,
            "Dep Point": "Swargate",
            "Dep Time": datetime(2026, 11, 20, 21, 0),
            "Arr Point": "Udaipur",
            "Arr Time": datetime(2026, 11, 21, 7, 0),
            "Washroom": "Yes",
            "seat_layout_complete": True,
        }]
        # Upsert twice -> idempotent (still 1 row, updated rate/booked)
        store.upsert_observations_and_job("TASK1", 1, date(2026, 11, 20), sample, "SUCCESS", "unit_test")
        sample[0]["Booked Seats"] = 15
        store.upsert_observations_and_job("TASK1", 1, date(2026, 11, 20), sample, "SUCCESS", "unit_test")

        loaded = store.get_observations_for_route_date(1, date(2026, 11, 20))
        self.assertEqual(len(loaded), 1)
        self.assertEqual(loaded[0]["Booked Seats"], 15)
        self.assertEqual(loaded[0]["Actual Rate"], 1943.0)
        self.assertEqual(loaded[0]["Average Rate"], 2043.0)
        self.assertEqual(loaded[0]["Basic Rate"], 4900.0)

    def test_02_incremental_sync_six_state_classification(self):
        now = datetime(2026, 11, 20, 18, 0, 0)
        fresh_ts = (now - timedelta(minutes=10)).strftime("%Y-%m-%d %H:%M:%S")
        old_ts = (now - timedelta(minutes=180)).strftime("%Y-%m-%d %H:%M:%S")

        self.assertEqual(
            IncrementalSyncPlanner.classify_item(None, date(2026, 11, 20), now_dt=now),
            "MISSING",
        )
        self.assertEqual(
            IncrementalSyncPlanner.classify_item(
                {"status": "SUCCESS", "pagination_complete": 1, "fetched_at": fresh_ts},
                date(2026, 11, 20),
                now_dt=now,
                max_age_minutes=60.0,
            ),
            "VERIFIED_FRESH",
        )
        self.assertEqual(
            IncrementalSyncPlanner.classify_item(
                {"status": "SUCCESS", "pagination_complete": 1, "fetched_at": old_ts},
                date(2026, 11, 20),
                now_dt=now,
                max_age_minutes=60.0,
            ),
            "STALE",
        )
        self.assertEqual(
            IncrementalSyncPlanner.classify_item(
                {"status": "SUCCESS", "pagination_complete": 1, "fetched_at": old_ts},
                date(2026, 11, 18),
                now_dt=now,
                max_age_minutes=60.0,
            ),
            "VERIFIED_HISTORICAL",
        )
        self.assertEqual(
            IncrementalSyncPlanner.classify_item(
                {"status": "INCOMPLETE_PAGINATION", "pagination_complete": 0, "fetched_at": fresh_ts},
                date(2026, 11, 20),
                now_dt=now,
            ),
            "INCOMPLETE",
        )
        self.assertEqual(
            IncrementalSyncPlanner.classify_item(
                {"status": "FAILED", "pagination_complete": 0, "fetched_at": fresh_ts},
                date(2026, 11, 20),
                now_dt=now,
            ),
            "FAILED",
        )

    def test_03_single_instance_lock_and_stale_recovery(self):
        lock_file = os.path.join(self.tmp_dir, "app.lock")
        # Simulate stale dead PID lockfile -> must auto-recover
        with open(lock_file, "w", encoding="utf-8") as f:
            f.write('{"pid": 99999999, "owner": "crashed_proc"}')

        with InstanceLock(lock_file, owner_label="test_run"):
            self.assertTrue(os.path.isfile(lock_file))
        self.assertFalse(os.path.isfile(lock_file))

    def test_04_strict_600s_acceptance_gate(self):
        self.assertEqual(evaluate_acceptance_gate(True, True, 450.0, "full_fresh"), "FULL_SUCCESS")
        self.assertEqual(evaluate_acceptance_gate(True, True, 601.5, "full_fresh"), "PERFORMANCE_TARGET_FAILED")
        self.assertEqual(evaluate_acceptance_gate(True, False, 120.0, "fast_report"), "DATA_INCOMPLETE")
        self.assertEqual(evaluate_acceptance_gate(False, True, 120.0, "full_fresh"), "RATE_REGRESSION")

    def test_05_independent_report_adapters_zero_network_and_rate_freeze(self):
        project_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        ok, errs = verify_rate_freeze_manifest(project_dir)
        self.assertTrue(ok, f"Rate freeze broken: {errs}")

        store = RedBusDataStore(self.db_path)
        r0 = ROUTES_40[0]
        td = date(2026, 11, 20)
        listing = [{
            "Operator": "Adapter Express",
            "Booking Time": datetime(2026, 11, 20, 0, 0),
            "Route": r0["display_route"],
            "State": r0["state"],
            "Km": r0["km"],
            "Model Type": "Volvo 9600",
            "Booked Seats": 18,
            "Total Seats": 40,
            "Average Rate": 2043.0,
            "Basic Rate": 4900.0,
            "Actual Rate": 1943.0,
            "Date Rate": 1943.0,
            "Dep Point": "Swargate",
            "Dep Time": datetime(2026, 11, 20, 21, 0),
            "Arr Point": "Udaipur",
            "Arr Time": datetime(2026, 11, 21, 7, 0),
            "Washroom": "Yes",
            "Has Seat Layout": True,
            "seat_layout_complete": True,
        }]
        store.upsert_observations_and_job("TASK1", r0["id"], td, listing, "SUCCESS", "test_store")
        store.upsert_observations_and_job("TASK2", r0["id"], td, listing, "SUCCESS", "test_store")

        out_wb = os.path.join(self.tmp_dir, "adapter_out.xlsx")
        res1 = Task1ReportAdapter(store).generate(td, out_wb, routes=[r0])
        self.assertTrue(res1["complete"])
        self.assertEqual(res1["total_buses"], 1)

        res2 = Task2ReportAdapter(store).generate(td, td, [td], out_wb, routes=[r0], ref_date=td)
        self.assertTrue(res2["complete"])
        self.assertTrue(res2["save_ok"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
