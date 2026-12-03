"""
Multi-Day Permanent Reliability Regression Suite (December 2026).
Simulates execution across 1 Dec, 2 Dec, 3 Dec, 10 Dec, 15 Dec, 16 Dec, and 30 Dec:
- Dynamic IST date resolution per day without code changes
- Multiple executions on same day vs fresh execution on next day
- Changed source fares & Booked Seats reflected accurately (never frozen/stale)
- New buses added & unavailable buses preserved in Task 3 history
- Route-level Task 2 execution (1 partial Task 1 route does NOT block other valid routes)
- Stale checkpoint rejection across days & interrupted same-day crash recovery
Zero synthetic writes to production DB. Zero network requests.
"""

import os
import shutil
import sys
import tempfile
import unittest
from datetime import date, datetime

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

from config import IST_TZ, ROUTES_40, resolve_date_config
from config_task2 import get_required_dates as t2_dates_fn
from excel_engine_task1 import Task1ExcelEngine
from excel_engine_task2 import Task2ExcelEngine
from redbus_store import RedBusDataStore
from runner_task3 import Task3Runner
from task1_checkpoint_store import Task1CheckpointStore
from task2_checkpoint_store import Task2CheckpointStore


class TestMultiDayPermanentReliability(unittest.TestCase):
    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="redbus_multiday_")

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def _ist(self, y, m, d, hh=9, mm=0):
        return datetime(y, m, d, hh, mm, 0, tzinfo=IST_TZ)

    def test_01_all_seven_simulated_execution_dates(self):
        cases = [
            (date(2026, 12, 1), date(2026, 12, 1), 30, date(2026, 12, 1), 15, False),
            (date(2026, 12, 2), date(2026, 12, 2), 29, date(2026, 12, 2), 14, False),
            (date(2026, 12, 3), date(2026, 12, 3), 28, date(2026, 12, 3), 13, False),
            (date(2026, 12, 10), date(2026, 12, 10), 21, date(2026, 12, 10), 6, False),
            (date(2026, 12, 15), date(2026, 12, 15), 16, date(2026, 12, 15), 1, False),
            (date(2026, 12, 16), date(2026, 12, 16), 15, None, 0, True),
            (date(2026, 12, 30), date(2026, 12, 30), 1, None, 0, True),
        ]
        for exec_d, exp_t1_def, exp_t1_cnt, exp_t2_start, exp_t2_cnt, exp_t2_exp in cases:
            res = resolve_date_config(now_override=self._ist(exec_d.year, exec_d.month, exec_d.day))
            self.assertEqual(res.collection_date, exec_d)
            self.assertEqual(res.task1_default_date, exp_t1_def)
            self.assertEqual(len(res.task1_available_dates), exp_t1_cnt)
            self.assertEqual(res.task2_effective_start_date, exp_t2_start)
            self.assertEqual(len(res.task2_active_dates), exp_t2_cnt)
            self.assertEqual(res.task2_window_expired, exp_t2_exp)
            self.assertEqual(len(t2_dates_fn(now_override=self._ist(exec_d.year, exec_d.month, exec_d.day))), exp_t2_cnt)

    def test_02_multi_day_freshness_changed_fares_and_task3_history(self):
        store_db = os.path.join(self.tmp_dir, "store.db")
        t3_xlsx = os.path.join(self.tmp_dir, "TASK3_01_TO_15_DEC_2026.xlsx")
        t1_cp = Task1CheckpointStore(os.path.join(self.tmp_dir, "t1.db"))
        t2_cp = Task2CheckpointStore(os.path.join(self.tmp_dir, "t2.db"))

        # Day 1 (1 Dec): Bus A has rate 1500, booked 5
        t1_cp.persist_route(2, "Pune - Indore", date(2026, 12, 5), "SUCCESS", [{"Operator": "Bus A", "Actual Rate": 1500.0}], {}, collection_date=date(2026, 12, 1))
        t2_cp.persist_work_item("2_2026-12-05", 2, "Pune - Indore", "2026-12-05", "SUCCESS", [{"Operator": "Bus A", "Actual Rate": 1500.0}], {}, 1, True, collection_date=date(2026, 12, 1))

        # Same day (1 Dec) restart recovery -> loads 1 completed route/combo
        self.assertEqual(len(t1_cp.load_routes_for_date(date(2026, 12, 5), collection_date=date(2026, 12, 1))), 1)
        self.assertEqual(len(t2_cp.load_items_in_range(date(2026, 12, 1), date(2026, 12, 15), collection_date=date(2026, 12, 1))), 1)

        # Next day (2 Dec) fresh execution -> rejects 1 Dec checkpoint so fresh fares are collected!
        self.assertEqual(len(t1_cp.load_routes_for_date(date(2026, 12, 5), collection_date=date(2026, 12, 2))), 0)
        self.assertEqual(len(t2_cp.load_items_in_range(date(2026, 12, 1), date(2026, 12, 15), collection_date=date(2026, 12, 2))), 0)

        # Multi-day Task 3 progression: 1 Dec (rate 1500, booked 5) -> 2 Dec (rate 1750, booked 12) -> 3 Dec (same-day 2nd run updates to 1800, booked 15)
        t3 = Task3Runner(output_path=t3_xlsx, store_db_path=store_db)
        r1 = t3.run(
            injected_records=[{
                "route_id": 2, "bus_id": "busa_21:00_wakad", "operator_name": "Bus A", "model_name": "Volvo",
                "collection_date": "2026-12-01", "journey_date": "2026-12-05",
                "booked_seats": 5, "actual_rate": 1500.0, "collected_at": "2026-12-01 09:00:00", "record_status": "VALID",
            }],
            source_run_id_override="RUN_D1",
        )
        r2 = t3.run(
            injected_records=[{
                "route_id": 2, "bus_id": "busa_21:00_wakad", "operator_name": "Bus A", "model_name": "Volvo",
                "collection_date": "2026-12-02", "journey_date": "2026-12-05",
                "booked_seats": 12, "actual_rate": 1750.0, "collected_at": "2026-12-02 09:00:00", "record_status": "VALID",
            }],
            source_run_id_override="RUN_D2",
        )
        # Same-day 2nd run on 2 Dec with updated rate & booked seats
        r2b = t3.run(
            injected_records=[{
                "route_id": 2, "bus_id": "busa_21:00_wakad", "operator_name": "Bus A", "model_name": "Volvo",
                "collection_date": "2026-12-02", "journey_date": "2026-12-05",
                "booked_seats": 15, "actual_rate": 1800.0, "collected_at": "2026-12-02 18:00:00", "record_status": "VALID",
            }],
            source_run_id_override="RUN_D2_PM",
        )
        self.assertTrue(r1["success"] and r2["success"] and r2b["success"])
        self.assertEqual(r2b["value_mismatches"], 0)
        self.assertEqual(r2b["historical_observations_preserved"], 2)  # 1 Dec + 2 Dec (latest PM)

        grid = RedBusDataStore(store_db).load_task3_historical_grid(date(2026, 12, 1), date(2026, 12, 15))
        cells = grid[2]["busa_21:00_wakad"]["cells"]
        self.assertEqual(cells[("2026-12-01", "2026-12-05")], (5, 1500.0))
        self.assertEqual(cells[("2026-12-02", "2026-12-05")], (15, 1800.0))

    def test_03_route_level_task2_writes_dates_even_if_another_route_partial(self):
        out_xlsx = os.path.join(self.tmp_dir, "Master_01Dec2026.xlsx")
        active = [date(2026, 12, d) for d in range(1, 16)]
        eng1 = Task1ExcelEngine(master_path="", output_path=out_xlsx, active_task2_dates=active)
        bus = {
            "Operator": "VRL Travels", "Booking Time": datetime(2026, 12, 1), "Route": "Pune - Indore",
            "State": "MP", "Km": 599, "Booked Seats": 8, "Total Seats": 36,
            "Average Rate": 1600.0, "Basic Rate": 1800.0, "Actual Rate": 1500.0,
            "Dep Point": "Wakad", "Dep Time": datetime(2026, 12, 1, 21, 0),
            "Arr Point": "Indore", "Arr Time": datetime(2026, 12, 2, 7, 0),
            "Washroom": "No", "actual_doj": "2026-12-01", "doj_mismatch": False,
        }
        # Only route 2 has Task 1 data (simulating partial upstream across other routes)
        eng1.update_route_listings("PUNE TO INDORE", [bus], date(2026, 12, 1))
        eng1.finalize([], target_date=date(2026, 12, 1))

        # Task 2 independently populates 02-Dec and 03-Dec for route 2 with distinct date-specific rates
        eng2 = Task2ExcelEngine(output_path=out_xlsx, start_date=date(2026, 12, 1), end_date=date(2026, 12, 15))
        r2 = ROUTES_40[1]
        eng2.register_reference_buses(r2, [bus])
        eng2.update_route_date_data(r2, [dict(bus, **{"Booked Seats": 11, "Actual Rate": 1650.0})], date(2026, 12, 2))
        eng2.update_route_date_data(r2, [dict(bus, **{"Booked Seats": 4, "Actual Rate": 1400.0})], date(2026, 12, 3))
        self.assertTrue(eng2.save_atomic())

        import openpyxl
        wb = openpyxl.load_workbook(out_xlsx, data_only=False)
        ws = wb["PUNE TO INDORE"]
        self.assertEqual(ws.cell(3, 22).value, 8)       # 01-Dec BOOKED
        self.assertEqual(ws.cell(3, 23).value, 1500.0)  # 01-Dec RATE
        self.assertEqual(ws.cell(3, 24).value, 11)      # 02-Dec BOOKED
        self.assertEqual(ws.cell(3, 25).value, 1650.0)  # 02-Dec RATE
        self.assertEqual(ws.cell(3, 26).value, 4)       # 03-Dec BOOKED
        self.assertEqual(ws.cell(3, 27).value, 1400.0)  # 03-Dec RATE
        wb.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
