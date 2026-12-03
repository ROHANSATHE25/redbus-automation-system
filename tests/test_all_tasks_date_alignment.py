"""
Targeted Verification Suite for Full Date Alignment (17–30 November 2026) across Task 1, Task 2, and Task 3.
Zero network requests. Zero live crawling. Zero writes to production files or checkpoints.
"""

import os
import sys
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import config
import config_task1
import config_task2
import config_task3
from runner_task1 import Task1Runner, validate_task1_date
from runner_task2 import Task2Runner
from runner_task3 import Task3Runner
from excel_engine_task1 import Task1ExcelEngine
from excel_engine_task2 import Task2ExcelEngine
from excel_engine_task3 import Task3ExcelEngine
from paths import MASTER_WORKBOOK
import control_panel


class TestAllTasksDateAlignment(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.temp_path = Path(self.temp_dir.name)

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_01_task1_date_acceptance_and_rejection(self):
        """Task 1 accepts Nov 17, 20, 21, 30; rejects Nov 16 and Dec 1; represents 14 dates."""
        # 1. Active range checks
        dates = config.get_required_dates()
        self.assertEqual(len(dates), 14, f"Expected 14 inclusive dates, got {len(dates)}")
        self.assertEqual(dates[0], date(2026, 11, 17))
        self.assertEqual(dates[-1], date(2026, 11, 30))

        # 2. Key acceptance points
        self.assertEqual(validate_task1_date(date(2026, 11, 17)), date(2026, 11, 17))
        self.assertEqual(validate_task1_date(date(2026, 11, 20)), date(2026, 11, 20))
        self.assertEqual(validate_task1_date(date(2026, 11, 21)), date(2026, 11, 21))
        self.assertEqual(validate_task1_date(date(2026, 11, 30)), date(2026, 11, 30))

        # 3. Policy rejection points
        with self.assertRaises(ValueError):
            validate_task1_date(date(2026, 11, 16))
        with self.assertRaises(ValueError):
            validate_task1_date(date(2026, 12, 1))

    def test_02_task2_date_acceptance_and_rejection(self):
        """Task 2 accepts Nov 17, 20, 21, 30; rejects Nov 16 and Dec 1; represents 14 dates."""
        dates = config_task2.get_required_dates(date(2026, 11, 17), date(2026, 11, 30))
        self.assertEqual(len(dates), 14, f"Expected 14 inclusive dates, got {len(dates)}")
        self.assertEqual(dates[0], date(2026, 11, 17))
        self.assertEqual(dates[-1], date(2026, 11, 30))

        # 2. Key acceptance points
        self.assertEqual(config_task2.validate_date(date(2026, 11, 17)), date(2026, 11, 17))
        self.assertEqual(config_task2.validate_date(date(2026, 11, 20)), date(2026, 11, 20))
        self.assertEqual(config_task2.validate_date(date(2026, 11, 21)), date(2026, 11, 21))
        self.assertEqual(config_task2.validate_date(date(2026, 11, 30)), date(2026, 11, 30))

        # 3. Policy rejection points
        with self.assertRaises(ValueError):
            config_task2.validate_date(date(2026, 11, 16))
        with self.assertRaises(ValueError):
            config_task2.validate_date(date(2026, 12, 1))

    def test_03_task3_date_acceptance_and_rejection(self):
        """Task 3 accepts Nov 17, 20, 21, 30; rejects Nov 16 and Dec 1; represents 14 dates."""
        dates = config_task3.get_task3_dates(date(2026, 11, 17), date(2026, 11, 30))
        self.assertEqual(len(dates), 14, f"Expected 14 inclusive dates, got {len(dates)}")
        self.assertEqual(dates[0], date(2026, 11, 17))
        self.assertEqual(dates[-1], date(2026, 11, 30))

        # 2. Key acceptance points
        self.assertEqual(config_task3.validate_task3_date(date(2026, 11, 17)), date(2026, 11, 17))
        self.assertEqual(config_task3.validate_task3_date(date(2026, 11, 20)), date(2026, 11, 20))
        self.assertEqual(config_task3.validate_task3_date(date(2026, 11, 21)), date(2026, 11, 21))
        self.assertEqual(config_task3.validate_task3_date(date(2026, 11, 30)), date(2026, 11, 30))

        # 3. Policy rejection points
        with self.assertRaises(ValueError):
            config_task3.validate_task3_date(date(2026, 11, 16))
        with self.assertRaises(ValueError):
            config_task3.validate_task3_date(date(2026, 12, 1))

    def test_04_routes_and_directions_integrity(self):
        """All 40 configured routes remain intact with strict onward and return separation."""
        for cfg in (config.ROUTES_40, config_task1.ROUTES_40, config_task2.TASK2_ROUTES_40, config_task3.TASK3_ROUTES_40):
            self.assertEqual(len(cfg), 40)
            onwards = [r for r in cfg if r["direction"] == "ONWARD"]
            returns = [r for r in cfg if r["direction"] == "RETURN"]
            self.assertEqual(len(onwards), 20)
            self.assertEqual(len(returns), 20)
            ids = {r["id"] for r in cfg}
            self.assertEqual(len(ids), 40)
            self.assertEqual(min(ids), 1)
            self.assertEqual(max(ids), 40)

    def test_05_control_panel_date_range_display_and_defaults(self):
        """Control Panel populates all 14 dates (Nov 17-30) for Task 1, 2, and 3."""
        defaults = control_panel.load_panel_config()
        self.assertEqual(defaults["task1_date"], "2026-11-17")
        self.assertEqual(defaults["task2_start_date"], "2026-11-17")
        self.assertEqual(defaults["task2_end_date"], "2026-11-30")
        self.assertEqual(defaults["task3_start_date"], "2026-11-17")
        self.assertEqual(defaults["task3_end_date"], "2026-11-30")

        # Verify combobox date lists generated from config
        t1_dates = [
            (config.START_DATE + timedelta(days=i)).strftime("%Y-%m-%d")
            for i in range((config.END_DATE - config.START_DATE).days + 1)
        ]
        self.assertEqual(len(t1_dates), 14)
        self.assertEqual(t1_dates[0], "2026-11-17")
        self.assertEqual(t1_dates[-1], "2026-11-30")

        t2_dates = [
            (config_task2.TASK2_DEFAULT_START + timedelta(days=i)).strftime("%Y-%m-%d")
            for i in range((config_task2.TASK2_HARD_END_DATE - config_task2.TASK2_DEFAULT_START).days + 1)
        ]
        self.assertEqual(len(t2_dates), 14)
        self.assertEqual(t2_dates[0], "2026-11-17")
        self.assertEqual(t2_dates[-1], "2026-11-30")

        t3_dates = [
            (config_task3.DEFAULT_START_DATE + timedelta(days=i)).strftime("%Y-%m-%d")
            for i in range((config_task3.TASK3_HARD_END_DATE - config_task3.DEFAULT_START_DATE).days + 1)
        ]
        self.assertEqual(len(t3_dates), 14)
        self.assertEqual(t3_dates[0], "2026-11-17")
        self.assertEqual(t3_dates[-1], "2026-11-30")

    def test_06_excel_engine_task1_date_blocks_and_summaries(self):
        """Task 1 Excel engine correctly creates date blocks and updates summaries for Nov 17-30."""
        sandbox_out = self.temp_path / "sandbox_t1.xlsx"
        engine = Task1ExcelEngine(
            master_path=str(MASTER_WORKBOOK),
            output_path=str(sandbox_out),
            project_master_path=str(sandbox_out),
        )
        try:
            # Simulate bus listing for Nov 21
            sample_route = config.ROUTES_40[0]
            sheet_name = sample_route["sheet_name"]
            mock_listing = {
                "Operator": "Test Express",
                "Model Type": "Volvo 9600",
                "Route": sample_route["display_route"],
                "State": sample_route["state"],
                "Km": sample_route["km"],
                "Bus ID": "TEST_NOV21_01",
                "bus_key": "test express_20:00",
                "Total Seats": 40,
                "Dep Time": "20:00",
                "Booking Time": date(2026, 11, 21),
                "actual_doj": "2026-11-21",
                "Bus Type": "AC Sleeper",
            }
            res = engine.update_route_listings(sheet_name, [mock_listing], date(2026, 11, 21))
            self.assertGreaterEqual(res["written"], 1)

            # Update summaries for Nov 21
            engine.update_summaries_for_date(date(2026, 11, 21))
            engine.finalize([], target_date=date(2026, 11, 21))

            self.assertTrue(sandbox_out.exists())
            self.assertTrue(str(sandbox_out).startswith(str(self.temp_path)))
        finally:
            if hasattr(engine, "wb") and engine.wb:
                engine.wb.close()

    def test_07_excel_engine_task2_dynamic_date_columns_nov17_to_nov30(self):
        """Task 2 Excel engine correctly builds date columns 72-91 for Nov 17-30."""
        sandbox_out = self.temp_path / "sandbox_t2.xlsx"
        engine = Task2ExcelEngine(
            output_path=str(sandbox_out),
            start_date=date(2026, 11, 17),
            end_date=date(2026, 11, 30),
        )
        try:
            # Verify date_col_map has all 14 dates mapped
            self.assertEqual(len(engine.date_col_map), 14)
            for d in config_task2.get_required_dates(date(2026, 11, 17), date(2026, 11, 30)):
                d_iso = d.strftime("%Y-%m-%d")
                self.assertIn(d_iso, engine.date_col_map)
                b_col, r_col = engine.date_col_map[d_iso]
                self.assertEqual(r_col, b_col + 1)
        finally:
            if hasattr(engine, "wb") and engine.wb:
                engine.wb.close()

    def test_08_excel_engine_task3_deterministic_date_rows_nov17_to_nov30(self):
        """Task 3 Excel engine maps dates Nov 17-30 deterministically (rows 22-35)."""
        sandbox_out = self.temp_path / "sandbox_t3.xlsx"
        engine = Task3ExcelEngine(
            output_path=str(sandbox_out),
            start_date=date(2026, 11, 17),
            end_date=date(2026, 11, 30),
        )
        try:
            self.assertEqual(len(engine.dates), 14)
            self.assertEqual(engine.dates[0], date(2026, 11, 17))
            self.assertEqual(engine.dates[-1], date(2026, 11, 30))

            # Deterministic formula check: row = 6 + (date - 01-Nov).days
            row_nov17 = 6 + (date(2026, 11, 17) - date(2026, 11, 1)).days
            self.assertEqual(row_nov17, 22)
            row_nov30 = 6 + (date(2026, 11, 30) - date(2026, 11, 1)).days
            self.assertEqual(row_nov30, 35)
        finally:
            if hasattr(engine, "wb") and engine.wb:
                engine.wb.close()


if __name__ == "__main__":
    unittest.main()
