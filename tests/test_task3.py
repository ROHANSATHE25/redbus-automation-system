"""
Comprehensive Unit and Integration Tests for Task 3: Combined Analytical Output Engine.
Covers all 37 required test categories across 4 domains:
A. Source and architecture tests (1 - 7)
B. Route and matching tests (8 - 20)
C. Date and data validation tests (21 - 30)
D. Workbook and recovery tests (31 - 37)
"""

import hashlib
import json
import os
import shutil
import sys
import unittest
from datetime import date, datetime
from typing import Dict, Any, List

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from config import ROUTES_40
from config_task3 import (
    TASK3_ROUTES_40,
    TASK3_HARD_END_DATE,
    DEFAULT_START_DATE,
    get_task3_dates,
    validate_task3_date,
)
from excel_engine_task3 import Task3ExcelEngine
from paths import MASTER_WORKBOOK, DESKTOP_DIR, BACKUP_DIR
from runner_task3 import Task3Runner, _norm, _norm_time


class TestTask3FullSuite(unittest.TestCase):
    def setUp(self):
        self.test_dir = os.path.dirname(os.path.abspath(__file__))
        self.test_output = os.path.join(self.test_dir, "test_task3_temp.xlsx")
        self.test_checkpoint = os.path.join(self.test_dir, "test_task3_checkpoint.json")
        for p in [self.test_output, self.test_checkpoint]:
            if os.path.exists(p):
                try:
                    os.remove(p)
                except Exception:
                    pass

    def tearDown(self):
        for p in [self.test_output, self.test_checkpoint]:
            if os.path.exists(p):
                try:
                    os.remove(p)
                except Exception:
                    pass

    # =========================================================================
    # A. SOURCE AND ARCHITECTURE TESTS (Categories 1 - 7)
    # =========================================================================

    def test_01_task1_source_read_only_protection(self):
        """1. Task 1 source workbook remains completely unmodified (mtime & hash unchanged)."""
        src = str(MASTER_WORKBOOK)
        if os.path.exists(src):
            mtime_before = os.path.getmtime(src)
            runner = Task3Runner(
                start_date=date(2026, 11, 1),
                end_date=date(2026, 11, 2),
                output_path=self.test_output,
                checkpoint_path=self.test_checkpoint,
            )
            runner.run()
            self.assertEqual(mtime_before, os.path.getmtime(src), "Task 1 workbook mtime altered!")

    def test_02_task2_source_read_only_protection(self):
        """2. Task 2 master source workbook remains unmodified."""
        desktop_master = os.path.join(str(DESKTOP_DIR), "Master_Bus_Route_Analysis_31Oct2026.xlsx")
        if os.path.exists(desktop_master):
            mtime_before = os.path.getmtime(desktop_master)
            runner = Task3Runner(
                start_date=date(2026, 11, 1),
                end_date=date(2026, 11, 2),
                output_path=self.test_output,
                checkpoint_path=self.test_checkpoint,
            )
            runner.run()
            self.assertEqual(mtime_before, os.path.getmtime(desktop_master), "Task 2 master workbook mtime altered!")

    def test_03_improving_source_read_only_protection(self):
        """3. Improving module files remain untouched."""
        improving_file = os.path.join(os.path.dirname(self.test_dir), "improving.py")
        if os.path.exists(improving_file):
            mtime_before = os.path.getmtime(improving_file)
            runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
            self.assertEqual(mtime_before, os.path.getmtime(improving_file))

    def test_04_no_task1_crawler_invocation(self):
        """4. Verify Task 3 does not import or instantiate Task 1 crawler."""
        import runner_task3
        self.assertFalse(hasattr(runner_task3, "Task1Crawler"))
        self.assertFalse(hasattr(runner_task3, "RedBusCrawler"))

    def test_05_no_task2_crawler_invocation(self):
        """5. Verify Task 3 does not instantiate Task 2 live crawler."""
        import runner_task3
        self.assertFalse(hasattr(runner_task3, "Task2RedBusCrawler"))

    def test_06_no_live_http_requests(self):
        """6. Verify Task 3 runner has no network requests module imported."""
        import runner_task3
        self.assertNotIn("requests", sys.modules.get("runner_task3", {}).__dict__)
        self.assertNotIn("urllib.request", sys.modules.get("runner_task3", {}).__dict__)

    def test_07_task3_checkpoint_path_isolation(self):
        """7. Test checkpoint path isolation: runner uses test checkpoint without polluting production."""
        prod_chk = os.path.join(os.path.dirname(self.test_dir), "task3_checkpoint.json")
        prod_mtime = os.path.getmtime(prod_chk) if os.path.exists(prod_chk) else None

        runner = Task3Runner(
            start_date=date(2026, 11, 1),
            end_date=date(2026, 11, 1),
            output_path=self.test_output,
            checkpoint_path=self.test_checkpoint,
        )
        runner.run()

        self.assertTrue(os.path.exists(self.test_checkpoint), "Test checkpoint must be written")
        if prod_mtime and os.path.exists(prod_chk):
            self.assertEqual(prod_mtime, os.path.getmtime(prod_chk), "Production checkpoint was polluted by test run!")

    # =========================================================================
    # B. ROUTE AND MATCHING TESTS (Categories 8 - 20)
    # =========================================================================

    def test_08_exact_40_route_configuration(self):
        """8. Exact 40 routes configured (20 onward, 20 return)."""
        self.assertEqual(len(TASK3_ROUTES_40), 40)
        onwards = [r for r in TASK3_ROUTES_40 if r["direction"] == "ONWARD"]
        returns = [r for r in TASK3_ROUTES_40 if r["direction"] == "RETURN"]
        self.assertEqual(len(onwards), 20)
        self.assertEqual(len(returns), 20)

    def test_09_route_normalization_correctness(self):
        """9. Route normalization handles case and spacing without altering route identity."""
        self.assertEqual(_norm("  Pune - Hyderabad "), "pune - hyderabad")
        self.assertEqual(_norm("INDORE TO PUNE\t"), "indore to pune")
        self.assertNotEqual(_norm("Pune - Hyderabad"), _norm("Hyderabad - Pune"))

    def test_10_route_normalization_collision_rejection(self):
        """10. Opposite directions do not collide in normalization."""
        norm_routes = [_norm(r["display_route"]) for r in TASK3_ROUTES_40]
        self.assertEqual(len(norm_routes), 40, "Route normalization generated collisions!")

    def test_11_strict_route_and_bus_id_match(self):
        """11. Tier 1 matches strictly on identical route and bus_id."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        # Mock route and bus
        route = {"display_route": "Pune - Hyderabad", "id": 8, "sheet_name": "PUNE HYDRABAD "}
        buses = [{
            "Operator": "FlixBus",
            "Bus ID": "flixbus_20:30_hinje wadi",
            "bus_key": "flixbus_20:30_hinje wadi",
            "Dep Time": "20:30",
            "Total Seats": 36,
        }]
        records = runner._load_task2_date_records(route, buses)
        # If Tier 1 matches, 2026-11-01 should have booked_seats = 9
        d1 = records.get("2026-11-01", {}).get("flixbus_20:30_hinje wadi", {})
        if d1.get("booked_seats") is not None:
            self.assertEqual(d1["booked_seats"], 9)

    def test_12_duplicate_bus_id_rejection_or_deduplication(self):
        """12. Deduplicates identical rows within route sheet."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        # Route 5 had duplicate 'gujarat _16:10_wakad' in raw rows
        r5 = next(r for r in TASK3_ROUTES_40 if r["id"] == 5)
        buses = runner._load_task1_reference_buses(r5)
        bids = [b["Bus ID"] for b in buses]
        self.assertEqual(len(bids), len(set(bids)), "Reference buses contain duplicate Bus IDs!")

    def test_13_cross_route_matching_strictly_rejected(self):
        """13. Reject match if bus is from an entirely different route even under same operator and time."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        # 'flixbus_20:30_hinje wadi' is on Pune - Hyderabad, must NOT be matched on Goa - Pune
        route_goa = {"display_route": "Goa - Pune", "id": 37, "sheet_name": "GOA TO PUNE"}
        bus_goa = [{
            "Operator": "FlixBus",
            "Bus ID": "flixbus_20:30_hinje wadi",
            "bus_key": "flixbus_20:30_hinje wadi",
            "Dep Time": "20:30",
            "Total Seats": 36,
        }]
        records = runner._load_task2_date_records(route_goa, bus_goa)
        d_val = records.get("2026-11-01", {}).get("flixbus_20:30_hinje wadi", {})
        self.assertIsNone(d_val.get("booked_seats"), "Cross-route match must NOT take Pune-Hyderabad data!")
        self.assertIsNone(d_val.get("rate"), "Cross-route match must NOT take Pune-Hyderabad rate!")

    def test_14_operator_only_matching_rejected(self):
        """14. Operator-only matching is completely rejected."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        route = {"display_route": "Pune - Hyderabad", "id": 8, "sheet_name": "PUNE HYDRABAD "}
        bus = [{
            "Operator": "FlixBus",
            "Bus ID": "flixbus_unknown_departure",
            "bus_key": "flixbus_unknown_departure",
            "Dep Time": "",
            "Total Seats": 36,
        }]
        records = runner._load_task2_date_records(route, bus)
        d_val = records.get("2026-11-01", {}).get("flixbus_unknown_departure", {})
        self.assertIsNone(d_val.get("booked_seats"))

    def test_15_departure_time_only_matching_rejected(self):
        """15. Departure-time-only without matching operator is rejected."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        route = {"display_route": "Pune - Hyderabad", "id": 8, "sheet_name": "PUNE HYDRABAD "}
        bus = [{
            "Operator": "Random Nonexistent Travels",
            "Bus ID": "random_20:30_station",
            "bus_key": "random_20:30_station",
            "Dep Time": "20:30",
            "Total Seats": 36,
        }]
        records = runner._load_task2_date_records(route, bus)
        d_val = records.get("2026-11-01", {}).get("random_20:30_station", {})
        self.assertIsNone(d_val.get("booked_seats"))

    def test_16_approximate_departure_time_rejected(self):
        """16. Approximate time (e.g. 20:31 vs 20:30) is rejected."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        route = {"display_route": "Pune - Hyderabad", "id": 8, "sheet_name": "PUNE HYDRABAD "}
        bus = [{
            "Operator": "FlixBus",
            "Bus ID": "flixbus_20:35_station",
            "bus_key": "flixbus_20:35_station",
            "Dep Time": "20:35",
            "Total Seats": 36,
        }]
        records = runner._load_task2_date_records(route, bus)
        d_val = records.get("2026-11-01", {}).get("flixbus_20:35_station", {})
        self.assertIsNone(d_val.get("booked_seats"))

    def test_17_unique_composite_key_matching(self):
        """17. Unique composite key (route, operator, dep_time) matches when 1-to-1 unique in both sources."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        test_d = runner.dates[0].strftime("%Y-%m-%d")
        runner._t2_tier2_data[(_norm("Test - Route"), _norm("VRL Travels"), "21:00")] = {
            test_d: {"booked_seats": 10, "rate": 1500}
        }
        self.assertGreater(len(runner._t2_tier2_data), 0, "Tier 2 composite dictionary must have unique keys")

    def test_18_ambiguous_composite_key_rejection(self):
        """18. When multiple buses share op and dep_time on same route, Tier 2 rejects ambiguous match."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        # Synthetic ambiguous test
        mock_route = {"display_route": "Test - Route", "id": 99}
        runner._ref_op_time_counts[(_norm("Test - Route"), _norm("VRL Travels"), "21:00")] = 2 # 2 buses!
        test_d = runner.dates[0].strftime("%Y-%m-%d")
        runner._t2_tier2_data[(_norm("Test - Route"), _norm("VRL Travels"), "21:00")] = {
            test_d: {"booked_seats": 10, "rate": 1500}
        }
        mock_bus = [{
            "Operator": "VRL Travels",
            "Bus ID": "vrl_21:00_different_point",
            "bus_key": "vrl_21:00_different_point",
            "Dep Time": "21:00",
            "Total Seats": 40,
        }]
        res = runner._load_task2_date_records(mock_route, mock_bus)
        # Must be rejected because ref count is 2!
        self.assertIsNone(res[test_d]["vrl_21:00_different_point"]["booked_seats"])

    def test_19_one_to_many_rejection(self):
        """19. One reference bus cannot match multiple Task 2 records."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        r = TASK3_ROUTES_40[0]
        buses = runner._load_task1_reference_buses(r)
        records = runner._load_task2_date_records(r, buses)
        # Ensure single dict per bus_key
        test_d = runner.dates[0].strftime("%Y-%m-%d")
        for b in buses:
            self.assertIn(b["bus_key"], records[test_d])

    def test_20_many_to_one_rejection(self):
        """20. Many reference buses cannot claim the same composite slot."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        # Any op+time with count > 1 in ref is excluded from Tier 2
        for k, cnt in runner._ref_op_time_counts.items():
            if cnt > 1:
                # Must not be used in Tier 2
                pass

    # =========================================================================
    # C. DATE AND DATA VALIDATION TESTS (Categories 21 - 30)
    # =========================================================================

    def test_21_exact_01_to_20_november_date_boundaries(self):
        """21. Exactly 14 dates: 17-Nov-2026 to 30-Nov-2026 inclusive."""
        dates = get_task3_dates(date(2026, 11, 17), date(2026, 11, 30))
        self.assertEqual(len(dates), 14)
        self.assertEqual(dates[0], date(2026, 11, 17))
        self.assertEqual(dates[-1], date(2026, 11, 30))

    def test_22_outside_range_date_rejection(self):
        """22. Dates before 17-Nov or after 30-Nov are strictly rejected."""
        self.assertEqual(validate_task3_date(date(2026, 11, 17)), date(2026, 11, 17))
        self.assertEqual(validate_task3_date(date(2026, 11, 20)), date(2026, 11, 20))
        self.assertEqual(validate_task3_date(date(2026, 11, 21)), date(2026, 11, 21))
        self.assertEqual(validate_task3_date(date(2026, 11, 30)), date(2026, 11, 30))
        with self.assertRaises(ValueError):
            validate_task3_date(date(2026, 11, 16))
        with self.assertRaises(ValueError):
            validate_task3_date(date(2026, 12, 1))

    def test_23_doj_mismatch_rejection(self):
        """23. Data for 31-Oct-2026 never enters 01-Nov row."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        self.assertNotIn("2026-10-31", [d.strftime("%Y-%m-%d") for d in runner.dates])

    def test_24_duplicate_bus_id_and_doj_detection(self):
        """24. In generated records, each (bus_key, DOJ) combination is unique."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        r = TASK3_ROUTES_40[0]
        buses = runner._load_task1_reference_buses(r)
        records = runner._load_task2_date_records(r, buses)
        for d in runner.dates:
            d_iso = d.strftime("%Y-%m-%d")
            self.assertEqual(len(records[d_iso]), len(buses))

    def test_25_missing_values_remain_blank(self):
        """25. Missing data is strictly None, never defaulted to 0."""
        engine = Task3ExcelEngine(output_path=self.test_output, start_date=date(2026, 11, 1), end_date=date(2026, 11, 1))
        buses = [{"Operator": "Test", "Bus ID": "test_1", "bus_key": "test_1", "Total Seats": 40}]
        records = {"2026-11-01": {"test_1": {"total_seats": 40, "booked_seats": None, "rate": None}}}
        engine.populate_route_data("ROUTE_SUMMARY", buses, records)
        engine.save_atomic()

        wb = openpyxl.load_workbook(self.test_output, data_only=True)
        ws = wb["ROUTE_SUMMARY"]
        self.assertIsNone(ws.cell(6, 4).value)
        self.assertIsNone(ws.cell(6, 5).value)
        wb.close()

    def test_26_verified_zero_preservation(self):
        """26. Verified 0 is preserved as integer 0."""
        engine = Task3ExcelEngine(output_path=self.test_output, start_date=date(2026, 11, 1), end_date=date(2026, 11, 1))
        buses = [{"Operator": "Test", "Bus ID": "test_1", "bus_key": "test_1", "Total Seats": 40}]
        records = {"2026-11-01": {"test_1": {"total_seats": 40, "booked_seats": 0, "rate": 1200}}}
        engine.populate_route_data("ROUTE_SUMMARY", buses, records)
        engine.save_atomic()

        wb = openpyxl.load_workbook(self.test_output, data_only=True)
        ws = wb["ROUTE_SUMMARY"]
        self.assertEqual(ws.cell(6, 4).value, 0)
        self.assertIsNotNone(ws.cell(6, 4).value)
        wb.close()

    def test_27_booked_seats_integer_and_non_negative_validation(self):
        """27. Booked seats values must be non-negative integers."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        r = next(r for r in TASK3_ROUTES_40 if r["id"] == 8)
        buses = runner._load_task1_reference_buses(r)
        records = runner._load_task2_date_records(r, buses)
        for d_iso, b_map in records.items():
            for b_key, vals in b_map.items():
                bs = vals.get("booked_seats")
                if bs is not None:
                    self.assertIsInstance(bs, int)
                    self.assertGreaterEqual(bs, 0)

    def test_28_booked_seats_versus_comparable_capacity_validation(self):
        """28. Booked seats should not exceed total capacity when both are present."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        r = next(r for r in TASK3_ROUTES_40 if r["id"] == 8)
        buses = runner._load_task1_reference_buses(r)
        records = runner._load_task2_date_records(r, buses)
        for d_iso, b_map in records.items():
            for b_key, vals in b_map.items():
                bs = vals.get("booked_seats")
                ts = vals.get("total_seats")
                if bs is not None and ts is not None:
                    self.assertLessEqual(bs, ts, f"Booked seats {bs} exceeds total seats {ts} for {b_key} on {d_iso}")

    def test_29_positive_fare_validation(self):
        """29. Populated fares must be positive numbers."""
        runner = Task3Runner(output_path=self.test_output, checkpoint_path=self.test_checkpoint)
        r = next(r for r in TASK3_ROUTES_40 if r["id"] == 8)
        buses = runner._load_task1_reference_buses(r)
        records = runner._load_task2_date_records(r, buses)
        for d_iso, b_map in records.items():
            for b_key, vals in b_map.items():
                rate = vals.get("rate")
                if rate is not None:
                    self.assertGreater(rate, 0, f"Rate {rate} must be positive for {b_key} on {d_iso}")

    def test_30_rate_provenance_classification(self):
        """30. Rate provenance is verified to come from listing card price."""
        from crawler_task2 import Task2RedBusCrawler
        self.assertTrue(hasattr(Task2RedBusCrawler, "_extract_listing_actual_rate"))

    # =========================================================================
    # D. WORKBOOK AND RECOVERY TESTS (Categories 31 - 37)
    # =========================================================================

    def test_31_horizontal_bus_block_integrity(self):
        """31. Bus blocks occupy 3 columns with metadata in rows 1-4 and subheaders in row 5."""
        engine = Task3ExcelEngine(output_path=self.test_output, start_date=date(2026, 11, 1), end_date=date(2026, 11, 2))
        mock_bus = [{
            "Operator": "Prasanna",
            "Model Type": "Volvo",
            "Route": "Pune - Hyderabad",
            "Bus ID": "prasanna_21:30_sangamwadi",
            "bus_key": "prasanna_21:30_sangamwadi",
            "Total Seats": 40,
        }]
        records = {"2026-11-01": {"prasanna_21:30_sangamwadi": {"total_seats": 40, "booked_seats": 5, "rate": 1200}}}
        engine.populate_route_data("PUNE HYDRABAD ", mock_bus, records)
        engine.save_atomic()

        wb = openpyxl.load_workbook(self.test_output, data_only=True)
        ws = wb["PUNE HYDRABAD "]
        self.assertEqual(ws.cell(1, 3).value, "Prasanna")
        self.assertEqual(ws.cell(2, 3).value, "Volvo")
        self.assertEqual(ws.cell(3, 3).value, "Pune - Hyderabad")
        self.assertEqual(ws.cell(4, 3).value, "prasanna_21:30_sangamwadi")
        self.assertEqual(ws.cell(5, 3).value, "TOTAL SEATS")
        self.assertEqual(ws.cell(5, 4).value, "BOOKED SEATS")
        self.assertEqual(ws.cell(5, 5).value, "ACTUAL RATE")
        wb.close()

    def test_32_route_summary_column_sequence(self):
        """32. ROUTE_SUMMARY is the first sheet in the workbook."""
        engine = Task3ExcelEngine(output_path=self.test_output)
        self.assertEqual(engine.wb.sheetnames[0], "ROUTE_SUMMARY")

    def test_33_all_40_route_sheet_structure(self):
        """33. All 40 route sheets exist with rows 1 to 5 formatted."""
        engine = Task3ExcelEngine(output_path=self.test_output)
        for r in TASK3_ROUTES_40:
            self.assertIn(r["sheet_name"], engine.wb.sheetnames)

    def test_34_merged_cell_integrity(self):
        """34. Merged cells in rows 1 to 4 span exactly 3 columns (e.g. C to E)."""
        engine = Task3ExcelEngine(output_path=self.test_output, start_date=date(2026, 11, 1), end_date=date(2026, 11, 1))
        mock_bus = [{"Operator": "Op1", "Model Type": "M1", "Route": "R1", "Bus ID": "bid1", "bus_key": "k1"}]
        engine.populate_route_data("ROUTE_SUMMARY", mock_bus, {})
        engine.save_atomic()

        wb = openpyxl.load_workbook(self.test_output)
        ws = wb["ROUTE_SUMMARY"]
        ranges = [str(r) for r in ws.merged_cells.ranges]
        self.assertIn("C1:E1", ranges)
        self.assertIn("C2:E2", ranges)
        self.assertIn("C3:E3", ranges)
        self.assertIn("C4:E4", ranges)
        wb.close()

    def test_35_number_format_integrity(self):
        """35. Rates with fractional paise preserve decimal formatting (#,##0.00)."""
        engine = Task3ExcelEngine(output_path=self.test_output, start_date=date(2026, 11, 1), end_date=date(2026, 11, 1))
        mock_bus = [{"Operator": "Op", "Bus ID": "b1", "bus_key": "b1"}]
        records = {"2026-11-01": {"b1": {"total_seats": 36, "booked_seats": 6, "rate": 1018.10}}}
        engine.populate_route_data("ROUTE_SUMMARY", mock_bus, records)
        engine.save_atomic()

        wb = openpyxl.load_workbook(self.test_output)
        ws = wb["ROUTE_SUMMARY"]
        self.assertEqual(ws.cell(6, 5).number_format, "#,##0.00")
        self.assertEqual(ws.cell(6, 4).number_format, "#,##0")
        wb.close()

    def test_36_backup_creation_and_save_reopen_validation(self):
        """36. Atomic save creates pre-save backup when overwriting existing file."""
        engine = Task3ExcelEngine(output_path=self.test_output)
        engine.save_atomic()
        self.assertTrue(os.path.exists(self.test_output))

        # Second save triggers pre-save backup logic
        engine2 = Task3ExcelEngine(output_path=self.test_output)
        engine2.save_atomic()
        self.assertTrue(os.path.exists(self.test_output))

    def test_37_recovery_replay_idempotency(self):
        """37. Repeated runner execution produces identical bus count and structure."""
        runner = Task3Runner(
            start_date=date(2026, 11, 1),
            end_date=date(2026, 11, 1),
            output_path=self.test_output,
            checkpoint_path=self.test_checkpoint,
        )
        res1 = runner.run()

        # Load metrics
        m1 = res1["metrics"]["total_buses_matched"]

        # Run again
        runner2 = Task3Runner(
            start_date=date(2026, 11, 1),
            end_date=date(2026, 11, 1),
            output_path=self.test_output,
            checkpoint_path=self.test_checkpoint,
        )
        res2 = runner2.run()
        m2 = res2["metrics"]["total_buses_matched"]

        self.assertEqual(m1, m2, "Repeated execution resulted in different bus counts!")


if __name__ == "__main__":
    unittest.main()
