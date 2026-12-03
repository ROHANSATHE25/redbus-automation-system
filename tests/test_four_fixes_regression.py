"""
Targeted Regression Validation Suite for the Four RedBus Automation Fixes:
  Fix 1: Exact Rate Calculations (Actual Rate, Average Rate mode, Basic Rate max)
  Fix 2: Task 2 Excel Save Performance & SQLite Transactional Checkpoint Recovery
  Fix 3: Task 2 Default Dates (2026-11-20 to 2026-11-30, 40 routes = 440 combos)
  Fix 4: Regression Validation across all required behaviors
"""

import asyncio
import json
import math
import os
import shutil
import tempfile
import unittest
from datetime import date, datetime
from unittest.mock import AsyncMock, MagicMock, patch

import openpyxl

import config
import config_task1
import config_task2
import config_task3
import control_panel
from crawler_task1 import RedBusTask1Crawler, calculate_average_rate as t1_calc_avg, calculate_mode_fare
from crawler_task2 import Task2RedBusCrawler, calculate_average_rate as t2_calc_avg
from excel_engine_task1 import Task1ExcelEngine
from excel_engine_task2 import Task2ExcelEngine
from excel_utils import verify_no_freeze_panes
from rate_calculator import (
    calculate_average_rate,
    calculate_basic_rate,
    calculate_mode_with_tie_info,
    calculate_seat_layout_rates,
    parse_seat_fare,
    parse_valid_positive_fare,
)
from runner_task2 import Task2Runner
from task2_checkpoint_store import Task2CheckpointStore


class TestFix1ExactRateCalculations(unittest.TestCase):
    """Validates Actual Rate, Average Rate (mode), Basic Rate (max), ties, invalid values, and incomplete layouts."""

    def setUp(self):
        self.t1_crawler = RedBusTask1Crawler(headless=True)
        self.t2_crawler = Task2RedBusCrawler(headless=True)
        self.sample_route = config_task1.ROUTES_40[0]
        self.travel_date = date(2026, 11, 20)

    def test_offline_example_fixture_exact_rates_task1_and_task2(self):
        """
        Offline fixture matching prompt example:
        - Actual Rate: ₹1,943 (from listing card)
        - Average Rate: ₹2,043 (statistical mode of eligible seat fares)
        - Basic Rate: ₹4,900 (maximum of eligible seat fares)
        """
        bus = {
            "travelsName": "Example Express",
            "busType": "Volvo 9600 A/C Sleeper",
            "cardFare": 1943.0,
            "operatorOfferCampaign": {
                "Vld": True,
                "CmpgList": [{"DiscountedPrices": [1943.0, 2043.0]}],
            },
            "fareList": [2043.0, 2500.0, 4900.0],
            "basicFare": 1500.0,  # Must NOT be substituted for Basic Rate
            "baseFare": 1400.0,   # Must NOT be substituted for Basic Rate
            "basePrice": 1600.0,  # Must NOT be substituted for Basic Rate
        }
        sl_data = {
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 1943.0}},
                {"Id": "L2", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "L3", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "L4", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "L5", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "U1", "IsAvailable": True, "fares": {"amount": 2500.0}},
                {"Id": "U2", "IsAvailable": True, "fares": {"amount": 4900.0}},
                {"Id": "U3", "IsAvailable": False, "fares": {"amount": 9999.0}},  # Booked -> excluded
                {"Id": "RB_DOOR", "IsAvailable": False, "fares": {"amount": 500.0}},  # Pseudo -> excluded
            ]
        }

        rec1 = self.t1_crawler._parse_bus_record(bus, sl_data, self.sample_route, self.travel_date)
        rec2 = self.t2_crawler._parse_bus_record(bus, sl_data, self.sample_route, self.travel_date)

        for rec in (rec1, rec2):
            self.assertEqual(rec["Actual Rate"], 1943.0)
            self.assertEqual(rec["Average Rate"], 2043.0)
            self.assertEqual(rec["Basic Rate"], 4900.0)
            self.assertFalse(rec["average_rate_tie"])
            self.assertEqual(rec["average_rate_tied_modes"], [])
            self.assertTrue(rec["seat_layout_complete"])

    def test_actual_rate_extraction_independent_of_seat_fares(self):
        bus_card = {"travelsName": "Card Bus", "cardFare": 1943.0, "fareList": [2100.0, 2400.0]}
        bus_disc = {
            "travelsName": "Disc Bus",
            "fareDetailsBySeatType": {"SLEEPER": [{"discountedPrice": 1850.0, "basePrice": 2200.0}]},
        }
        bus_list = {"travelsName": "List Bus", "fareList": [1750.0, 2100.0]}

        self.assertEqual(self.t1_crawler._extract_listing_actual_rate(bus_card), 1943.0)
        self.assertEqual(self.t1_crawler._extract_listing_actual_rate(bus_disc), 1850.0)
        self.assertEqual(self.t2_crawler._extract_listing_actual_rate(bus_disc), 1850.0)
        self.assertEqual(self.t2_crawler._extract_listing_actual_rate(bus_list), 1750.0)

        # Seat layout fares must never alter Actual Rate
        rec1 = self.t1_crawler._parse_bus_record(bus_card, None, self.sample_route, self.travel_date)
        rec2 = self.t2_crawler._parse_bus_record(bus_list, None, self.sample_route, self.travel_date)
        self.assertEqual(rec1["Actual Rate"], 1943.0)
        self.assertEqual(rec2["Actual Rate"], 1750.0)

    def test_average_rate_is_mode_not_deduplicated_mean(self):
        # Old deduplicated mean of {1943, 2043, 4900} was 2962.0; mode must be 2043.0
        fares = [1943.0, 2043.0, 2043.0, 2043.0, 4900.0]
        self.assertEqual(calculate_average_rate(fares), 2043.0)
        self.assertEqual(t1_calc_avg(fares), 2043.0)
        self.assertEqual(t2_calc_avg(fares), 2043.0)
        self.assertEqual(calculate_mode_fare(fares), 2043.0)

    def test_duplicate_fare_frequencies_and_currency_normalization(self):
        fares = ["₹2,043", 2043, 2043.0, "2043.00", "₹1,943", 4900, 1943]
        info = calculate_mode_with_tie_info(fares)
        self.assertEqual(info["average_rate"], 2043.0)
        self.assertEqual(info["mode_frequency"], 4)
        self.assertFalse(info["is_tie"])
        self.assertEqual(calculate_basic_rate(fares), 4900.0)

    def test_multimodal_tie_deterministic_and_recorded(self):
        # 2043 appears 3 times, 2500 appears 3 times, 4900 appears 1 time -> deterministic lowest (2043.0) + tie recorded
        fares = [2500.0, 2043.0, 4900.0, 2500.0, 2043.0, 2500.0, 2043.0]
        info = calculate_mode_with_tie_info(fares)
        self.assertEqual(info["average_rate"], 2043.0)
        self.assertTrue(info["is_tie"])
        self.assertEqual(info["tied_modes"], [2043.0, 2500.0])
        self.assertEqual(info["mode_frequency"], 3)

        # Verify tie metadata propagates through crawler _parse_bus_record
        sl_data = {
            "seatlist": [
                {"Id": "1", "IsAvailable": True, "fares": {"amount": 2500.0}},
                {"Id": "2", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "3", "IsAvailable": True, "fares": {"amount": 2500.0}},
                {"Id": "4", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "5", "IsAvailable": True, "fares": {"amount": 4900.0}},
            ]
        }
        bus = {"travelsName": "Tie Travels", "cardFare": 1943.0, "fareList": [1943.0]}
        rec1 = self.t1_crawler._parse_bus_record(bus, sl_data, self.sample_route, self.travel_date)
        rec2 = self.t2_crawler._parse_bus_record(bus, sl_data, self.sample_route, self.travel_date)
        for rec in (rec1, rec2):
            self.assertEqual(rec["Average Rate"], 2043.0)
            self.assertEqual(rec["Basic Rate"], 4900.0)
            self.assertTrue(rec["average_rate_tie"])
            self.assertEqual(rec["average_rate_tied_modes"], [2043.0, 2500.0])

    def test_basic_rate_never_uses_base_fare_substitutes(self):
        # Seat only has basicFare/baseFare/basePrice -> must NOT be used as seat fare or Basic Rate
        seat_only_base = {"Id": "S1", "IsAvailable": True, "fares": {"basicFare": 1800.0, "baseFare": 1700.0, "basePrice": 1900.0}}
        self.assertIsNone(parse_seat_fare(seat_only_base))

        bus = {
            "travelsName": "Base Substitution Guard",
            "cardFare": 1943.0,
            "basicFare": 1500.0,
            "baseFare": 1400.0,
            "basePrice": 1600.0,
            "fareList": [1943.0],
        }
        sl_only_base = {"seatlist": [seat_only_base]}
        rec1 = self.t1_crawler._parse_bus_record(bus, sl_only_base, self.sample_route, self.travel_date)
        rec2 = self.t2_crawler._parse_bus_record(bus, sl_only_base, self.sample_route, self.travel_date)
        for rec in (rec1, rec2):
            self.assertEqual(rec["Actual Rate"], 1943.0)
            self.assertIsNone(rec["Average Rate"])
            self.assertIsNone(rec["Basic Rate"])
            self.assertFalse(rec["seat_layout_complete"])

    def test_missing_and_invalid_seat_fares_excluded(self):
        for bad in (None, "", "  ", "N/A", True, False, 0, 0.0, -50.0, float("nan"), float("inf"), float("-inf")):
            self.assertIsNone(parse_valid_positive_fare(bad))

        sl_data = {
            "seatlist": [
                {"Id": "1", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "2", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "3", "IsAvailable": True, "fares": {"amount": 4900.0}},
                {"Id": "4", "IsAvailable": True, "fares": {"amount": 0.0}},
                {"Id": "5", "IsAvailable": True, "fares": {"amount": -200.0}},
                {"Id": "6", "IsAvailable": True, "fares": {"amount": None}},
                {"Id": "7", "IsAvailable": True, "fares": {"amount": "invalid"}},
            ]
        }
        res = calculate_seat_layout_rates(sl_data)
        self.assertEqual(res["average_rate"], 2043.0)
        self.assertEqual(res["basic_rate"], 4900.0)
        self.assertEqual(res["valid_fares_count"], 3)
        self.assertEqual(res["invalid_fare_seats_count"], 4)
        self.assertEqual(res["rate_status"], "VERIFIED_WITH_EXCLUDED_INVALID_FARES")

    def test_incomplete_seat_layouts_suppress_mode_and_max_but_preserve_actual_rate(self):
        bus = {"travelsName": "Incomplete Test", "cardFare": 1943.0, "fareList": [1943.0, 2500.0]}

        incomplete_cases = [
            None,
            {},
            {"seatlist": []},
            {"seatlist": [{"Id": "RB_1", "IsAvailable": False, "fares": {"amount": 1000.0}}]},
            {"incomplete": True, "seatlist": [{"Id": "1", "IsAvailable": True, "fares": {"amount": 2043.0}}]},
            {"isComplete": False, "seatlist": [{"Id": "1", "IsAvailable": True, "fares": {"amount": 2043.0}}]},
            {
                "expected_total_seats": 10,
                "seatlist": [{"Id": "1", "IsAvailable": True, "fares": {"amount": 2043.0}}],
            },
            {
                # Partial unknown availability
                "seatlist": [
                    {"Id": "1", "IsAvailable": True, "fares": {"amount": 2043.0}},
                    {"Id": "2", "fares": {"amount": 4900.0}},
                ]
            },
        ]

        for sl_case in incomplete_cases:
            rec1 = self.t1_crawler._parse_bus_record(bus, sl_case, self.sample_route, self.travel_date)
            rec2 = self.t2_crawler._parse_bus_record(bus, sl_case, self.sample_route, self.travel_date)
            for rec in (rec1, rec2):
                self.assertEqual(rec["Actual Rate"], 1943.0)
                self.assertIsNone(rec["Average Rate"])
                self.assertIsNone(rec["Basic Rate"])
                self.assertFalse(rec["seat_layout_complete"])

        # Explicit sl_error passed to Task 2
        valid_sl = {"seatlist": [{"Id": "1", "IsAvailable": True, "fares": {"amount": 2043.0}}]}
        rec_err = self.t2_crawler._parse_bus_record(
            bus, valid_sl, self.sample_route, self.travel_date, sl_error="Timeout fetching seat layout"
        )
        self.assertEqual(rec_err["Actual Rate"], 1943.0)
        self.assertIsNone(rec_err["Average Rate"])
        self.assertIsNone(rec_err["Basic Rate"])
        self.assertFalse(rec_err["seat_layout_complete"])


class TestFix2Task2SavePerformanceAndRecovery(unittest.TestCase):
    """Validates SQLite durable checkpoint persistence, single coordinated Excel save, and formatting preservation."""

    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="test_fix2_")
        self.out_xlsx = os.path.join(self.tmp_dir, "test_task2_output.xlsx")
        self.db_path = os.path.join(self.tmp_dir, "test_task2_checkpoint.db")
        self.json_chk = os.path.join(self.tmp_dir, "test_task2_checkpoint.json")

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_default_batch_save_interval_disables_mid_run_full_saves(self):
        runner = Task2Runner(
            start_date=date(2026, 11, 20),
            end_date=date(2026, 11, 22),
            output_desktop_file=self.out_xlsx,
            checkpoint_db_path=self.db_path,
        )
        self.assertEqual(runner.batch_save_interval, 0)

    def test_sqlite_checkpoint_roundtrip_and_crash_resume_single_excel_save(self):
        """
        Simulates a 1-route, 5-date run where:
        - Run 1 persists 3 dates to SQLite then aborts before Excel save (simulated crash).
        - Run 2 resumes from SQLite: skips the 3 already-committed dates (never re-crawls them),
          replays the 3 uncommitted items into Excel, crawls only the remaining 2 dates,
          and executes ONE coordinated atomic Excel save at the end.
        """
        route0 = config_task1.ROUTES_40[0]
        dates_5 = [date(2026, 11, 20 + i) for i in range(5)]

        ref_bus = [{
            "Operator": "VRL Travels",
            "Booking Time": datetime(2026, 11, 20, 0, 0),
            "Route": route0["display_route"],
            "Dep Point": "Swargate",
            "Dep Time": datetime(2026, 11, 20, 21, 0),
            "Arr Point": "Lakdikapul",
            "Arr Time": datetime(2026, 11, 21, 7, 0),
            "Total Seats": 36,
            "Booked Seats": 10,
            "Actual Rate": 1943.0,
            "Bus ID": "",
        }]

        def make_fetch_res(d: date):
            return {
                "status": "SUCCESS",
                "buses_reported": 1,
                "buses_collected": 1,
                "verified_seat_layouts": 1,
                "blank_cells": 0,
                "redbus_doj": d.strftime("%d-%b-%Y"),
                "listings": [{
                    "Operator": "VRL Travels",
                    "Booking Time": datetime(d.year, d.month, d.day),
                    "Route": route0["display_route"],
                    "State": route0["state"],
                    "Km": route0["km"],
                    "Model Type": "Volvo 9600",
                    "Total Seats": 36,
                    "Booked Seats": 12 + (d.day - 20),
                    "Date Rate": 1943.0,
                    "Average Rate": 2043.0,
                    "Basic Rate": 4900.0,
                    "Actual Rate": 1943.0,
                    "Dep Point": "Swargate",
                    "Dep Time": datetime(d.year, d.month, d.day, 21, 0),
                    "Arr point": "Lakdikapul",
                    "Arr Time": datetime(d.year, d.month, d.day, 7, 0),
                    "Has Seat Layout": True,
                    "unknown_seats": 0,
                    "sl_error": None,
                    "rate_error": None,
                    "basic_rate_status": "VERIFIED_COMPLETE_LAYOUT",
                    "bp_times": {"21:00"},
                    "bp_list": [("Swargate", "21:00")],
                }],
            }

        # --- Simulate Run 1: Persist first 3 dates directly to SQLite (uncommitted to Excel) ---
        store = Task2CheckpointStore(self.db_path)
        for d in dates_5[:3]:
            d_iso = d.strftime("%Y-%m-%d")
            fr = make_fetch_res(d)
            ok = store.persist_work_item(
                combo_key=f"{route0['id']}_{d_iso}",
                route_id=route0["id"],
                route_name=route0["display_route"],
                travel_date=d_iso,
                status="SUCCESS",
                listings=fr["listings"],
                audit_entry={
                    "task_name": "Task 2 - Booked/Rate",
                    "route_id": route0["id"],
                    "route_name": route0["display_route"],
                    "origin": route0["from_city"],
                    "destination": route0["to_city"],
                    "requested_date": d_iso,
                    "redbus_doj": fr["redbus_doj"],
                    "status": "SUCCESS",
                    "buses_reported": 1,
                    "buses_collected": 1,
                    "buses_written": 1,
                    "new_rows_added": 0,
                    "existing_rows_updated": 1,
                    "verified_seat_layouts": 1,
                    "blank_cells": 0,
                    "error_details": "",
                    "timestamp": "2026-11-20 12:00:00",
                },
                attempts=1,
                is_completed=True,
            )
            self.assertTrue(ok)

        self.assertEqual(len(store.get_uncommitted_excel_items(dates_5[0], dates_5[-1])), 3)

        # --- Run 2: Resume via Task2Runner ---
        runner = Task2Runner(
            start_date=dates_5[0],
            end_date=dates_5[-1],
            output_desktop_file=self.out_xlsx,
            checkpoint_db_path=self.db_path,
        )
        runner.checkpoint_file = self.json_chk
        runner.crawler.start = AsyncMock()
        runner.crawler.close = AsyncMock()
        runner.crawler.prepare_route = AsyncMock(return_value=True)
        runner.crawler.is_healthy = MagicMock(return_value=True)

        crawled_dates = []

        async def fake_fetch(route, d, **kwargs):
            crawled_dates.append(d)
            return make_fetch_res(d)

        runner.crawler.fetch_route_date = AsyncMock(side_effect=fake_fetch)
        runner._ensure_task1_reference_data = AsyncMock(return_value=ref_bus)

        with patch("runner_task2.ROUTES_40", [route0]):
            res = asyncio.run(runner.run())

        # Only the 2 remaining dates should have been crawled (first 3 skipped!)
        self.assertEqual(crawled_dates, dates_5[3:])
        self.assertEqual(res["completed_combos"], 5)
        # Exactly ONE coordinated atomic Excel save for the entire run!
        self.assertEqual(runner.excel_engine.save_count, 1)
        # All 5 items in SQLite are now marked excel_committed = 1
        self.assertEqual(len(store.get_uncommitted_excel_items(dates_5[0], dates_5[-1])), 0)

        # Verify Excel file integrity, freeze panes removed, and all 5 dates populated
        self.assertTrue(os.path.exists(self.out_xlsx))
        self.assertTrue(verify_no_freeze_panes(self.out_xlsx))

        wb = openpyxl.load_workbook(self.out_xlsx, data_only=False)
        self.assertIn("TASK2_BOOKED_RATE", wb.sheetnames)
        self.assertIn("PROCESSING_STATUS", wb.sheetnames)
        self.assertIn(route0["sheet_name"], wb.sheetnames)

        # Verify route sheet headings Average Rate (col 10) and Basic Rate (col 11) preserved
        ws_route = wb[route0["sheet_name"]]
        self.assertEqual(" ".join(str(ws_route.cell(1, 10).value or "").split()), "Average Rate")
        self.assertEqual(" ".join(str(ws_route.cell(1, 11).value or "").split()), "Basic Rate")

        # Verify TASK2_BOOKED_RATE has all 5 dates' BOOKED and RATE values written
        ws_t2 = wb["TASK2_BOOKED_RATE"]
        non_empty_rate_cells = 0
        for c in range(4, ws_t2.max_column + 1):
            sub_hdr = str(ws_t2.cell(2, c).value or "").strip().upper()
            if sub_hdr == "RATE" and ws_t2.cell(3, c).value == 1943.0:
                non_empty_rate_cells += 1
        self.assertEqual(non_empty_rate_cells, 5)
        wb.close()

    def test_excel_atomic_save_preserves_previous_workbook_on_failure_and_formatting(self):
        engine = Task2ExcelEngine(
            self.out_xlsx,
            start_date=date(2026, 11, 20),
            end_date=date(2026, 11, 22),
        )
        self.assertTrue(engine.save_atomic())
        self.assertEqual(engine.save_count, 1)
        with open(self.out_xlsx, "rb") as f:
            original_bytes = f.read()

        # Simulate permanent OS failure during os.replace -> previous workbook must remain bit-for-bit intact
        perm_err = PermissionError(13, "Access denied")
        perm_err.winerror = 5
        with patch("os.replace", side_effect=perm_err), patch.object(
            Task2ExcelEngine, "_is_transient_windows_lock", return_value=False
        ):
            ok = engine.save_atomic()
            self.assertFalse(ok)

        with open(self.out_xlsx, "rb") as f:
            after_bytes = f.read()
        self.assertEqual(original_bytes, after_bytes)

        # Verify formatting & formulas preserved on Task 1 route sheet headers
        wb = openpyxl.load_workbook(self.out_xlsx, data_only=False)
        self.assertIn("ONWARD", wb.sheetnames)
        self.assertIn("RETURN", wb.sheetnames)
        self.assertIn("TASK2_BOOKED_RATE", wb.sheetnames)
        self.assertIn("PROCESSING_STATUS", wb.sheetnames)
        ws_t2 = wb["TASK2_BOOKED_RATE"]
        self.assertEqual(ws_t2.cell(1, 1).font.bold, True)
        self.assertEqual(ws_t2.cell(1, 1).fill.fill_type, "solid")
        wb.close()


class TestFix3Task2DefaultDatesAnd40Routes(unittest.TestCase):
    """Validates Task 2 default dates (2026-11-20 to 2026-11-30), 40 routes, 440 combos, and Task 1/3 preservation."""

    def test_task2_default_date_range_and_440_combinations(self):
        self.assertEqual(config_task2.TASK2_DEFAULT_START, date(2026, 11, 20))
        self.assertEqual(config_task2.TASK2_HARD_END_DATE, date(2026, 11, 30))
        self.assertEqual(config_task2.START_DATE, date(2026, 11, 20))
        self.assertEqual(config_task2.END_DATE, date(2026, 11, 30))

        dates = config_task2.get_required_dates()
        self.assertEqual(len(dates), 11)
        self.assertEqual(dates[0], date(2026, 11, 20))
        self.assertEqual(dates[-1], date(2026, 11, 30))

        # Configurable sub-range still works
        sub_dates = config_task2.get_required_dates(date(2026, 11, 22), date(2026, 11, 25))
        self.assertEqual(len(sub_dates), 4)
        self.assertEqual(sub_dates[0], date(2026, 11, 22))
        self.assertEqual(sub_dates[-1], date(2026, 11, 25))

        # 40 routes x 11 dates = 440 combinations
        self.assertEqual(len(config_task2.TASK2_ROUTES_40), 40)
        self.assertEqual(len(config_task2.TASK2_ROUTES_40) * len(dates), 440)

    def test_all_40_routes_configuration_integrity(self):
        routes = config_task2.TASK2_ROUTES_40
        self.assertEqual(len(routes), 40)
        ids = [r["id"] for r in routes]
        self.assertEqual(sorted(ids), list(range(1, 41)))

        onward = [r for r in routes if r["direction"] == "ONWARD"]
        ret = [r for r in routes if r["direction"] == "RETURN"]
        self.assertEqual(len(onward), 20)
        self.assertEqual(len(ret), 20)

        sheet_names = set()
        for r in routes:
            for req_key in ("id", "direction", "from_city", "to_city", "display_route", "sheet_name", "state", "km"):
                self.assertIn(req_key, r)
                self.assertTrue(r[req_key], f"Empty {req_key} for route {r['id']}")
            sheet_names.add(r["sheet_name"])
        self.assertEqual(len(sheet_names), 40)

    def test_control_panel_defaults_and_task1_task3_preserved(self):
        cfg = control_panel.load_panel_config()
        self.assertEqual(cfg["task2_start_date"], "2026-11-20")
        self.assertEqual(cfg["task2_end_date"], "2026-11-30")
        self.assertEqual(len(cfg["selected_route_ids"]), 40)

        # Task 1 and Task 3 historical dates remain untouched
        self.assertEqual(config.START_DATE, date(2026, 11, 17))
        self.assertEqual(config.TASK1_DEFAULT_DATE, date(2026, 11, 17))
        self.assertEqual(config_task1.TARGET_DATE, date(2026, 11, 17))
        self.assertEqual(config_task3.DEFAULT_START_DATE, date(2026, 11, 17))
        self.assertEqual(config_task3.TASK3_HARD_END_DATE, date(2026, 11, 30))


if __name__ == "__main__":
    unittest.main(verbosity=2)
