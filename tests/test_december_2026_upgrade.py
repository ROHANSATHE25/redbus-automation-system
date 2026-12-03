"""
Comprehensive Regression Test Suite for December 2026 Production Upgrade.
Covers all Part 10 mandatory regression scenarios:
- December date resolution (30 Nov, 1 Dec, 2 Dec, 15 Dec, 16 Dec expired, 30 Dec, midnight rollover)
- Frozen run dates, restart persistence, crash recovery, stale/historical checkpoint rejection
- Exact Actual Rate (discounted & non-discounted), MODE Average Rate, Original/Base MAX Basic Rate
- Duplicate seat record removal vs repeated legitimate fares across distinct seats, MODE ties
- Incomplete seat layouts, missing original/base fares, cross-bus & cross-date contamination
- Task 1 and Task 2 Single Source of Truth snapshot consistency
- NEW ROUTE.xlsx permanent template formatting, exact 21 headers, December BOOKED/RATE pairs
- Task 3 compatibility, rate-freeze integrity, and Control Panel dynamic date loading
"""

import asyncio
import os
import shutil
import sys
import tempfile
import unittest
from datetime import date, datetime, timedelta

import openpyxl

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

from config import IST_TZ, ROUTES_40, resolve_date_config, validate_date
from config_task2 import (
    TASK2_HARD_END_DATE,
    get_required_dates as t2_get_required_dates,
    is_task2_window_expired,
)
from config_task3 import get_task3_dates, validate_task3_date
from control_panel import load_panel_config
from crawler_task1 import RedBusTask1Crawler
from crawler_task2 import Task2RedBusCrawler
from excel_engine_task1 import Task1ExcelEngine
from excel_engine_task2 import Task2ExcelEngine
from excel_engine_task3 import Task3ExcelEngine
from excel_utils import NEW_ROUTE_HEADERS
from paths import TEMPLATE_WORKBOOK
from rate_calculator import (
    calculate_booked_and_total_seats,
    calculate_seat_layout_rates,
    extract_listing_actual_rate,
)
from redbus_store import RedBusDataStore
from runner_task1 import Task1Runner
from runner_task2 import Task2Runner
from task1_checkpoint_store import Task1CheckpointStore
from task2_checkpoint_store import Task2CheckpointStore
from validation_pipeline import validate_task1_record, verify_rate_freeze_manifest


class TestDecember2026DateEngine(unittest.TestCase):
    def _ist(self, y, m, d, hh=10, mm=0, ss=0):
        return datetime(y, m, d, hh, mm, ss, tzinfo=IST_TZ)

    def test_01_nov30_and_dec01_resolution(self):
        for dt in (self._ist(2026, 11, 30), self._ist(2026, 12, 1)):
            res = resolve_date_config(now_override=dt)
            self.assertEqual(res.task1_available_dates[0], date(2026, 12, 1))
            self.assertEqual(res.task1_available_dates[-1], date(2026, 12, 30))
            self.assertEqual(len(res.task1_available_dates), 30)
            self.assertEqual(res.task1_default_date, date(2026, 12, 1))
            self.assertFalse(res.task2_window_expired)
            self.assertEqual(res.task2_active_dates[0], date(2026, 12, 1))
            self.assertEqual(res.task2_active_dates[-1], date(2026, 12, 15))
            self.assertEqual(len(res.task2_active_dates), 15)

    def test_02_dec02_and_dec10_resolution(self):
        r2 = resolve_date_config(now_override=self._ist(2026, 12, 2))
        self.assertEqual(r2.task1_available_dates[0], date(2026, 12, 2))
        self.assertEqual(r2.task1_available_dates[-1], date(2026, 12, 30))
        self.assertEqual(r2.task1_default_date, date(2026, 12, 2))
        self.assertEqual(r2.task2_active_dates[0], date(2026, 12, 2))
        self.assertEqual(r2.task2_active_dates[-1], date(2026, 12, 15))

        r10 = resolve_date_config(now_override=self._ist(2026, 12, 10))
        self.assertEqual(r10.task1_available_dates[0], date(2026, 12, 10))
        self.assertEqual(r10.task2_active_dates[0], date(2026, 12, 10))
        self.assertEqual(r10.task2_active_dates[-1], date(2026, 12, 15))

    def test_03_dec15_boundary_and_dec16_expired_task2(self):
        r15 = resolve_date_config(now_override=self._ist(2026, 12, 15))
        self.assertFalse(r15.task2_window_expired)
        self.assertEqual(r15.task2_active_dates, (date(2026, 12, 15),))
        self.assertEqual(r15.task1_available_dates[0], date(2026, 12, 15))

        r16 = resolve_date_config(now_override=self._ist(2026, 12, 16))
        self.assertTrue(r16.task2_window_expired)
        self.assertEqual(r16.task2_active_dates, ())
        self.assertIsNone(r16.task2_effective_start_date)
        self.assertEqual(r16.task1_available_dates[0], date(2026, 12, 16))
        self.assertEqual(r16.task1_available_dates[-1], date(2026, 12, 30))
        self.assertTrue(is_task2_window_expired(now_override=self._ist(2026, 12, 16)))
        self.assertEqual(t2_get_required_dates(now_override=self._ist(2026, 12, 16)), [])

    def test_04_dec30_task1_boundary_and_midnight_rollover(self):
        r30 = resolve_date_config(now_override=self._ist(2026, 12, 30))
        self.assertEqual(r30.task1_available_dates, (date(2026, 12, 30),))
        self.assertTrue(r30.task2_window_expired)

        # Midnight rollover: 23:59:59 on 1 Dec -> 00:00:01 on 2 Dec
        before_mid = resolve_date_config(now_override=self._ist(2026, 12, 1, 23, 59, 59))
        after_mid = resolve_date_config(now_override=self._ist(2026, 12, 2, 0, 0, 1))
        self.assertEqual(before_mid.collection_date, date(2026, 12, 1))
        self.assertEqual(after_mid.collection_date, date(2026, 12, 2))
        self.assertEqual(before_mid.task2_effective_start_date, date(2026, 12, 1))
        self.assertEqual(after_mid.task2_effective_start_date, date(2026, 12, 2))

        # Frozen dataclass immutability during an active run
        with self.assertRaises(Exception):
            before_mid.collection_date = date(2026, 12, 5)  # type: ignore

    def test_05_rejects_obsolete_november_dates(self):
        with self.assertRaises(ValueError):
            validate_date(date(2026, 11, 25))
        with self.assertRaises(ValueError):
            validate_date(date(2026, 12, 31))


class TestExactRatesAndQualityGates(unittest.TestCase):
    def setUp(self):
        self.t1 = RedBusTask1Crawler(headless=True)
        self.t2 = Task2RedBusCrawler(headless=True)
        self.route = ROUTES_40[1]  # Pune - Indore
        self.tdate = date(2026, 12, 1)

    def test_06_prompt_illustrative_example_actual_mode_basic(self):
        # Actual: 1943 (original listing 2500 crossed out)
        # Current seat fares: 1943, 2043, 2043, 2043, 2500, 3000 -> MODE = 2043 (mean = 2255.33)
        # Original/base seat fares: 2500, 3000, 3500, 4000, 4500, 4900 -> MAX = 4900
        bus = {
            "travelsName": "Benchmark Travels",
            "operatorId": 101,
            "serviceId": 9991,
            "departureTime": "2026-12-01 21:00:00",
            "arrivalTime": "2026-12-02 07:00:00",
            "doj": "2026-12-01",
            "operatorOfferCampaign": {
                "Vld": True,
                "CmpgList": [{"OriginalPrices": [2500.0], "DiscountedPrices": [1943.0]}],
            },
            "fareList": [2500.0, 3000.0],
        }
        sl_data = {
            "DateOfJourney": "2026-12-01",
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"DP": 1943, "OP": 2500}},
                {"Id": "L2", "IsAvailable": True, "fares": {"DP": 2043, "OP": 3000}},
                {"Id": "L3", "IsAvailable": True, "fares": {"DP": 2043, "OP": 3500}},
                {"Id": "L4", "IsAvailable": True, "fares": {"DP": 2043, "OP": 4000}},
                {"Id": "U1", "IsAvailable": True, "fares": {"DP": 2500, "OP": 4500}},
                {"Id": "U2", "IsAvailable": True, "fares": {"DP": 3000, "OP": 4900}},
                {"Id": "U3", "IsAvailable": False, "fares": {"DP": 1800, "OP": 2200}},
            ],
        }

        rec_t1 = self.t1._parse_bus_record(bus, sl_data, self.route, self.tdate)
        rec_t2 = self.t2._parse_bus_record(bus, sl_data, self.route, self.tdate)

        self.assertEqual(rec_t1["Actual Rate"], 1943.0)
        self.assertEqual(rec_t1["Average Rate"], 2043.0)
        self.assertEqual(rec_t1["Basic Rate"], 4900.0)
        self.assertEqual(rec_t1["Booked Seats"], 1)
        self.assertEqual(rec_t1["Total Seats"], 7)

        # Exact Task 1 == Task 2 parity
        self.assertEqual(rec_t1["Actual Rate"], rec_t2["Actual Rate"])
        self.assertEqual(rec_t1["Booked Seats"], rec_t2["Booked Seats"])
        self.assertEqual(rec_t1["Average Rate"], rec_t2["Average Rate"])
        self.assertEqual(rec_t1["Basic Rate"], rec_t2["Basic Rate"])

        # Independent quality gate validation passes
        ok, reasons = validate_task1_record(rec_t1, bus, sl_data, self.route["id"], self.tdate, "SNAP_TEST")
        self.assertTrue(ok, f"Unexpected validation failures: {reasons}")

    def test_07_duplicate_seat_records_removed_but_repeated_fares_counted(self):
        sl_data = {
            "seatlist": [
                # Duplicate seat record for L1 (must be deduplicated so 1500 is counted ONCE, not 3x!)
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 1500, "basicFare": 1500}},
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 1500, "basicFare": 1500}},
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 1500, "basicFare": 1500}},
                # Two distinct seats L2, L3 legitimately priced at 2000 (must be counted 2x!)
                {"Id": "L2", "IsAvailable": True, "fares": {"amount": 2000, "basicFare": 2000}},
                {"Id": "L3", "IsAvailable": True, "fares": {"amount": 2000, "basicFare": 2200}},
                # Duplicate booked seat record B1 (must count as 1 booked seat, not 2!)
                {"Id": "B1", "IsAvailable": False, "fares": {"amount": 1500, "basicFare": 1500}},
                {"Id": "B1", "IsAvailable": False, "fares": {"amount": 1500, "basicFare": 1500}},
                # Pseudo-seat excluded
                {"Id": "RB_AISLE", "IsAvailable": False, "fares": {"amount": 9999}},
            ]
        }
        res = calculate_seat_layout_rates(sl_data)
        booked, total = calculate_booked_and_total_seats(sl_data)
        self.assertEqual(total, 4)
        self.assertEqual(booked, 1)
        self.assertEqual(res["average_rate"], 2000.0)
        self.assertEqual(res["basic_rate"], 2200.0)

    def test_08_mode_tie_incomplete_layout_and_missing_base_fare(self):
        # MODE tie: 1200 (2x) and 1500 (2x) -> lowest fare 1200 selected deterministically
        sl_tie = {
            "seatlist": [
                {"Id": "S1", "IsAvailable": True, "fares": {"amount": 1500, "basicFare": 1500}},
                {"Id": "S2", "IsAvailable": True, "fares": {"amount": 1500, "basicFare": 1500}},
                {"Id": "S3", "IsAvailable": True, "fares": {"amount": 1200, "basicFare": 1200}},
                {"Id": "S4", "IsAvailable": True, "fares": {"amount": 1200, "basicFare": 1200}},
            ]
        }
        r_tie = calculate_seat_layout_rates(sl_tie)
        self.assertEqual(r_tie["average_rate"], 1200.0)
        self.assertTrue(r_tie["average_rate_tie"])
        self.assertEqual(r_tie["average_rate_tied_modes"], [1200.0, 1500.0])

        # Incomplete seat layout -> None for both Average and Basic
        r_inc = calculate_seat_layout_rates({"incomplete": True, "seatlist": sl_tie["seatlist"]})
        self.assertFalse(r_inc["seat_layout_complete"])
        self.assertIsNone(r_inc["average_rate"])
        self.assertIsNone(r_inc["basic_rate"])

        # Discounted seat missing original/base fare -> Basic Rate MUST be None (unverified), NOT discounted fare!
        sl_no_base = {
            "seatlist": [
                {"Id": "D1", "IsAvailable": True, "fares": {"DP": 1400}},
                {"Id": "D2", "IsAvailable": True, "fares": {"DP": 1400}},
            ]
        }
        r_nb = calculate_seat_layout_rates(sl_no_base)
        self.assertEqual(r_nb["average_rate"], 1400.0)
        self.assertIsNone(r_nb["basic_rate"])
        self.assertEqual(r_nb["basic_rate_status"], "UNVERIFIED_MISSING_BASE_FARE")

    def test_09_cross_bus_and_cross_date_contamination_caught(self):
        raw_bus = {"operatorId": 55, "serviceId": 777, "cardFare": 1800.0}
        bad_record = {
            "Operator": "Contaminated Travels",
            "Booking Time": datetime(2026, 12, 2),  # wrong date!
            "Actual Rate": 1800.0,
            "Average Rate": None,
            "Basic Rate": None,
            "route_id": 99,  # wrong route!
            "operator_id": 66,  # wrong bus!
            "service_id": 888,
            "actual_doj": "2026-12-02",
            "doj_mismatch": True,
            "seat_layout_complete": False,
        }
        ok, reasons = validate_task1_record(bad_record, raw_bus, None, 2, date(2026, 12, 1), "TEST_CONTAM")
        self.assertFalse(ok)
        joined = " ".join(reasons)
        self.assertIn("ROUTE_MISMATCH", joined)
        self.assertIn("CROSS_DATE_CONTAMINATION", joined)
        self.assertIn("CROSS_BUS_CONTAMINATION", joined)

    def test_10_rate_freeze_manifest_intact(self):
        ok, errs = verify_rate_freeze_manifest(PROJECT_DIR)
        self.assertTrue(ok, f"Rate freeze manifest mismatch: {errs}")


class TestCheckpointsSyncTemplateAndTask3(unittest.TestCase):
    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="redbus_dec2026_test_")

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_11_fresh_daily_collection_rejects_yesterday_checkpoint(self):
        db_path = os.path.join(self.tmp_dir, "t1_cp.db")
        store = Task1CheckpointStore(db_path)
        travel_d = date(2026, 12, 1)

        # Persist yesterday's (30 Nov) collection for travel_date 1 Dec
        store.persist_route(
            route_id=2,
            route_name="Pune - Indore",
            target_date=travel_d,
            status="SUCCESS",
            listings=[{"Operator": "Old Bus", "Actual Rate": 1500.0}],
            audit_entry={"route_name": "Pune - Indore", "status": "SUCCESS"},
            collection_date=date(2026, 11, 30),
            snapshot_id="SNAP_NOV30",
        )

        # Same-day (30 Nov) crash recovery finds the route
        same_day = store.load_routes_for_date(travel_d, collection_date=date(2026, 11, 30))
        self.assertEqual(len(same_day), 1)

        # Next day (1 Dec) fresh run MUST NOT reuse yesterday's checkpoint!
        next_day = store.load_routes_for_date(travel_d, collection_date=date(2026, 12, 1))
        self.assertEqual(len(next_day), 0)

        # Task 2 checkpoint also enforces collection_date isolation
        t2_db = os.path.join(self.tmp_dir, "t2_cp.db")
        t2_store = Task2CheckpointStore(t2_db)
        t2_store.persist_work_item(
            combo_key="2_2026-12-01",
            route_id=2,
            route_name="Pune - Indore",
            travel_date="2026-12-01",
            status="SUCCESS",
            listings=[],
            audit_entry={"route_id": 2, "requested_date": "2026-12-01", "status": "SUCCESS"},
            attempts=1,
            is_completed=True,
            collection_date=date(2026, 11, 30),
            snapshot_id="SNAP_NOV30",
        )
        self.assertEqual(len(t2_store.load_items_in_range(date(2026, 12, 1), date(2026, 12, 15), collection_date=date(2026, 11, 30))), 1)
        self.assertEqual(len(t2_store.load_items_in_range(date(2026, 12, 1), date(2026, 12, 15), collection_date=date(2026, 12, 1))), 0)

    def test_12_new_route_template_excel_formatting_and_sync(self):
        self.assertTrue(TEMPLATE_WORKBOOK.is_file(), "NEW ROUTE.xlsx must exist in project root")
        out_xlsx = os.path.join(self.tmp_dir, "Master_Bus_Route_Analysis_01Dec2026.xlsx")
        active_dates = [date(2026, 12, d) for d in range(1, 16)]

        engine = Task1ExcelEngine(
            master_path="",
            output_path=out_xlsx,
            project_master_path=None,
            active_task2_dates=active_dates,
        )
        sample_bus = {
            "Operator": "VRL Travels",
            "Booking Time": datetime(2026, 12, 1),
            "Route": "Pune - Indore",
            "State": "Madhya Pradesh",
            "Km": 599,
            "Model Type": "Volvo",
            "Booked Seats": 12,
            "Total Seats": 36,
            "Average Rate": 2043.0,
            "Basic Rate": 4900.0,
            "Actual Rate": 1943.0,
            "Dep Point": "Wakad",
            "Dep Time": datetime(2026, 12, 1, 21, 0),
            "Arr Point": "Vijay Nagar",
            "Arr Time": datetime(2026, 12, 2, 7, 30),
            "Washroom": "No",
            "Bus Routes": "Pune > Indore",
            "actual_doj": "2026-12-01",
            "doj_mismatch": False,
        }
        engine.update_route_listings("PUNE TO INDORE", [sample_bus], date(2026, 12, 1))
        engine.finalize([], target_date=date(2026, 12, 1))

        wb = openpyxl.load_workbook(out_xlsx, data_only=False)
        # All 40 approved routes must exist
        for r in ROUTES_40:
            self.assertIn(r["sheet_name"], wb.sheetnames)

        ws = wb["PUNE TO INDORE"]
        # Exact 21 headers
        headers = [ws.cell(1, c).value for c in range(1, 22)]
        self.assertEqual(headers, NEW_ROUTE_HEADERS)

        # Active December date pairs from Col V (22) -> 15 dates (cols 22..51), NO Oct/Nov expired dates
        self.assertEqual(ws.cell(1, 22).value, datetime(2026, 12, 1, 0, 0))
        self.assertEqual(ws.cell(2, 22).value, "BOOKED")
        self.assertEqual(ws.cell(2, 23).value, "RATE")
        self.assertEqual(ws.cell(1, 50).value, datetime(2026, 12, 15, 0, 0))
        self.assertEqual(ws.cell(2, 50).value, "BOOKED")
        self.assertEqual(ws.cell(2, 51).value, "RATE")
        self.assertIsNone(ws.cell(1, 52).value)

        # Verify Row 3 data + approved formulas (with safe blank/div-zero guards) + matching date pair BOOKED/RATE
        self.assertEqual(ws.cell(3, 1).value, "VRL Travels")
        self.assertEqual(ws.cell(3, 7).value, 12)
        self.assertEqual(ws.cell(3, 9).value, '=IF(OR(ISBLANK(G3),ISBLANK(H3),H3=0),"",G3/H3*100)')
        self.assertEqual(ws.cell(3, 10).value, 2043.0)
        self.assertEqual(ws.cell(3, 11).value, 4900.0)
        self.assertEqual(ws.cell(3, 12).value, '=IF(OR(ISBLANK(K3),ISBLANK(J3),K3=0),"",(K3-J3)/K3*100)')
        self.assertEqual(ws.cell(3, 13).value, 1943.0)
        self.assertEqual(ws.cell(3, 14).value, '=IF(OR(ISBLANK(K3),ISBLANK(M3),K3=0),"",(K3-M3)/K3*100)')
        self.assertEqual(ws.cell(3, 19).value, '=IF(OR(ISBLANK(P3),ISBLANK(R3)),"",MOD(R3-P3,24))')
        self.assertEqual(ws.cell(3, 22).value, 12)     # 1 Dec BOOKED == Booked Seats
        self.assertEqual(ws.cell(3, 23).value, 1943.0)  # 1 Dec RATE == Actual Rate
        wb.close()

    def test_13_task1_task2_snapshot_sync_and_task3_compatibility(self):
        store_db = os.path.join(self.tmp_dir, "store.db")
        store = RedBusDataStore(store_db)
        dec1 = date(2026, 12, 1)
        snap_ts = "2026-12-01 09:00:00"
        listings = [
            {
                "Operator": "VRL Travels",
                "Dep Point": "Wakad",
                "Dep Time": datetime(2026, 12, 1, 21, 0),
                "Total Seats": 36,
                "Booked Seats": 14,
                "Actual Rate": 1943.0,
                "Average Rate": 2043.0,
                "Basic Rate": 4900.0,
            }
        ]
        store.upsert_observations_and_job(
            task_scope="TASK1",
            route_id=2,
            travel_date=dec1,
            listings=listings,
            status="SUCCESS",
            source_provenance="task1_live:SNAP_DEC01",
            buses_reported=1,
            seat_layouts_verified=1,
            pagination_complete=True,
            fetched_at=snap_ts,
        )
        obs = store.get_observations_for_route_date(2, dec1)
        self.assertEqual(len(obs), 1)
        self.assertEqual(obs[0]["Actual Rate"], 1943.0)
        self.assertEqual(obs[0]["Booked Seats"], 14)

        # Replacement Task 3 compatibility with December 2026 dates (exact 40 route sheets)
        t3_dates = get_task3_dates(date(2026, 12, 1), date(2026, 12, 15))
        self.assertEqual(len(t3_dates), 15)
        self.assertEqual(validate_task3_date(date(2026, 12, 15)), date(2026, 12, 15))
        t3_out = os.path.join(self.tmp_dir, "TASK3_01_TO_15_DEC_2026.xlsx")
        t3_eng = Task3ExcelEngine(output_path=t3_out, start_date=date(2026, 12, 1), end_date=date(2026, 12, 15))
        bstats = t3_eng.build_workbook({})
        self.assertEqual(bstats["total_sheets"], 40)
        self.assertIn("Pune-Indore", t3_eng.wb.sheetnames)
        self.assertIn("Indore-Pune", t3_eng.wb.sheetnames)

        # Control panel dynamic config loads December dates cleanly
        cfg = load_panel_config()
        self.assertEqual(len(cfg["selected_route_ids"]), 40)
        self.assertTrue(cfg["task1_date"].startswith("2026-12-"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
