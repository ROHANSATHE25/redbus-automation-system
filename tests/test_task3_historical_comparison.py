"""
Mandatory Regression Test Suite for:
1. Replacement Task 3 Historical Comparison Engine (Section 15 — all acceptance scenarios)
2. Critical Production Corrections (explicit GST tax subtraction, row reconciliation,
   partial seat layout status accuracy, rate-freeze SHA256 integrity).
Zero synthetic writes to production DB. Zero network requests.
"""

import os
import shutil
import sys
import tempfile
import unittest
from datetime import date, datetime

import openpyxl

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

from config_task3 import (
    TASK3_EXACT_WORKSHEET_NAMES,
    get_task3_output_filename,
)
from excel_engine_task1 import Task1ExcelEngine
from rate_calculator import calculate_seat_layout_rates
from runner_task3 import Task3Runner
from validation_pipeline import validate_task1_record, verify_rate_freeze_manifest


class TestCriticalCorrectionsAndTask3Replacement(unittest.TestCase):
    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="redbus_t3_repl_test_")
        self.store_db = os.path.join(self.tmp_dir, "test_store.db")
        self.out_xlsx = os.path.join(self.tmp_dir, get_task3_output_filename())

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_01_explicit_gst_tax_normalization_fixes_5pct_average_gt_basic(self):
        # Exact real-world RedBus schema: fares.amount includes explicit BusOperatorGST (5% = 75)
        # while fares.basicFare is pre-GST (1500) -> Average Rate MUST be 1500 (not 1575)!
        sl_gst = {
            "DateOfJourney": "2026-12-01",
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 1575.0, "BusOperatorGST": 75.0, "basicFare": 1500.0, "DP": 0}},
                {"Id": "L2", "IsAvailable": True, "fares": {"amount": 1575.0, "BusOperatorGST": 75.0, "basicFare": 1500.0, "DP": 0}},
                {"Id": "L3", "IsAvailable": True, "fares": {"amount": 1575.0, "BusOperatorGST": 75.0, "basicFare": 1500.0, "DP": 0}},
            ],
        }
        res = calculate_seat_layout_rates(sl_gst)
        self.assertEqual(res["average_rate"], 1500.0)
        self.assertEqual(res["basic_rate"], 1500.0)

        # Independent validator agrees 100%
        rec = {
            "Operator": "Hans Travels",
            "Booking Time": datetime(2026, 12, 1),
            "Booked Seats": 0,
            "Total Seats": 3,
            "Actual Rate": 1500.0,
            "Average Rate": res["average_rate"],
            "Basic Rate": res["basic_rate"],
            "route_id": 2,
            "operator_id": 10,
            "service_id": 2001,
            "actual_doj": "2026-12-01",
            "doj_mismatch": False,
            "seat_layout_complete": True,
        }
        ok, reasons = validate_task1_record(rec, {"operatorId": 10, "routeId": 2001, "cardFare": 1500.0}, sl_gst, 2, date(2026, 12, 1), "T_GST")
        self.assertTrue(ok, f"Unexpected failures: {reasons}")

        # Without explicit tax fields, do NOT blindly subtract 5%
        sl_no_tax = {
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 1575.0, "BusOperatorGST": 0.0, "basicFare": 1575.0}},
            ]
        }
        res_nt = calculate_seat_layout_rates(sl_no_tax)
        self.assertEqual(res_nt["average_rate"], 1575.0)

    def test_02_task1_row_reconciliation_removes_stale_orphan_rows(self):
        t1_xlsx = os.path.join(self.tmp_dir, "t1_reconcile.xlsx")
        eng = Task1ExcelEngine(master_path="", output_path=t1_xlsx, active_task2_dates=[date(2026, 12, 1)])
        bus_a = {
            "Operator": "Op A", "Booking Time": datetime(2026, 12, 1), "Route": "Pune - Indore",
            "State": "MP", "Km": 599, "Booked Seats": 5, "Total Seats": 30,
            "Average Rate": 1200.0, "Basic Rate": 1400.0, "Actual Rate": 1100.0,
            "Dep Point": "Wakad", "Dep Time": datetime(2026, 12, 1, 20, 0),
            "Arr Point": "Indore", "Arr Time": datetime(2026, 12, 2, 6, 0),
            "Washroom": "No", "actual_doj": "2026-12-01", "doj_mismatch": False,
        }
        bus_stale = dict(bus_a, Operator="Stale Op", Dep_Time=None)
        bus_stale["Dep Time"] = datetime(2026, 12, 1, 23, 0)
        # Run 1 writes 2 buses
        eng.update_route_listings("PUNE TO INDORE", [bus_a, bus_stale], date(2026, 12, 1))
        # Run 2 authoritative collection has only 1 bus -> stale orphan row must be reconciled away
        eng.update_route_listings("PUNE TO INDORE", [bus_a], date(2026, 12, 1))
        ws = eng.wb["PUNE TO INDORE"]
        ops = [ws.cell(r, 1).value for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value]
        self.assertEqual(ops, ["Op A"])

    def test_03_task3_full_historical_lifecycle_and_strict_formatting(self):
        self.assertEqual(get_task3_output_filename(), "TASK3_01_TO_15_DEC_2026.xlsx")
        runner = Task3Runner(output_path=self.out_xlsx, store_db_path=self.store_db)

        # Day 1 (01 Dec) + November record (MUST be rejected!) + genuine zero booked + fractional rate
        day1_recs = [
            {
                "route_id": 2, "bus_id": "raj rata_17:15_sangamwadi",
                "operator_name": "Raj Ratan Tours And Travels", "model_name": "Bharat Benz",
                "collection_date": "2026-12-01", "journey_date": "2026-12-01",
                "booked_seats": 0, "actual_rate": 1361.4,
                "collected_at": "2026-12-01 09:00:00", "record_status": "VALID",
            },
            {
                "route_id": 2, "bus_id": "raj rata_17:15_sangamwadi",
                "operator_name": "Raj Ratan Tours And Travels", "model_name": "Bharat Benz",
                "collection_date": "2026-12-01", "journey_date": "2026-12-10",
                "booked_seats": 12, "actual_rate": 1500.0,
                "collected_at": "2026-12-01 09:00:00", "record_status": "VALID",
            },
            # November record -> MUST be rejected
            {
                "route_id": 2, "bus_id": "nov_bus_1",
                "operator_name": "Old Nov Bus", "model_name": "Volvo",
                "collection_date": "2026-11-30", "journey_date": "2026-11-30",
                "booked_seats": 5, "actual_rate": 1000.0,
                "collected_at": "2026-11-30 09:00:00", "record_status": "VALID",
            },
        ]
        res1 = runner.run(injected_records=day1_recs, source_run_id_override="RUN_DEC01_A")
        self.assertTrue(res1["success"])
        self.assertEqual(res1["imported_observations"], 2)
        self.assertEqual(res1["rejected_observations"], 1)
        self.assertEqual(res1["additional_network_requests"], 0)

        # Re-processing identical run -> zero duplicates
        res1_dup = runner.run(injected_records=day1_recs, source_run_id_override="RUN_DEC01_A")
        self.assertEqual(res1_dup["imported_observations"], 0)
        self.assertEqual(res1_dup["duplicates_prevented"], 2)

        # Day 10 update: new bus appears + existing bus disappears from latest run (must preserve Day 1 history!)
        # Also tests Task 3 executed on 11 Dec for data collected on 10 Dec -> stored under 10 Dec!
        day10_recs = [
            {
                "route_id": 2, "bus_id": "hans tra_21:45_wakad",
                "operator_name": "Hans Travels", "model_name": None,  # missing model handled cleanly
                "collection_date": "2026-12-10", "journey_date": "2026-12-10",
                "booked_seats": 18, "actual_rate": 1750.0,
                "collected_at": "2026-12-10 10:15:00", "record_status": "VALID",
            },
            # Return direction Indore-Pune (route_id=22) must stay separate from Pune-Indore (route_id=2)
            {
                "route_id": 22, "bus_id": "hans tra_21:45_indore",
                "operator_name": "Hans Travels", "model_name": "Volvo 9600",
                "collection_date": "2026-12-10", "journey_date": "2026-12-15",
                "booked_seats": 7, "actual_rate": 1850.0,
                "collected_at": "2026-12-10 10:15:00", "record_status": "VALID",
            },
        ]
        res10 = runner.run(injected_records=day10_recs, source_run_id_override="RUN_DEC10_A")
        self.assertTrue(res10["success"])
        self.assertEqual(res10["value_mismatches"], 0)
        self.assertEqual(res10["formatting_mismatches"], 0)
        self.assertEqual(res10["historical_observations_preserved"], 4)
        self.assertEqual(res10["output_bus_blocks"], 3)

        # Reopen workbook and verify exact 40 sheets, dates, colors, precision, and separation
        wb = openpyxl.load_workbook(self.out_xlsx, data_only=False)
        self.assertEqual(wb.sheetnames, TASK3_EXACT_WORKSHEET_NAMES)
        ws_pi = wb["Pune-Indore"]
        self.assertEqual(ws_pi.freeze_panes, "C6")
        # Block 1 (hans tra_21:45_wakad) sorted first; Block 2 (raj rata_17:15_sangamwadi) starts at row 37
        self.assertEqual(ws_pi.cell(4, 1).value, "BUS ID")
        self.assertEqual(ws_pi.cell(4, 2).value, "hans tra_21:45_wakad")
        self.assertEqual(ws_pi.cell(5, 3).value, datetime(2026, 12, 1, 0, 0))
        self.assertEqual(ws_pi.cell(5, 3).number_format, "dd-mmm-yyyy")
        self.assertEqual(ws_pi.cell(5, 17).value, datetime(2026, 12, 15, 0, 0))
        # Full-width blue formatting on Col Q (17)
        self.assertTrue(str(ws_pi.cell(4, 17).fill.start_color.rgb).endswith("17365D"))
        self.assertTrue(str(ws_pi.cell(5, 17).fill.start_color.rgb).endswith("24557D"))
        self.assertTrue(str(ws_pi.cell(6, 17).fill.start_color.rgb).endswith("DCE6F1"))
        self.assertTrue(str(ws_pi.cell(7, 17).fill.start_color.rgb).endswith("EAF1F8"))

        # Block 2 (raj rata_17:15_sangamwadi) preserved Day 1 genuine 0 booked & fractional 1361.4 rate
        self.assertEqual(ws_pi.cell(37, 2).value, "raj rata_17:15_sangamwadi")
        self.assertEqual(ws_pi.cell(39, 3).value, 0)       # 01-Dec col, 01-Dec journey BOOKED SEATS = 0
        self.assertEqual(ws_pi.cell(40, 3).value, 1361.4)  # Fractional precision preserved
        self.assertEqual(ws_pi.cell(40, 3).number_format, "#,##0.##")
        self.assertEqual(ws_pi.cell(39, 12).value, 12)     # 01-Dec col, 10-Dec journey BOOKED SEATS = 12
        self.assertEqual(ws_pi.cell(40, 12).value, 1500)   # Integer rate has no trailing decimal
        self.assertEqual(ws_pi.cell(40, 12).number_format, "#,##0")
        self.assertIsNone(ws_pi.cell(41, 3).value)         # Uncollected 02-Dec remains blank

        # Direction separation: Indore-Pune has its own bus block
        ws_ip = wb["Indore-Pune"]
        self.assertEqual(ws_ip.cell(4, 2).value, "hans tra_21:45_indore")
        wb.close()

    def test_04_rate_freeze_manifest_intact(self):
        ok, errs = verify_rate_freeze_manifest(PROJECT_DIR)
        self.assertTrue(ok, f"Rate freeze mismatch: {errs}")


if __name__ == "__main__":
    unittest.main(verbosity=2)
