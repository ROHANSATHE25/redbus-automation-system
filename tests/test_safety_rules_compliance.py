"""
Regression Suite for the 10 Mandatory Safety & Execution Rules:
  Rule 1: Task 3 blue formatting & structure preserved
  Rule 2: Full input-to-Excel-cell rate parity & rate-freeze manifest integrity
  Rule 3: Failed pagination / missing search / incomplete seat layout never masked as empty success
  Rule 4: Explicit RunManifest with SHA-256 hashes, date ranges, commit status, tamper rejection
  Rule 5: Restorable checkpoint & verified bit-for-bit rollback
  Rule 6: Individual Task 1/2/3 execution paths & Control Panel preserved alongside Run All
"""

import os
import shutil
import tempfile
import unittest
from datetime import date, datetime

import openpyxl

import config_task1
import control_panel
from crawler_task1 import RedBusTask1Crawler
from crawler_task2 import Task2RedBusCrawler
from excel_engine_task1 import Task1ExcelEngine
from excel_engine_task2 import Task2ExcelEngine
from excel_engine_task3 import Task3ExcelEngine
from paths import MASTER_WORKBOOK
from rollback_checkpoint import create_checkpoint, restore_checkpoint
from run_manifest import RunManifest, compute_file_sha256
from validation_pipeline import (
    classify_zero_listings,
    validate_pagination_result,
    verify_rate_freeze_manifest,
)


class TestMandatorySafetyRules(unittest.TestCase):

    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="test_safety_")
        self.project_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_rule_1_task3_blue_styling_and_structure_preserved(self):
        out_t3 = os.path.join(self.tmp_dir, "t3_check.xlsx")
        eng = Task3ExcelEngine(
            output_path=out_t3,
            start_date=date(2026, 11, 17),
            end_date=date(2026, 11, 30),
        )
        self.assertTrue(eng.save_atomic())
        wb = openpyxl.load_workbook(out_t3, data_only=False)
        self.assertIn("ROUTE_SUMMARY", wb.sheetnames)
        self.assertEqual(len(wb.sheetnames), 41)  # ROUTE_SUMMARY + 40 route sheets
        ws = wb[config_task1.ROUTES_40[0]["sheet_name"]]
        # Verify Task 3 route sheet blue/dark header styling (Row 5 Date header) preserved
        self.assertEqual(ws.cell(5, 1).value, "Date")
        self.assertEqual(ws.cell(5, 1).fill.fill_type, "solid")
        self.assertTrue(ws.cell(5, 1).font.bold)
        wb.close()

    def test_rule_2_end_to_end_input_to_excel_rate_parity_and_freeze(self):
        ok, errs = verify_rate_freeze_manifest(self.project_dir)
        self.assertTrue(ok, f"Rate freeze broken: {errs}")

        route0 = config_task1.ROUTES_40[0]
        td = date(2026, 11, 20)
        bus = {
            "travelsName": "Parity Express",
            "busType": "Volvo 9600 A/C Sleeper",
            "cardFare": 1943.0,
            "fareList": [1943.0, 2043.0, 4900.0],
            "basicFare": 1200.0,
        }
        sl_data = {
            "seatlist": [
                {"Id": "1", "IsAvailable": True, "fares": {"amount": 1943.0}},
                {"Id": "2", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "3", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "4", "IsAvailable": True, "fares": {"amount": 2043.0}},
                {"Id": "5", "IsAvailable": True, "fares": {"amount": 4900.0}},
            ]
        }

        t1_rec = RedBusTask1Crawler(headless=True)._parse_bus_record(bus, sl_data, route0, td)
        t2_rec = Task2RedBusCrawler(headless=True)._parse_bus_record(bus, sl_data, route0, td)

        # Exact rate parity across Task 1 and Task 2
        self.assertEqual(t1_rec["Actual Rate"], 1943.0)
        self.assertEqual(t1_rec["Average Rate"], 2043.0)
        self.assertEqual(t1_rec["Basic Rate"], 4900.0)
        self.assertEqual(t2_rec["Actual Rate"], 1943.0)
        self.assertEqual(t2_rec["Date Rate"], 1943.0)
        self.assertEqual(t2_rec["Average Rate"], 2043.0)
        self.assertEqual(t2_rec["Basic Rate"], 4900.0)

        # Write to Task 1 Excel engine and verify final Excel cell parity
        out_xlsx = os.path.join(self.tmp_dir, "rate_parity.xlsx")
        eng1 = Task1ExcelEngine(master_path=str(MASTER_WORKBOOK), output_path=out_xlsx, project_master_path=None)
        eng1.update_route_listings(route0["sheet_name"], [t1_rec], td)
        ws = eng1.wb[route0["sheet_name"]]
        found_row = None
        for r in range(3, ws.max_row + 1):
            if ws.cell(r, 1).value == "Parity Express":
                found_row = r
                break
        self.assertIsNotNone(found_row)
        self.assertEqual(ws.cell(found_row, 10).value, 2043.0)  # Average Rate
        self.assertEqual(ws.cell(found_row, 11).value, 4900.0)  # Basic Rate
        self.assertEqual(ws.cell(found_row, 13).value, 1943.0)  # Actual Rate

    def test_rule_3_errors_and_incomplete_layouts_never_masked_as_success(self):
        ok, _ = validate_pagination_result(50, 50, [{"status": 500}])
        self.assertFalse(ok)
        self.assertEqual(classify_zero_listings(False, True, 0, 0, "timeout"), "RETRYABLE_FAILURE")
        self.assertEqual(classify_zero_listings(True, False, 0, 0), "DATE_NOT_VERIFIED")

        route0 = config_task1.ROUTES_40[0]
        bus = {"travelsName": "Err Bus", "fareList": [1943.0, 2100.0]}
        rec = Task2RedBusCrawler(headless=True)._parse_bus_record(
            bus, None, route0, date(2026, 11, 20), sl_error="HTTP 500"
        )
        self.assertEqual(rec["Actual Rate"], 1943.0)
        self.assertIsNone(rec["Average Rate"])
        self.assertIsNone(rec["Basic Rate"])
        self.assertFalse(rec["seat_layout_complete"])

    def test_rule_4_explicit_run_manifest_hash_and_tamper_rejection(self):
        manifest_path = os.path.join(self.tmp_dir, "run_manifest.json")
        wb_file = os.path.join(self.tmp_dir, "current_run.xlsx")
        with open(wb_file, "wb") as f:
            f.write(b"PK\x03\x04valid-workbook-payload")

        m = RunManifest(manifest_path, mode="cold_live")
        entry = m.record_stage(
            stage="task2",
            output_path=wb_file,
            date_range="2026-11-20..2026-11-30",
            commit_status="COMMITTED",
            source_inputs=[wb_file],
        )
        self.assertEqual(entry["sha256"], compute_file_sha256(wb_file))
        self.assertEqual(RunManifest.resolve_verified_workbook(manifest_path, "task2"), os.path.abspath(wb_file))

        # Mutate workbook -> hash mismatch must reject resolution
        with open(wb_file, "ab") as f:
            f.write(b"tampered")
        self.assertIsNone(RunManifest.resolve_verified_workbook(manifest_path, "task2"))

    def test_rule_5_checkpoint_and_bit_for_bit_rollback(self):
        sandbox = os.path.join(self.tmp_dir, "sandbox_proj")
        snap_dir = os.path.join(self.tmp_dir, "snap_before")
        os.makedirs(sandbox, exist_ok=True)

        f1 = os.path.join(sandbox, "rate_calculator.py")
        f2 = os.path.join(sandbox, "sample.xlsx")
        with open(f1, "w", encoding="utf-8") as f:
            f.write("ORIGINAL_RATE_CODE = 1943\n")
        with open(f2, "wb") as f:
            f.write(b"ORIGINAL_EXCEL_BYTES")

        orig_h1 = compute_file_sha256(f1)
        orig_h2 = compute_file_sha256(f2)

        create_checkpoint(sandbox, ["rate_calculator.py", "sample.xlsx"], snap_dir, label="pre_phase")

        # Simulate destructive edit
        with open(f1, "w", encoding="utf-8") as f:
            f.write("CORRUPTED = 0\n")
        with open(f2, "wb") as f:
            f.write(b"CORRUPTED_BYTES")

        ok, errs = restore_checkpoint(sandbox, snap_dir)
        self.assertTrue(ok, f"Rollback failed: {errs}")
        self.assertEqual(compute_file_sha256(f1), orig_h1)
        self.assertEqual(compute_file_sha256(f2), orig_h2)

    def test_rule_6_individual_task_paths_and_control_panel_intact(self):
        cfg = control_panel.load_panel_config()
        self.assertEqual(cfg["task2_start_date"], "2026-11-20")
        self.assertEqual(cfg["task2_end_date"], "2026-11-30")
        self.assertEqual(len(cfg["selected_route_ids"]), 40)


if __name__ == "__main__":
    unittest.main(verbosity=2)
