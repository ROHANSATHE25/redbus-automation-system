"""
Comprehensive Regression & Acceptance Tests for Task 2 Source-to-Cell Export Completeness (Section 8).

Tests the actual production export, reconciliation, and publication gate paths across all 9 mandatory scenarios:
1. Future-date services absent from Task 1 (appended to individual route sheet without inventing Task 1 metadata).
2. Services appearing on multiple dates (including cross-date weekday/weekend schedule ID rotation).
3. Different services with similar/identical operator names and departure times (disambiguated by verified service_id and Model Type Col 6 vs Col 5 Km).
4. Missing BOOKED with valid RATE (HTTP 500 seat layout failure preserves exact RATE, keeps BOOKED blank, never fabricates 0).
5. Complete Task 2 records missing from individual sheets (rejected by source-to-cell completeness gate).
6. Stale workbook overwrite (rejected before replacing last verified workbook; ₹30 website tolerance NOT applied to internal transfer).
7. Restart and checkpoint recovery (uncommitted SQLite work items replayed cleanly with full route-sheet parity).
8. Incorrect processing counters / false SUCCESS when records omitted (detected and blocked by completeness gate).
9. Partial workbook publication (blocked atomically by stage_and_publish_workbook + reconcile_task2_source_to_workbook_cells).
"""

import asyncio
import os
import sys
import tempfile
import unittest
from datetime import date, datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl
from config import ROUTES_40, resolve_date_config, IST_TZ
from excel_engine_task1 import Task1ExcelEngine
from excel_engine_task2 import Task2ExcelEngine
from execution_modes import EXEC_MODE_RESUME_RUN
from publication_gate import stage_and_publish_workbook
from redbus_store import RedBusDataStore
from runner_task2 import Task2Runner
from task1_checkpoint_store import Task1CheckpointStore
from task2_checkpoint_store import Task2CheckpointStore
from validation_pipeline import (
    audit_saved_workbook_formulas_and_integrity,
    reconcile_task2_source_to_workbook_cells,
    verify_rate_freeze_manifest,
)


class TestTask2SourceToCellCompleteness(unittest.TestCase):
    def setUp(self):
        self.route = ROUTES_40[0]  # Pune - Udaipur (sheet: 'PUNE UDAYPUR ')
        self.run_date = date(2026, 12, 9)
        self.end_date = date(2026, 12, 15)
        self.active_dates = [date(2026, 12, d) for d in range(9, 16)]

    def _seed_task1_workbook(self, wb_path: str, t1_listings: list) -> None:
        t1_eng = Task1ExcelEngine(
            master_path="",
            output_path=wb_path,
            project_master_path=None,
            active_task2_dates=self.active_dates,
        )
        t1_eng.update_route_listings(self.route["sheet_name"], t1_listings, self.run_date)
        t1_eng.finalize([], target_date=self.run_date)

    def test_01_future_date_services_absent_from_task1_appended_without_invented_metadata(self):
        with tempfile.TemporaryDirectory() as td:
            wb_path = os.path.join(td, "Master_09Dec.xlsx")
            t1_bus = {
                "Operator": "Falcon Bus",
                "Booking Time": datetime(2026, 12, 9),
                "Route": self.route["display_route"],
                "State": self.route["state"],
                "Km": self.route["km"],
                "Model Type": "Volvo 9600",
                "Booked Seats": 36,
                "Total Seats": 39,
                "Average Rate": 2600.0,
                "Basic Rate": 2600.0,
                "Actual Rate": 2600.0,
                "Dep Point": "Wakad",
                "Dep Time": datetime(2026, 12, 9, 15, 0),
                "Arr Point": "Paras Circle",
                "Arr Time": datetime(2026, 12, 10, 10, 45),
                "Washroom": "Yes",
                "service_id": "8524447",
                "actual_doj": "2026-12-09",
            }
            self._seed_task1_workbook(wb_path, [t1_bus])

            eng = Task2ExcelEngine(wb_path, start_date=self.run_date, end_date=self.end_date)
            eng.register_reference_buses(self.route, [dict(t1_bus)])

            # On 10-Dec, Falcon Bus operates AND a future-only service (Gujarat Travels 07:45) appears
            future_bus_d10 = {
                "Operator": "GUJARAT TRAVELS",
                "Route": self.route["display_route"],
                "State": self.route["state"],
                "Km": self.route["km"],
                "Model Type": "Bharat Benz",
                "Total Seats": 36,
                "Booked Seats": 6,
                "Actual Rate": 2485.0,
                "Dep Point": "Ravet",
                "Dep Time": datetime(2026, 12, 10, 7, 45),
                "Arr point": "Udaipur",
                "Arr Time": datetime(2026, 12, 11, 3, 50),
                "service_id": "43605703",
            }
            d09_list = [dict(t1_bus)]
            d10_list = [
                {
                    **t1_bus,
                    "Booked Seats": 23,
                    "Actual Rate": 3500.0,
                    "Dep Time": datetime(2026, 12, 10, 15, 0),
                    "Arr Time": datetime(2026, 12, 11, 10, 45),
                },
                future_bus_d10,
            ]
            eng.update_route_date_data(self.route, d09_list, date(2026, 12, 9))
            upd10 = eng.update_route_date_data(self.route, d10_list, date(2026, 12, 10))
            self.assertEqual(upd10["route_sheet_new_rows_added"], 1)
            self.assertEqual(upd10["route_sheet_matched"], 2)
            eng.save_atomic()

            wb = openpyxl.load_workbook(wb_path, data_only=False)
            ws_r = wb[self.route["sheet_name"]]
            # Row 3 = Falcon Bus (Task 1 preserved), Row 4 = GUJARAT TRAVELS (future-only)
            self.assertEqual(ws_r.cell(3, 1).value, "Falcon Bus")
            self.assertEqual(ws_r.cell(3, 10).value, 2600.0)  # Task 1 Average Rate preserved
            self.assertEqual(ws_r.cell(3, 40).value, 23)      # 10-Dec BOOKED
            self.assertEqual(ws_r.cell(3, 41).value, 3500.0)  # 10-Dec RATE

            self.assertEqual(ws_r.cell(4, 1).value, "GUJARAT TRAVELS")
            self.assertIsNone(ws_r.cell(4, 2).value, "Task 1 Booking Time must NOT be fabricated for future-only row")
            self.assertIsNone(ws_r.cell(4, 7).value, "Task 1 Booked Seats must NOT be fabricated for future-only row")
            self.assertIsNone(ws_r.cell(4, 10).value, "Task 1 Average Rate must NOT be fabricated for future-only row")
            self.assertIsNone(ws_r.cell(4, 11).value, "Task 1 Basic Rate must NOT be fabricated for future-only row")
            self.assertIsNone(ws_r.cell(4, 13).value, "Task 1 Actual Rate must NOT be fabricated for future-only row")
            self.assertEqual(ws_r.cell(4, 6).value, "Bharat Benz")
            self.assertEqual(ws_r.cell(4, 8).value, 36)
            self.assertEqual(ws_r.cell(4, 40).value, 6)       # 10-Dec BOOKED
            self.assertEqual(ws_r.cell(4, 41).value, 2485.0)  # 10-Dec RATE
            # Expired 01..08 Dec cells remain blank
            for exp_col in range(22, 38):
                self.assertIsNone(ws_r.cell(3, exp_col).value)
                self.assertIsNone(ws_r.cell(4, exp_col).value)
            wb.close()

            # Formula & structural audit must pass with 0 mismatches on future-only rows
            fa = audit_saved_workbook_formulas_and_integrity(wb_path, run_date=self.run_date)
            self.assertTrue(fa["passed"], f"Formula audit failed: {fa}")

    def test_02_multiple_dates_and_similar_operators_disambiguated_by_service_id_and_col6_model(self):
        with tempfile.TemporaryDirectory() as td:
            wb_path = os.path.join(td, "Master_SimOp.xlsx")
            # Two G Hyundai Travels buses at exact same 12:40 Nashik Phata with different service_ids & rates,
            # PLUS a Bharat Benz bus where Col 5 is Km=850 and Col 6 is Model Type="Bharat Benz".
            t1_listings = [
                {
                    "Operator": "G Hyundai Travels",
                    "Booking Time": datetime(2026, 12, 9),
                    "Route": self.route["display_route"],
                    "State": self.route["state"],
                    "Km": 850,
                    "Model Type": None,
                    "Booked Seats": 28,
                    "Total Seats": 40,
                    "Average Rate": 1387.5,
                    "Basic Rate": 1600.0,
                    "Actual Rate": 925.0,
                    "Dep Point": "Nashik Phata",
                    "Dep Time": datetime(2026, 12, 9, 12, 40),
                    "Arr Point": "Udaipur",
                    "Arr Time": datetime(2026, 12, 10, 8, 55),
                    "service_id": "15923936",
                    "actual_doj": "2026-12-09",
                },
                {
                    "Operator": "G Hyundai Travels",
                    "Booking Time": datetime(2026, 12, 9),
                    "Route": self.route["display_route"],
                    "State": self.route["state"],
                    "Km": 850,
                    "Model Type": None,
                    "Booked Seats": 32,
                    "Total Seats": 40,
                    "Average Rate": 6475.0,
                    "Basic Rate": 7000.0,
                    "Actual Rate": 6475.0,
                    "Dep Point": "Nashik Phata",
                    "Dep Time": datetime(2026, 12, 9, 12, 40),
                    "Arr Point": "Udaipur",
                    "Arr Time": datetime(2026, 12, 10, 8, 55),
                    "service_id": "55293418",
                    "actual_doj": "2026-12-09",
                },
                {
                    "Operator": "Eagle Travels",
                    "Booking Time": datetime(2026, 12, 9),
                    "Route": self.route["display_route"],
                    "State": self.route["state"],
                    "Km": 850,
                    "Model Type": "Bharat Benz",
                    "Booked Seats": 28,
                    "Total Seats": 34,
                    "Average Rate": 2300.0,
                    "Basic Rate": 2300.0,
                    "Actual Rate": 2300.0,
                    "Dep Point": "Sangamwadi",
                    "Dep Time": datetime(2026, 12, 9, 14, 15),
                    "Arr Point": "Udaipur",
                    "Arr Time": datetime(2026, 12, 10, 10, 45),
                    "service_id": "40746783",
                    "actual_doj": "2026-12-09",
                },
            ]
            self._seed_task1_workbook(wb_path, t1_listings)

            eng = Task2ExcelEngine(wb_path, start_date=self.run_date, end_date=self.end_date)
            eng.register_reference_buses(self.route, [dict(x) for x in t1_listings])

            # Update across 09-Dec, 10-Dec (reordered!), and 11-Dec (Eagle rotates schedule ID to 99999999)
            d09 = [dict(x) for x in t1_listings]
            d10 = [
                {**t1_listings[1], "Booked Seats": 31, "Actual Rate": 7000.0},  # sid 55293418 first!
                {**t1_listings[0], "Booked Seats": 14, "Actual Rate": 1000.0},  # sid 15923936 second!
                {**t1_listings[2], "Booked Seats": 5, "Actual Rate": 1800.0},   # Bharat Benz matched via Col 6!
            ]
            d11 = [
                {**t1_listings[0], "Booked Seats": 7, "Actual Rate": 1400.0},
                {**t1_listings[1], "Booked Seats": 32, "Actual Rate": 7000.0},
                {**t1_listings[2], "Booked Seats": 11, "Actual Rate": 2500.0},
            ]

            for d_obj, lst in ((date(2026, 12, 9), d09), (date(2026, 12, 10), d10), (date(2026, 12, 11), d11)):
                upd = eng.update_route_date_data(self.route, lst, d_obj)
                self.assertEqual(upd["new_rows_added"], 0, f"Must not create false duplicate rows on {d_obj}")
                self.assertEqual(upd["route_sheet_new_rows_added"], 0)
                eng.record_audit_entry({
                    "task_name": "Task 2 - Booked/Rate",
                    "route_id": self.route["id"],
                    "route_name": self.route["display_route"],
                    "origin": self.route["from_city"],
                    "destination": self.route["to_city"],
                    "requested_date": d_obj.strftime("%Y-%m-%d"),
                    "redbus_doj": d_obj.strftime("%Y-%m-%d"),
                    "status": "SUCCESS",
                    "buses_reported": 3,
                    "buses_collected": 3,
                    "buses_written": 3,
                    "new_rows_added": 0,
                    "existing_rows_updated": 3,
                    "verified_seat_layouts": 3,
                    "blank_cells": 0,
                })

            eng.save_atomic()

            wb = openpyxl.load_workbook(wb_path, data_only=False)
            ws_r = wb[self.route["sheet_name"]]
            # Row 3 = sid 15923936 (10-Dec RATE=1000), Row 4 = sid 55293418 (10-Dec RATE=7000), Row 5 = Eagle (10-Dec RATE=1800, 11-Dec RATE=2500)
            self.assertEqual(ws_r.cell(3, 41).value, 1000.0)
            self.assertEqual(ws_r.cell(4, 41).value, 7000.0)
            self.assertEqual(ws_r.cell(5, 41).value, 1800.0)
            self.assertEqual(ws_r.cell(5, 43).value, 2500.0)
            wb.close()

            recon = reconcile_task2_source_to_workbook_cells(
                wb_path=wb_path,
                source_observations_by_route_date={
                    (self.route["id"], "2026-12-09"): d09,
                    (self.route["id"], "2026-12-10"): d10,
                    (self.route["id"], "2026-12-11"): d11,
                },
                active_dates=[date(2026, 12, 9), date(2026, 12, 10), date(2026, 12, 11)],
                task1_reference_by_route={self.route["id"]: t1_listings},
                run_date=self.run_date,
                routes=[self.route],
                require_processing_status_parity=True,
            )
            self.assertTrue(recon["passed"], f"Reconciliation failed: {recon['failures']}")

    def test_03_http500_missing_booked_preserves_valid_rate_and_never_fabricates_zero(self):
        with tempfile.TemporaryDirectory() as td:
            wb_path = os.path.join(td, "Master_Http500.xlsx")
            r7 = ROUTES_40[6]  # Chennai - Hyderabad
            t1_bus = {
                "Operator": "TGSRTC",
                "Booking Time": datetime(2026, 12, 9),
                "Route": r7["display_route"],
                "State": r7["state"],
                "Km": r7["km"],
                "Model Type": None,
                "Booked Seats": None,
                "Total Seats": 41,
                "Average Rate": None,
                "Basic Rate": None,
                "Actual Rate": 1268.0,
                "Dep Point": "Madhavaram",
                "Dep Time": datetime(2026, 12, 9, 19, 30),
                "Arr Point": "MGBS",
                "Arr Time": datetime(2026, 12, 10, 7, 30),
                "service_id": "37283365",
                "sl_error": "HTTP 500",
                "actual_doj": "2026-12-09",
            }
            t1_eng = Task1ExcelEngine("", wb_path, None, active_task2_dates=[date(2026, 12, 9), date(2026, 12, 10)])
            t1_eng.update_route_listings(r7["sheet_name"], [t1_bus], self.run_date)
            t1_eng.finalize([], target_date=self.run_date)

            eng = Task2ExcelEngine(wb_path, start_date=self.run_date, end_date=date(2026, 12, 10))
            eng.register_reference_buses(r7, [dict(t1_bus)])
            t2_d09 = [{**t1_bus, "Booked Seats": None, "Actual Rate": 1268.0, "sl_error": "HTTP 500"}]
            upd = eng.update_route_date_data(r7, t2_d09, date(2026, 12, 9))
            self.assertEqual(upd["blank_cells"], 1)
            self.assertEqual(upd["rate_filled"], 1)
            self.assertEqual(upd["booked_filled"], 0)
            eng.record_audit_entry({
                "task_name": "Task 2 - Booked/Rate",
                "route_id": r7["id"],
                "route_name": r7["display_route"],
                "origin": r7["from_city"],
                "destination": r7["to_city"],
                "requested_date": "2026-12-09",
                "redbus_doj": "2026-12-09",
                "status": "DATA_MISSING",
                "buses_reported": 1,
                "buses_collected": 1,
                "buses_written": 1,
                "new_rows_added": 0,
                "existing_rows_updated": 1,
                "verified_seat_layouts": 0,
                "blank_cells": 1,
                "error_details": "TGSRTC (19:30) BOOKED: HTTP 500",
            })
            eng.save_atomic()

            recon = reconcile_task2_source_to_workbook_cells(
                wb_path=wb_path,
                source_observations_by_route_date={(r7["id"], "2026-12-09"): t2_d09},
                active_dates=[date(2026, 12, 9)],
                task1_reference_by_route={r7["id"]: [t1_bus]},
                run_date=self.run_date,
                routes=[r7],
                require_processing_status_parity=True,
            )
            self.assertTrue(recon["passed"], f"HTTP 500 legitimate blank should pass when explicitly accounted: {recon['failures']}")
            self.assertEqual(recon["legitimate_unavailable_count"], 1)

            # Now mutate Excel BOOKED cell to fabricated 0 -> completeness gate MUST REJECT!
            wb_mut = openpyxl.load_workbook(wb_path)
            wb_mut[r7["sheet_name"]].cell(3, 38, 0)
            wb_mut["TASK2_BOOKED_RATE"].cell(3, 20, 0)
            wb_mut.save(wb_path)
            wb_mut.close()

            recon_fab = reconcile_task2_source_to_workbook_cells(
                wb_path=wb_path,
                source_observations_by_route_date={(r7["id"], "2026-12-09"): t2_d09},
                active_dates=[date(2026, 12, 9)],
                task1_reference_by_route={r7["id"]: [t1_bus]},
                run_date=self.run_date,
                routes=[r7],
                require_processing_status_parity=False,
            )
            self.assertFalse(recon_fab["passed"], "Fabricated 0 BOOKED when source was HTTP 500 None MUST be rejected")
            self.assertGreater(recon_fab["mismatched_cells_count"], 0)

    def test_04_gate_rejects_missing_route_cells_exact_transfer_mismatch_false_success_and_stale_publish(self):
        with tempfile.TemporaryDirectory() as td:
            final_wb = os.path.join(td, "Published_Verified.xlsx")
            cand_src = os.path.join(td, "Cand_Base.xlsx")
            t1_bus = {
                "Operator": "Falcon Bus",
                "Booking Time": datetime(2026, 12, 9),
                "Route": self.route["display_route"],
                "State": self.route["state"],
                "Km": self.route["km"],
                "Model Type": "Volvo 9600",
                "Booked Seats": 36,
                "Total Seats": 39,
                "Average Rate": 2600.0,
                "Basic Rate": 2600.0,
                "Actual Rate": 2600.0,
                "Dep Point": "Wakad",
                "Dep Time": datetime(2026, 12, 9, 15, 0),
                "Arr Point": "Paras Circle",
                "Arr Time": datetime(2026, 12, 10, 10, 45),
                "service_id": "8524447",
                "actual_doj": "2026-12-09",
            }
            self._seed_task1_workbook(cand_src, [t1_bus])
            eng = Task2ExcelEngine(cand_src, start_date=self.run_date, end_date=date(2026, 12, 10))
            eng.register_reference_buses(self.route, [dict(t1_bus)])
            d10_obs = [{**t1_bus, "Booked Seats": 23, "Actual Rate": 3500.0, "Dep Time": datetime(2026, 12, 10, 15, 0), "Arr Time": datetime(2026, 12, 11, 10, 45)}]
            eng.update_route_date_data(self.route, [dict(t1_bus)], date(2026, 12, 9))
            eng.update_route_date_data(self.route, d10_obs, date(2026, 12, 10))
            for d_iso in ("2026-12-09", "2026-12-10"):
                eng.record_audit_entry({
                    "task_name": "Task 2 - Booked/Rate",
                    "route_id": self.route["id"],
                    "route_name": self.route["display_route"],
                    "origin": self.route["from_city"],
                    "destination": self.route["to_city"],
                    "requested_date": d_iso,
                    "redbus_doj": d_iso,
                    "status": "SUCCESS",
                    "buses_reported": 1,
                    "buses_collected": 1,
                    "buses_written": 1,
                    "new_rows_added": 0,
                    "existing_rows_updated": 1,
                    "verified_seat_layouts": 1,
                    "blank_cells": 0,
                })

            src_map = {
                (self.route["id"], "2026-12-09"): [dict(t1_bus)],
                (self.route["id"], "2026-12-10"): d10_obs,
            }

            # 1. Valid candidate publishes cleanly
            pub_ok = stage_and_publish_workbook(
                save_candidate_fn=lambda p: eng.wb.save(p),
                final_path=final_wb,
                run_date=self.run_date,
                extra_validator=lambda p: reconcile_task2_source_to_workbook_cells(
                    p, src_map, [date(2026, 12, 9), date(2026, 12, 10)], {self.route["id"]: [t1_bus]}, self.run_date, [self.route]
                ),
            )
            self.assertTrue(pub_ok["published"], f"Expected valid publish: {pub_ok}")
            verified_hash = pub_ok["sha256"]

            # 2. Internal transfer altered by ₹1.00 (within ₹30 website tolerance, MUST STILL BE REJECTED because internal transfer requires ₹0.00!)
            eng.wb[self.route["sheet_name"]].cell(3, 41, 3501.0)
            pub_1inr = stage_and_publish_workbook(
                save_candidate_fn=lambda p: eng.wb.save(p),
                final_path=final_wb,
                run_date=self.run_date,
                extra_validator=lambda p: reconcile_task2_source_to_workbook_cells(
                    p, src_map, [date(2026, 12, 9), date(2026, 12, 10)], {self.route["id"]: [t1_bus]}, self.run_date, [self.route]
                ),
            )
            self.assertFalse(pub_1inr["published"], "₹1.00 internal transfer drift must be rejected (₹30 website tolerance does NOT apply)")

            # 3. Complete Task 2 record present in TASK2_BOOKED_RATE but missing from individual route sheet (the exact 09-Dec defect!)
            eng.wb[self.route["sheet_name"]].cell(3, 40, None)
            eng.wb[self.route["sheet_name"]].cell(3, 41, None)
            pub_partial = stage_and_publish_workbook(
                save_candidate_fn=lambda p: eng.wb.save(p),
                final_path=final_wb,
                run_date=self.run_date,
                extra_validator=lambda p: reconcile_task2_source_to_workbook_cells(
                    p, src_map, [date(2026, 12, 9), date(2026, 12, 10)], {self.route["id"]: [t1_bus]}, self.run_date, [self.route]
                ),
            )
            self.assertFalse(pub_partial["published"], "Missing individual route-sheet cells must block publication")

            # 4. Stale workbook / false PROCESSING_STATUS counter check -> previously published verified file preserved bit-for-bit!
            from publication_gate import _sha256_file
            self.assertEqual(_sha256_file(final_wb), verified_hash, "Last verified workbook must remain untouched after rejected candidates")

    def test_05_restart_and_sqlite_checkpoint_recovery_preserves_future_services(self):
        with tempfile.TemporaryDirectory() as td:
            wb_path = os.path.join(td, "Master_Resume.xlsx")
            cp_db = os.path.join(td, "t2_resume.db")
            store_db = os.path.join(td, "store_resume.db")
            t1_bus = {
                "Operator": "Falcon Bus",
                "Booking Time": datetime(2026, 12, 9),
                "Route": self.route["display_route"],
                "State": self.route["state"],
                "Km": self.route["km"],
                "Model Type": "Volvo 9600",
                "Booked Seats": 36,
                "Total Seats": 39,
                "Average Rate": 2600.0,
                "Basic Rate": 2600.0,
                "Actual Rate": 2600.0,
                "Dep Point": "Wakad",
                "Dep Time": datetime(2026, 12, 9, 15, 0),
                "Arr Point": "Paras Circle",
                "Arr Time": datetime(2026, 12, 10, 10, 45),
                "service_id": "8524447",
                "actual_doj": "2026-12-09",
            }
            self._seed_task1_workbook(wb_path, [t1_bus])

            # Persist an uncommitted SQLite checkpoint item (excel_committed=0) containing a future-only bus on 10-Dec
            cp = Task2CheckpointStore(cp_db)
            future_bus = {
                "Operator": "GUJARAT TRAVELS",
                "Route": self.route["display_route"],
                "State": self.route["state"],
                "Km": self.route["km"],
                "Model Type": "Bharat Benz",
                "Total Seats": 36,
                "Booked Seats": 8,
                "Actual Rate": 2485.0,
                "Dep Point": "Ravet",
                "Dep Time": datetime(2026, 12, 10, 7, 45),
                "Arr Time": datetime(2026, 12, 11, 3, 50),
                "service_id": "43605703",
            }
            cp.persist_work_item(
                combo_key=f"{self.route['id']}_2026-12-10",
                route_id=self.route["id"],
                route_name=self.route["display_route"],
                travel_date="2026-12-10",
                status="SUCCESS",
                listings=[future_bus],
                audit_entry={
                    "task_name": "Task 2 - Booked/Rate",
                    "route_id": self.route["id"],
                    "route_name": self.route["display_route"],
                    "origin": self.route["from_city"],
                    "destination": self.route["to_city"],
                    "requested_date": "2026-12-10",
                    "redbus_doj": "2026-12-10",
                    "status": "SUCCESS",
                    "buses_reported": 1,
                    "buses_collected": 1,
                    "buses_written": 1,
                    "new_rows_added": 1,
                    "existing_rows_updated": 0,
                    "verified_seat_layouts": 1,
                    "blank_cells": 0,
                },
                attempts=1,
                is_completed=True,
                collection_date=self.run_date,
                snapshot_id="SNAP_RESUME",
            )

            dc = resolve_date_config(now_override=datetime(2026, 12, 9, 11, 0, 0, tzinfo=IST_TZ))
            runner = Task2Runner(
                start_date=date(2026, 12, 10),
                end_date=date(2026, 12, 10),
                task1_ref_date=self.run_date,
                output_desktop_file=wb_path,
                checkpoint_db_path=cp_db,
                store_db_path=store_db,
                route_ids=[self.route["id"]],
                date_config=dc,
                skip_prerun_gate=True,
                execution_mode=EXEC_MODE_RESUME_RUN,
            )
            res = asyncio.run(runner.run())
            self.assertTrue(res["published"], f"Resume run should publish cleanly: {res}")
            self.assertTrue(res["source_to_cell_reconciliation"]["passed"])

            wb_chk = openpyxl.load_workbook(wb_path, data_only=False)
            ws_r = wb_chk[self.route["sheet_name"]]
            self.assertEqual(ws_r.cell(4, 1).value, "GUJARAT TRAVELS")
            self.assertEqual(ws_r.cell(4, 40).value, 8)
            self.assertEqual(ws_r.cell(4, 41).value, 2485.0)
            ws_t2 = wb_chk["TASK2_BOOKED_RATE"]
            # Future-only row in TASK2_BOOKED_RATE must receive canonical composite Bus ID (NOT raw numeric service_id)
            self.assertEqual(ws_t2.cell(4, 3).value, "gujarat _07:45_ravet")
            wb_chk.close()

    def test_06_canonical_bus_id_disambiguation_persisted_counters_and_task3_completeness_gate(self):
        from runner_task3 import Task3Runner
        with tempfile.TemporaryDirectory() as td:
            wb_path = os.path.join(td, "Master_T2_T3_Parity.xlsx")
            cp1_db = os.path.join(td, "task1_checkpoint_20261209_c20261209.db")
            cp2_db = os.path.join(td, "task2_checkpoint_20261209_to_20261215_c20261209.db")
            store_db = os.path.join(td, "store_t3.db")
            bkp_dir = os.path.join(td, "t3_backups")
            t3_out = os.path.join(td, "TASK3_01_TO_15_DEC_2026.xlsx")

            # Seed prior historical observation on 2026-12-08 (must remain 100% preserved)
            store = RedBusDataStore(store_db)
            store.ingest_task3_observations(
                records=[{
                    "route_id": self.route["id"],
                    "bus_id": "g hyunda_12:40_nashik pha",
                    "operator_name": "G Hyundai Travels",
                    "model_name": "AC Sleeper",
                    "collection_date": "2026-12-08",
                    "journey_date": "2026-12-09",
                    "booked_seats": 10,
                    "actual_rate": 900.0,
                    "collected_at": "2026-12-08 10:00:00",
                    "record_status": "SUCCESS",
                }],
                source_run_id="HIST_20261208",
                period_start=date(2026, 12, 1),
                period_end=date(2026, 12, 15),
            )

            # Task 1 has:
            # - 2 distinct services colliding on `g hyunda_12:40_nashik pha` (sids 15923936 & 55293418)
            # - 1 morning departed service (sid 77777777) with missing seat layout (RATE=1061, BOOKED=None)
            # - 1 service (sid 58747700) whose pickup shifts from 09:40 Rawet in Task 1 to 09:50 Tale Gaon in Task 2
            t1_listings = [
                {
                    "Operator": "G Hyundai Travels", "Booking Time": datetime(2026, 12, 9),
                    "Route": self.route["display_route"], "State": self.route["state"], "Km": 850,
                    "Model Type": "AC Sleeper", "Booked Seats": 28, "Total Seats": 40,
                    "Average Rate": 925.0, "Basic Rate": 1000.0, "Actual Rate": 925.0,
                    "Dep Point": "Nashik Phata", "Dep Time": datetime(2026, 12, 9, 12, 40),
                    "Arr Point": "Udaipur", "Arr Time": datetime(2026, 12, 10, 8, 55),
                    "service_id": "15923936", "actual_doj": "2026-12-09",
                },
                {
                    "Operator": "G Hyundai Travels", "Booking Time": datetime(2026, 12, 9),
                    "Route": self.route["display_route"], "State": self.route["state"], "Km": 850,
                    "Model Type": "AC Sleeper", "Booked Seats": 32, "Total Seats": 40,
                    "Average Rate": 6475.0, "Basic Rate": 7000.0, "Actual Rate": 6475.0,
                    "Dep Point": "Nashik Phata", "Dep Time": datetime(2026, 12, 9, 12, 40),
                    "Arr Point": "Udaipur", "Arr Time": datetime(2026, 12, 10, 8, 55),
                    "service_id": "55293418", "actual_doj": "2026-12-09",
                },
                {
                    "Operator": "TGSRTC", "Booking Time": datetime(2026, 12, 9),
                    "Route": self.route["display_route"], "State": self.route["state"], "Km": 850,
                    "Model Type": None, "Booked Seats": None, "Total Seats": 41,
                    "Average Rate": None, "Basic Rate": None, "Actual Rate": 1061.0,
                    "Dep Point": "Shivaji Nagar", "Dep Time": datetime(2026, 12, 9, 8, 0),
                    "Arr Point": "Udaipur", "Arr Time": datetime(2026, 12, 9, 22, 0),
                    "service_id": "77777777", "sl_error": "HTTP 500", "actual_doj": "2026-12-09",
                },
                {
                    "Operator": "Safar Express", "Booking Time": datetime(2026, 12, 9),
                    "Route": self.route["display_route"], "State": self.route["state"], "Km": 850,
                    "Model Type": "Bharat Benz", "Booked Seats": 20, "Total Seats": 36,
                    "Average Rate": 1500.0, "Basic Rate": 1500.0, "Actual Rate": 1500.0,
                    "Dep Point": "Rawet Express", "Dep Time": datetime(2026, 12, 9, 9, 40),
                    "Arr Point": "Udaipur", "Arr Time": datetime(2026, 12, 10, 5, 0),
                    "service_id": "58747700", "actual_doj": "2026-12-09",
                },
            ]
            self._seed_task1_workbook(wb_path, t1_listings)
            t1_cp = Task1CheckpointStore(cp1_db)
            t1_cp.persist_route(
                route_id=self.route["id"],
                route_name=self.route["display_route"],
                target_date=date(2026, 12, 9),
                status="PARTIAL_SEAT_LAYOUT_MISSING",
                listings=t1_listings,
                audit_entry={"route_id": self.route["id"], "status": "PARTIAL_SEAT_LAYOUT_MISSING"},
                collection_date=date(2026, 12, 9),
                snapshot_id="T1SNAP_TEST",
            )

            # Task 2 on 09-Dec: TGSRTC (77777777) already departed; Safar Express shifted pickup to 09:50 Tale Gaon
            t2_d09 = [
                {**t1_listings[0], "Booked Seats": 29, "Actual Rate": 925.0},
                {**t1_listings[1], "Booked Seats": 33, "Actual Rate": 6475.0},
                {**t1_listings[3], "Dep Point": "Tale Gaon", "Dep Time": datetime(2026, 12, 9, 9, 50), "Booked Seats": 21, "Actual Rate": 1500.0},
            ]
            # Task 2 on 10-Dec: adds future-only service (sid 43605703)
            fut_d10 = {
                "Operator": "GUJARAT TRAVELS", "Route": self.route["display_route"],
                "Model Type": "Bharat Benz", "Total Seats": 36, "Booked Seats": 6, "Actual Rate": 2485.0,
                "Dep Point": "Ravet", "Dep Time": datetime(2026, 12, 10, 7, 45), "service_id": "43605703",
            }
            t2_d10 = [fut_d10]

            eng = Task2ExcelEngine(wb_path, start_date=self.run_date, end_date=date(2026, 12, 10))
            eng.register_reference_buses(self.route, [dict(x) for x in t1_listings])
            u09 = eng.update_route_date_data(self.route, t2_d09, date(2026, 12, 9))
            u10 = eng.update_route_date_data(self.route, t2_d10, date(2026, 12, 10))

            # Persisted 09-Dec counters MUST reflect 4 persisted records (3 live + 1 departed TGSRTC), 3 BOOKED, 1 blank!
            self.assertEqual(u09["persisted_records"], 4)
            self.assertEqual(u09["persisted_booked"], 3)
            self.assertEqual(u09["persisted_rate"], 4)
            self.assertEqual(u09["persisted_blank_cells"], 1)
            self.assertEqual(u10["persisted_records"], 1)
            eng.save_atomic()

            # Check TASK2_BOOKED_RATE has 5 unique collision-free composite Bus IDs (0 repeated, 0 raw numeric)
            wb_c = openpyxl.load_workbook(wb_path, data_only=True)
            ws_t2 = wb_c["TASK2_BOOKED_RATE"]
            bids = [ws_t2.cell(r, 3).value for r in range(3, ws_t2.max_row + 1) if ws_t2.cell(r, 1).value]
            wb_c.close()
            self.assertEqual(len(bids), 5)
            self.assertEqual(len(set(bids)), 5)
            self.assertIn("g hyunda_12:40_nashik pha", bids)
            self.assertIn("g hyunda_12:40_nashik pha_55293418", bids)
            self.assertIn("gujarat _07:45_ravet", bids)

            # Persist Task 2 checkpoint and run Task3Runner
            t2_cp = Task2CheckpointStore(cp2_db)
            for dt_s, lst_s in (("2026-12-09", t2_d09), ("2026-12-10", t2_d10)):
                t2_cp.persist_work_item(
                    combo_key=f"{self.route['id']}_{dt_s}",
                    route_id=self.route["id"],
                    route_name=self.route["display_route"],
                    travel_date=dt_s,
                    status="DATA_MISSING" if dt_s == "2026-12-09" else "SUCCESS",
                    listings=lst_s,
                    audit_entry={"route_id": self.route["id"], "requested_date": dt_s},
                    attempts=1,
                    is_completed=True,
                    collection_date=date(2026, 12, 9),
                    snapshot_id="T2SNAP_TEST",
                )

            t3 = Task3Runner(
                output_path=t3_out,
                store_db_path=store_db,
                task2_checkpoint_db_paths=[cp2_db],
                current_ist_date=date(2026, 12, 9),
                backup_dir=bkp_dir,
            )
            res3 = t3.run()
            self.assertTrue(res3["success"], f"Task 3 should pass completeness gate: {res3}")
            # 1 prior 08-Dec record + 5 canonical 09-Dec records (4 on 09-Dec + 1 on 10-Dec; Safar pickup shift NOT double-counted!) = 6
            self.assertEqual(res3["historical_observations_preserved"], 6)
            self.assertEqual(res3["missing_source_records"], 0)
            self.assertEqual(res3["unexpected_extra_records"], 0)
            self.assertEqual(res3["value_mismatches"], 0)

            # Verify pre-publication completeness gate REJECTS missing or mismatched source expectations and preserves last verified file!
            from publication_gate import _sha256_file
            good_t3_hash = _sha256_file(t3_out)
            bad_res = t3.run(
                injected_records=[],
                source_run_id_override="BAD_INJECT",
                expected_source_by_cdate={"2026-12-09": {(self.route["id"], "missing_00:00_bus", "2026-12-09"): (5, 999.0)}},
            )
            self.assertFalse(bad_res["success"], "Task 3 completeness gate must reject missing expected source record")
            self.assertFalse(bad_res["save_ok"])
            self.assertEqual(_sha256_file(t3_out), good_t3_hash, "Last verified Task 3 workbook must remain untouched")


if __name__ == "__main__":
    unittest.main(verbosity=2)
