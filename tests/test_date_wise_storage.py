import unittest
import os
import sys
import shutil
from datetime import date, datetime, timedelta
import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from paths import MASTER_WORKBOOK
from excel_engine_task1 import Task1ExcelEngine


class TestDateWiseStorage(unittest.TestCase):

    def setUp(self):
        self.test_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "test_data_date_storage")
        os.makedirs(self.test_dir, exist_ok=True)
        self.output_wb_path = os.path.join(self.test_dir, "test_date_storage.xlsx")
        self.master_ref = str(MASTER_WORKBOOK)

        # Create a fresh test copy
        if os.path.exists(self.output_wb_path):
            os.remove(self.output_wb_path)

        self.engine = Task1ExcelEngine(
            master_path=self.master_ref,
            output_path=self.output_wb_path,
            project_master_path=os.path.join(self.test_dir, "master_test.xlsx"),
        )

        # Seed initial date blocks for 23-Oct and 24-Oct in PUNE HYDRABAD if not present
        ws = self.engine.wb["PUNE HYDRABAD "]
        blocks = self.engine._find_date_blocks(ws)
        if not any(b["date"] == date(2026, 10, 23) for b in blocks):
            seed_23 = [{
                "Operator": "Seed Travels 23",
                "Booking Time": datetime(2026, 10, 23, 0, 0),
                "Route": "Pune - Hyderabad",
                "State": "Telangana",
                "Km": 560,
                "Model Type": "Sleeper",
                "Booked Seats": 15,
                "Total Seats": 40,
                "Average Rate": 1200,
                "Basic Rate": 1300,
                "Actual Rate": 1150,
                "Dep Point": "Swargate",
                "Dep Time": datetime(2026, 10, 23, 19, 0),
                "Arr Point": "MGBS",
                "Arr Time": datetime(2026, 10, 24, 7, 0),
                "Washroom": "Yes",
                "Bus Routes": "Pune > Hyderabad",
            }]
            self.engine.update_route_listings("PUNE HYDRABAD ", seed_23, date(2026, 10, 23))

        blocks = self.engine._find_date_blocks(ws)
        if not any(b["date"] == date(2026, 10, 24) for b in blocks):
            seed_24 = [{
                "Operator": "Seed Travels 24",
                "Booking Time": datetime(2026, 10, 24, 0, 0),
                "Route": "Pune - Hyderabad",
                "State": "Telangana",
                "Km": 560,
                "Model Type": "Sleeper",
                "Booked Seats": 20,
                "Total Seats": 40,
                "Average Rate": 1400,
                "Basic Rate": 1500,
                "Actual Rate": 1350,
                "Dep Point": "Swargate",
                "Dep Time": datetime(2026, 10, 24, 20, 0),
                "Arr Point": "MGBS",
                "Arr Time": datetime(2026, 10, 25, 8, 0),
                "Washroom": "Yes",
                "Bus Routes": "Pune > Hyderabad",
            }]
            self.engine.update_route_listings("PUNE HYDRABAD ", seed_24, date(2026, 10, 24))

    def tearDown(self):
        if hasattr(self, "engine") and hasattr(self.engine, "wb"):
            try:
                self.engine.wb.close()
            except Exception:
                pass
        if os.path.exists(self.test_dir):
            try:
                shutil.rmtree(self.test_dir)
            except Exception:
                pass

    def test_01_reject_mismatched_redbus_doj(self):
        """Requirement 1 & 7: Reject listings whose returned doj differs from requested date."""
        target_date = date(2026, 10, 24)
        mismatched_listings = [
            {
                "Operator": "Test Operator A",
                "Booking Time": datetime(2026, 10, 25, 0, 0),  # 25 instead of 24
                "Route": "Pune - Hyderabad",
                "State": "Telangana",
                "Km": 560,
                "Model Type": "Volvo",
                "Booked Seats": 10,
                "Total Seats": 40,
                "Dep Point": "Wakad",
                "Dep Time": datetime(2026, 10, 25, 18, 0),
            },
            {
                "Operator": "Test Operator B",
                "Booking Time": datetime(2026, 10, 24, 0, 0),
                "doj_mismatch": True,  # Tagged with mismatch
                "actual_doj": "2026-10-23",
                "Route": "Pune - Hyderabad",
                "State": "Telangana",
                "Km": 560,
                "Model Type": "Normal",
                "Booked Seats": 5,
                "Total Seats": 30,
                "Dep Point": "Swargate",
                "Dep Time": datetime(2026, 10, 24, 20, 0),
            },
        ]

        sheet_name = "PUNE HYDRABAD "
        ws = self.engine.wb[sheet_name]
        initial_max_row = ws.max_row

        res = self.engine.update_route_listings(sheet_name, mismatched_listings, target_date)
        self.assertEqual(res["written"], 0)
        self.assertEqual(res["rejected_mismatches"], 2)
        self.assertEqual(res["new_rows"], 0)
        self.assertEqual(ws.max_row, initial_max_row, "No rows should be added for rejected listings")

    def test_02_correct_date_block_selection_and_updates(self):
        """Requirement 2, 3 & 5: Ensure 24-Oct writes update only 24-Oct rows, and 25-Oct writes update 25-Oct."""
        sheet_name = "PUNE HYDRABAD "
        ws = self.engine.wb[sheet_name]

        # Locate 24-Oct block in existing sheet
        blocks = self.engine._find_date_blocks(ws)
        b24 = next((b for b in blocks if b["date"] == date(2026, 10, 24)), None)
        self.assertIsNotNone(b24, "2026-10-24 block should exist in PUNE HYDRABAD")

        # Pick a bus in 24-Oct block to update
        target_row = b24["start_row"]
        op_name = ws.cell(target_row, 1).value
        dep_pt = ws.cell(target_row, 15).value
        dep_tm = ws.cell(target_row, 16).value

        update_listing = [{
            "Operator": op_name,
            "Booking Time": datetime(2026, 10, 24, 0, 0),
            "Route": "Pune - Hyderabad",
            "State": "Telangana",
            "Km": 560,
            "Model Type": "Volvo 9600",
            "Booked Seats": 39,
            "Total Seats": 40,
            "Average Rate": 1500,
            "Basic Rate": 1600,
            "Actual Rate": 1450,
            "Dep Point": dep_pt,
            "Dep Time": dep_tm,
            "Arr Point": ws.cell(target_row, 17).value,
            "Arr Time": ws.cell(target_row, 18).value,
            "Washroom": "Yes",
            "Bus Routes": "Pune > Solapur > Hyderabad",
        }]

        max_row_before = ws.max_row
        res = self.engine.update_route_listings(sheet_name, update_listing, date(2026, 10, 24))

        self.assertEqual(res["existing_updated"], 1)
        self.assertEqual(res["new_rows"], 0)
        self.assertEqual(ws.max_row, max_row_before, "Updating existing bus must not append new rows")
        self.assertEqual(ws.cell(target_row, 7).value, 39, "Booked seats should be updated to 39")
        self.assertEqual(ws.cell(target_row, 13).value, 1450, "Actual rate should be updated to 1450")

    def test_03_new_date_block_creation(self):
        """Requirement 5: If date block does not exist, create correctly labelled date block following layout."""
        sheet_name = "PUNE HYDRABAD "
        ws = self.engine.wb[sheet_name]
        blocks_before = self.engine._find_date_blocks(ws)
        last_row_before = max(max(b["rows"]) for b in blocks_before) if blocks_before else 3

        new_date = date(2026, 10, 26)  # Date does not exist in initial template
        new_listings = [
            {
                "Operator": "Nov 26 Special Express",
                "Booking Time": datetime(2026, 10, 26, 0, 0),
                "Route": "Pune - Hyderabad",
                "State": "Telangana",
                "Km": 560,
                "Model Type": "Tata/Benz",
                "Booked Seats": 20,
                "Total Seats": 45,
                "Average Rate": 1100,
                "Basic Rate": 1200,
                "Actual Rate": 1050,
                "Dep Point": "Katraj",
                "Dep Time": datetime(2026, 10, 26, 21, 30),
                "Arr Point": "MGBS",
                "Arr Time": datetime(2026, 10, 27, 8, 30),
                "Washroom": "No",
                "Bus Routes": "Pune > Hyderabad",
            }
        ]

        res = self.engine.update_route_listings(sheet_name, new_listings, new_date)
        self.assertEqual(res["new_rows"], 1)
        self.assertEqual(res["existing_updated"], 0)

        # Verify new block exists and is properly separated
        blocks = self.engine._find_date_blocks(ws)
        b26 = next((b for b in blocks if b["date"] == new_date), None)
        self.assertIsNotNone(b26, "New date block for 2026-10-26 should be discovered")
        self.assertGreater(b26["start_row"], last_row_before)

        # Check separator row before new block
        sep_row = b26["start_row"] - 1
        self.assertIsNone(ws.cell(sep_row, 1).value, "Separator row before new block should have no operator")
        self.assertIsNone(ws.cell(sep_row, 2).value, "Separator row before new block should have no booking time")

        # Verify fields in created row
        r_idx = b26["start_row"]
        self.assertEqual(ws.cell(r_idx, 1).value, "Nov 26 Special Express")
        self.assertEqual(ws.cell(r_idx, 2).value.date(), new_date)
        self.assertEqual(ws.cell(r_idx, 6).value, "Tata/Benz")
        self.assertEqual(ws.cell(r_idx, 7).value, 20)
        self.assertEqual(ws.cell(r_idx, 8).value, 45)

    def test_04_duplicate_prevention_within_same_route_and_date(self):
        """Requirement 5: Duplicate listings within the same route and date must be deduplicated."""
        sheet_name = "PUNE BENGLURU"
        ws = self.engine.wb[sheet_name]
        target_date = date(2026, 10, 24)

        bus = {
            "Operator": "Eagle Mega Travels",
            "Booking Time": datetime(2026, 10, 24, 0, 0),
            "Route": "Pune - Bengaluru",
            "State": "Karnataka",
            "Km": 840,
            "Model Type": "Volvo",
            "Booked Seats": 18,
            "Total Seats": 40,
            "Average Rate": 2000,
            "Basic Rate": 2200,
            "Actual Rate": 1950,
            "Dep Point": "Swargate",
            "Dep Time": datetime(2026, 10, 24, 16, 0),
            "Arr Point": "Majestic",
            "Arr Time": datetime(2026, 10, 25, 9, 0),
            "Washroom": "Yes",
            "Bus Routes": "Pune > Kolhapur > Belagavi > Bengaluru",
        }

        # First insert
        res1 = self.engine.update_route_listings(sheet_name, [bus], target_date)
        max_row_after_first = ws.max_row

        # Second insert with updated rate
        bus_updated = dict(bus)
        bus_updated["Booked Seats"] = 22
        bus_updated["Actual Rate"] = 1800
        res2 = self.engine.update_route_listings(sheet_name, [bus_updated], target_date)

        self.assertEqual(res2["existing_updated"], 1)
        self.assertEqual(res2["new_rows"], 0)
        self.assertEqual(ws.max_row, max_row_after_first, "Duplicate bus must not increase row count")

    def test_05_preventing_cross_date_writes(self):
        """Requirement 4 & 5: Writing to Date B must never alter or append inside Date A's block."""
        sheet_name = "PUNE HYDRABAD "
        ws = self.engine.wb[sheet_name]

        blocks_initial = self.engine._find_date_blocks(ws)
        b23_init = next(b for b in blocks_initial if b["date"] == date(2026, 10, 23))

        # Record snapshot of all values in 2026-10-23 block
        snap_23 = [
            [ws.cell(r, c).value for c in range(1, 22)]
            for r in b23_init["rows"]
        ]

        # Write to 2026-10-24
        bus_24 = {
            "Operator": "New Bus Oct 24 Only",
            "Booking Time": datetime(2026, 10, 24, 0, 0),
            "Route": "Pune - Hyderabad",
            "State": "Telangana",
            "Km": 560,
            "Model Type": "Volvo",
            "Booked Seats": 10,
            "Total Seats": 40,
            "Dep Point": "Swargate",
            "Dep Time": datetime(2026, 10, 24, 22, 0),
        }
        self.engine.update_route_listings(sheet_name, [bus_24], date(2026, 10, 24))

        # Verify 2026-10-23 rows were completely untouched
        for idx, r in enumerate(b23_init["rows"]):
            current_vals = [ws.cell(r, c).value for c in range(1, 22)]
            self.assertEqual(current_vals, snap_23[idx], f"Row {r} in 2026-10-23 was modified by 2026-10-24 write!")


if __name__ == "__main__":
    unittest.main()
