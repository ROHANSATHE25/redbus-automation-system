import unittest
from datetime import date, datetime
import openpyxl
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from excel_engine import RedBusExcelEngine
from config import ROUTES_40


class TestExcelEngine(unittest.TestCase):

    def setUp(self):
        self.test_output = os.path.join(os.path.dirname(os.path.abspath(__file__)), "test_engine_temp.xlsx")
        if os.path.exists(self.test_output):
            try:
                os.remove(self.test_output)
            except Exception:
                pass

    def tearDown(self):
        if os.path.exists(self.test_output):
            try:
                os.remove(self.test_output)
            except Exception:
                pass

    def test_initialization_and_conflicts(self):
        engine = RedBusExcelEngine(self.test_output)
        wb = engine.wb

        # 1. Total sheets check: 40 routes + ONWARD + RETURN + PROCESSING_STATUS = 43 sheets
        self.assertEqual(len(wb.sheetnames), 43, f"Expected 43 sheets, got {len(wb.sheetnames)}: {wb.sheetnames}")
        self.assertIn("ONWARD", wb.sheetnames)
        self.assertIn("RETURN", wb.sheetnames)
        self.assertIn("PROCESSING_STATUS", wb.sheetnames)

        # 2. Check all 40 routes are present
        for r in ROUTES_40:
            self.assertIn(r["sheet_name"], wb.sheetnames, f"Sheet {r['sheet_name']} missing!")

        # 3. Check conflict resolution on HYDRABAD TO PUNE and AHEMDABAD TO PUNE
        # In RETURN reference, HYDRABAD TO PUNE has max_col=99 (has date blocks).
        ws_hp = wb["HYDRABAD TO PUNE "]
        self.assertGreater(ws_hp.max_column, 21, "HYDRABAD TO PUNE must have date blocks from RETURN workbook")
        ws_ap = wb["  AHEMDABAD TO PUNE"]
        self.assertGreater(ws_ap.max_column, 21, "AHEMDABAD TO PUNE must have date blocks from RETURN workbook")

        # 4. Check conflict reports logged (if any)
        self.assertTrue(isinstance(engine.conflicts_reported, list))
        print("Logged conflicts:", engine.conflicts_reported)

    def test_write_and_update_route_data(self):
        engine = RedBusExcelEngine(self.test_output)
        sheet_name = "PUNE HYDRABAD "
        travel_date = date(2026, 10, 23)

        mock_bus_1 = {
            "Operator": "Test Operator Alpha",
            "Booking Time": datetime(2026, 10, 23),
            "Route": "Pune - Hyderabad",
            "State": "Telangana",
            "Km": 563,
            "Model Type": "Volvo 9600",
            "Total Seats": 36,
            "Average Rate": 1500,
            "Basic Rate": 1600,
            "Actual Rate": 1400,
            "Dep Point": "Wakad",
            "Dep Time": datetime(2026, 10, 23, 19, 30),
            "Arr point": "Lakdikapul",
            "Arr Time": datetime(2026, 10, 24, 7, 30),
            "Washroom": "Yes",
            "Bus Routes": None,
            "Booked Seats": 12,
            "Date Rate": 1400.0,
            "Has Seat Layout": True,
        }

        # First write: should append a new row
        res1 = engine.update_route_date_data(sheet_name, [mock_bus_1], travel_date)
        self.assertEqual(res1["new_rows_added"], 1)
        self.assertEqual(res1["existing_updated"], 0)
        self.assertEqual(res1["buses_written"], 1)

        # Second write with same bus: should update existing row without adding new row
        mock_bus_1_updated = dict(mock_bus_1)
        mock_bus_1_updated["Booked Seats"] = 15
        mock_bus_1_updated["Date Rate"] = 1350.0

        res2 = engine.update_route_date_data(sheet_name, [mock_bus_1_updated], travel_date)
        self.assertEqual(res2["new_rows_added"], 0)
        self.assertEqual(res2["existing_updated"], 1)
        self.assertEqual(res2["buses_written"], 1)

        # Verify values in sheet
        ws = engine.wb[sheet_name]
        b_col, r_col = engine.find_or_add_date_pair(ws, travel_date)
        self.assertEqual(ws.cell(ws.max_row, b_col).value, 15)
        self.assertEqual(ws.cell(ws.max_row, r_col).value, 1350.0)

        # Test atomic save
        engine.record_audit_entry({
            "route_name": "Pune - Hyderabad",
            "origin": "Pune",
            "destination": "Hyderabad",
            "requested_date": travel_date,
            "redbus_doj": "2026-10-23",
            "status": "SUCCESS",
            "buses_reported": 1,
            "buses_collected": 1,
            "buses_written": 1,
            "new_rows_added": 1,
            "existing_updated": 0,
            "verified_seat_layouts": 1,
            "blank_cells": 0,
            "error_details": "",
            "timestamp": "2026-10-23 15:00:00",
        })
        engine.save_atomic()
        self.assertTrue(os.path.exists(self.test_output))

        # Reopen and check PROCESSING_STATUS and ONWARD summary
        wb_check = openpyxl.load_workbook(self.test_output, read_only=False)
        ws_status = wb_check["PROCESSING_STATUS"]
        self.assertEqual(ws_status.cell(1, 1).value, "Route Name")
        self.assertEqual(ws_status.cell(2, 1).value, "Pune - Hyderabad")
        self.assertEqual(ws_status.cell(2, 6).value, "SUCCESS")

        # Check ONWARD summary for 23-Oct: Test Operator Alpha should be in OTHER row (Row 27)
        ws_onward = wb_check["ONWARD"]
        col_23oct = 19  # Col 19 is 2026-10-23
        other_val = ws_onward.cell(27, col_23oct).value
        self.assertIsNotNone(other_val, "OTHER row should be populated for 23-Oct")
        self.assertGreaterEqual(other_val, 1)
        wb_check.close()


if __name__ == "__main__":
    unittest.main()
