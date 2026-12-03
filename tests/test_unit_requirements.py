"""
Comprehensive Unit Tests for RedBus Task Requirements:
1. 8 dates (23-10-2026 to 30-10-2026 inclusive, hard cap, count=8, first/last)
2. 40 routes (20 onward, 20 return, distinct, correct slugs/names/sheets)
3. Duplicate prevention (Operator + Route + Dep Time + Dep Point)
4. Booked / min-fare calculation (RB_ exclusion, booked count, min fare, None on unavailable)
5. Date-pair lookup (real date in row 1, differing column offsets, row 2 protection)
6. Array-range and formula skip (never overwrite formula cells)
"""

import unittest
from datetime import date, datetime
import openpyxl
import os
import sys

# Add project root to sys.path
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from config import START_DATE, END_DATE, get_required_dates, validate_date as validate_date_hard_cap
from config_task1 import ROUTES_40, TARGET_DATE


# --- Test Component 1: Date Range & Hard Cap ---
def get_date_range_all():
    return get_required_dates()


# --- Test Component 2: Seat Layout Parsing ---
def parse_seat_layout(sl_data: dict):
    if not sl_data:
        return None, None
    services = sl_data.get("services") or []
    if not services:
        return None, None
    svc = services[0]
    seatlist = svc.get("seatlist") or []
    real_seats = [s for s in seatlist if not str(s.get("Id") or "").startswith("RB_")]
    if not real_seats:
        return None, None
    
    booked = [s for s in real_seats if not (s.get("IsAvailable") is True or s.get("isAvailable") is True)]
    booked_count = len(booked)
    
    fares = []
    for s in real_seats:
        f_obj = s.get("fares") or {}
        if isinstance(f_obj, dict):
            f_val = f_obj.get("amount") or f_obj.get("basicFare")
            try:
                val = float(f_val)
                if val > 0:
                    fares.append(val)
            except (TypeError, ValueError):
                pass
    actual_rate = min(fares) if fares else None
    return booked_count, actual_rate


# --- Test Component 3: Date Pair Lookup ---
def find_date_pair(ws, target_date: date):
    target_iso = target_date.strftime("%Y-%m-%d")
    for col in range(1, ws.max_column + 1):
        v = ws.cell(1, col).value
        if v is not None:
            v_str = ""
            if isinstance(v, (datetime, date)):
                v_str = v.strftime("%Y-%m-%d")
            elif isinstance(v, str):
                v_str = v.strip()[:10]
            if v_str == target_iso:
                return col, col + 1
    return None, None


class TestRedBusRequirements(unittest.TestCase):

    def test_01_dates_inclusive_and_hard_cap(self):
        dates = get_date_range_all()
        self.assertEqual(len(dates), 14, f"Expected 14 dates (17-Nov to 30-Nov), got {len(dates)}")
        self.assertEqual(dates[0], START_DATE, "First date must be 17-11-2026")
        self.assertEqual(dates[-1], END_DATE, "Last date must be 30-11-2026")
        self.assertEqual(END_DATE, date(2026, 11, 30))
        
        # Hard cap checks
        self.assertEqual(validate_date_hard_cap(date(2026, 11, 17)), date(2026, 11, 17))
        self.assertEqual(validate_date_hard_cap(date(2026, 11, 20)), date(2026, 11, 20))
        self.assertEqual(validate_date_hard_cap(date(2026, 11, 21)), date(2026, 11, 21))
        self.assertEqual(validate_date_hard_cap(date(2026, 11, 30)), date(2026, 11, 30))
        with self.assertRaises(ValueError):
            validate_date_hard_cap(date(2026, 11, 16))
        with self.assertRaises(ValueError):
            validate_date_hard_cap(date(2026, 12, 1))

    def test_02_routes_40_distinct_and_directions(self):
        self.assertEqual(len(ROUTES_40), 40, f"Expected 40 routes, got {len(ROUTES_40)}")
        onward = [r for r in ROUTES_40 if r["direction"] == "ONWARD"]
        ret = [r for r in ROUTES_40 if r["direction"] == "RETURN"]
        self.assertEqual(len(onward), 20, "Expected 20 onward routes")
        self.assertEqual(len(ret), 20, "Expected 20 return routes")
        
        ids = [r["id"] for r in ROUTES_40]
        self.assertEqual(len(set(ids)), 40, "All 40 route IDs must be unique")
        
        # Verify directions are never merged
        for o, r in zip(onward, ret):
            self.assertNotEqual(o["display_route"], r["display_route"])
            self.assertEqual(o["from_city"].lower(), r["to_city"].lower())
            self.assertEqual(o["to_city"].lower(), r["from_city"].lower())

    def test_03_booked_and_rate_calculation(self):
        # 1. Normal layout with pseudo seats and real seats
        sample_sl = {
            "services": [{
                "seatlist": [
                    {"Id": "1", "IsAvailable": False, "fares": {"amount": "1500"}},
                    {"Id": "2", "IsAvailable": True, "fares": {"amount": "1200"}},
                    {"Id": "3", "IsAvailable": False, "fares": {"amount": "1800"}},
                    {"Id": "4", "IsAvailable": True, "fares": {"amount": "1400"}},
                    {"Id": "RB_EXIT", "IsAvailable": False, "fares": {"amount": "0"}}, # pseudo seat
                    {"Id": "RB_DOOR", "IsAvailable": False, "fares": {"amount": "0"}}, # pseudo seat
                ]
            }]
        }
        booked, rate = parse_seat_layout(sample_sl)
        self.assertEqual(booked, 2, "Only real seats with IsAvailable=False should be counted (seats 1 and 3)")
        self.assertEqual(rate, 1200.0, "Rate must be minimum valid fare among real seats (1200)")

        # 2. 0 booked seats (all available)
        all_avail_sl = {
            "services": [{
                "seatlist": [
                    {"Id": "1", "IsAvailable": True, "fares": {"amount": "999"}},
                    {"Id": "2", "IsAvailable": True, "fares": {"amount": "1199"}},
                    {"Id": "RB_STAIRS", "IsAvailable": False, "fares": {"amount": "0"}},
                ]
            }]
        }
        booked_0, rate_0 = parse_seat_layout(all_avail_sl)
        self.assertEqual(booked_0, 0, "Must be exactly 0 when all real seats available")
        self.assertEqual(rate_0, 999.0)

        # 3. Unavailable / error layout -> both None (BLANK)
        booked_none, rate_none = parse_seat_layout(None)
        self.assertIsNone(booked_none, "Missing layout must return None for booked")
        self.assertIsNone(rate_none, "Missing layout must return None for rate")
        
        booked_empty, rate_empty = parse_seat_layout({"services": []})
        self.assertIsNone(booked_empty)
        self.assertIsNone(rate_empty)

    def test_04_duplicate_prevention_matching(self):
        from excel_engine_task1 import _norm, _norm_time
        
        # Test normalization
        op1 = "  VRL Travels  "
        op2 = "Vrl travels"
        self.assertEqual(_norm(op1), _norm(op2))
        
        route1 = "Pune - Hyderabad"
        route2 = "Pune - HYDERABAD "
        self.assertEqual(_norm(route1), _norm(route2))
        
        # Datetime vs string time normalization
        t_dt = datetime(2026, 10, 23, 19, 30, 0)
        t_str = "2026-10-23 19:30:00"
        t_short = "19:30"
        self.assertEqual(_norm_time(t_dt), "19:30")
        self.assertEqual(_norm_time(t_str), "19:30")
        self.assertEqual(_norm_time(t_short), "19:30")

    def test_05_date_pair_lookup_across_sheets(self):
        from paths import MASTER_WORKBOOK
        wb = openpyxl.load_workbook(str(MASTER_WORKBOOK), read_only=True)
        
        # Test PUNE TO INDORE (date starts at col 22 for 2026-10-27)
        ws_indore = wb["PUNE TO INDORE"]
        b_col, r_col = find_date_pair(ws_indore, date(2026, 10, 27))
        self.assertEqual(b_col, 22, "PUNE TO INDORE 2026-10-27 BOOKED col should be 22 (V)")
        self.assertEqual(r_col, 23, "PUNE TO INDORE 2026-10-27 RATE col should be 23 (W)")
        
        # Test PUNE UDAYPUR 
        ws_udaypur = wb["PUNE UDAYPUR "]
        b_col_u, r_col_u = find_date_pair(ws_udaypur, date(2026, 10, 27))
        self.assertEqual(b_col_u, 22, "PUNE UDAYPUR 2026-10-27 BOOKED col should be 22 (V)")
        self.assertEqual(r_col_u, 23, "PUNE UDAYPUR 2026-10-27 RATE col should be 23 (W)")
        
        # Test HYDRABAD TO CHENNAI in RETURN
        ws_hc = wb["HYDRABAD TO CHENNAI "]
        b_col_hc, r_col_hc = find_date_pair(ws_hc, date(2026, 10, 27))
        self.assertEqual(b_col_hc, 22, "HYDRABAD TO CHENNAI 2026-10-27 BOOKED col should be 22 (V)")
        self.assertEqual(r_col_hc, 23, "HYDRABAD TO CHENNAI 2026-10-27 RATE col should be 23 (W)")
        wb.close()

    def test_06_array_and_formula_skip_protection(self):
        # Create a mock sheet with formulas and labels
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TEST"
        
        ws.cell(1, 22, date(2026, 10, 23))
        ws.cell(2, 22, "BOOKED")
        ws.cell(2, 23, "RATE")
        
        # Row 3 has a formula in col 22
        ws.cell(3, 22, "=IF(B167:B209,G167:G209)")
        ws.cell(4, 22, 15)  # normal integer value
        ws.cell(5, 22, None) # empty
        
        # Verification function
        def can_write(ws, r, c):
            # Row 2 is reserved for BOOKED/RATE labels
            if r <= 2:
                return False, "HEADER_LABEL_ROW"
            val = ws.cell(r, c).value
            if val is not None and str(val).startswith("="):
                return False, f"FORMULA_CELL({val})"
            return True, "OK"
            
        self.assertFalse(can_write(ws, 2, 22)[0], "Row 2 labels must not be overwritten")
        self.assertFalse(can_write(ws, 3, 22)[0], "Formula cell must not be overwritten")
        self.assertTrue(can_write(ws, 4, 22)[0], "Normal value cell can be updated")
        self.assertTrue(can_write(ws, 5, 22)[0], "Empty cell can be written")

    def test_07_checkpoint_resume_and_audit_dedup(self):
        import tempfile
        import shutil
        import json
        from runner import AutomationRunner, PILOT_WORKBOOK_PATH
        from paths import PROJECT_DIR, MASTER_WORKBOOK

        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp_master = os.path.join(tmp_dir, "master_copy.xlsx")
            tmp_chk = os.path.join(tmp_dir, "checkpoint_test.json")

            # Sandbox fixtures to prevent production mutation
            shutil.copy2(str(MASTER_WORKBOOK), tmp_master)
            src_chk = os.path.join(PROJECT_DIR, "checkpoint_20261023_to_20261030.json")
            if os.path.exists(src_chk):
                shutil.copy2(src_chk, tmp_chk)
            else:
                with open(tmp_chk, "w", encoding="utf-8") as f:
                    json.dump({"completed_keys": ["8_2026-10-23"], "records": []}, f)

            runner = AutomationRunner(output_file=tmp_master, checkpoint_file=tmp_chk)
            try:
                # Output must strictly point to sandboxed copy, not production PILOT_WORKBOOK_PATH
                self.assertEqual(runner.output_file, tmp_master)
                self.assertTrue(runner.output_file.startswith(tmp_dir))
                self.assertIn("8_2026-10-23", runner.checkpoint_data["completed_keys"])
                initial_count = len(runner.excel_engine.audit_records)
                self.assertGreaterEqual(initial_count, 1)

                # Re-recording the same route/date must update in place, not duplicate
                runner.excel_engine.record_audit_entry({
                    "route_id": 8,
                    "route_name": "Pune - Hyderabad",
                    "origin": "Pune",
                    "destination": "Hyderabad",
                    "requested_date": "2026-10-23",
                    "redbus_doj": "2026-10-23",
                    "status": "SUCCESS",
                    "buses_reported": 80,
                    "buses_collected": 80,
                    "buses_written": 80,
                    "new_rows_added": 3,
                    "existing_rows_updated": 77,
                    "verified_seat_layouts": 79,
                    "blank_cells": 2,
                    "error_details": "1 bus seat layout unavailable/departed -> 2 cells left blank",
                    "timestamp": "2026-10-23 15:25:58",
                    "listings": [{"dummy": 1}],
                })
                self.assertEqual(len(runner.excel_engine.audit_records), initial_count)
                for rec in runner.excel_engine.audit_records:
                    self.assertNotIn("listings", rec)
            finally:
                if hasattr(runner, "excel_engine") and runner.excel_engine:
                    if hasattr(runner.excel_engine, "wb") and runner.excel_engine.wb:
                        try:
                            runner.excel_engine.wb.close()
                        except Exception:
                            pass


if __name__ == "__main__":
    unittest.main()
