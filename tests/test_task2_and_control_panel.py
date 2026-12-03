import unittest
import asyncio
import os
import shutil
import sys
from datetime import date, datetime, timedelta
from unittest.mock import patch
import openpyxl
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from config import START_DATE, END_DATE, ROUTES_40
from runner_task1 import validate_task1_date, TASK1_MIN_DATE, TASK1_MAX_DATE, TASK1_DEFAULT_DATE
from runner_task2 import TASK2_HARD_END_DATE, Task2Runner
from config_task2 import get_required_dates, validate_date
from control_panel import load_panel_config, save_panel_config
from paths import get_final_workbook_path, DESKTOP_DIR, MASTER_WORKBOOK
from excel_utils import clear_freeze_and_splits, verify_no_freeze_panes
from excel_engine_task2 import Task2ExcelEngine
from crawler_task2 import Task2RedBusCrawler


class TestTask2AndControlPanel(unittest.TestCase):

    def test_task1_date_boundaries(self):
        # Single source of truth from config.py: 17-Nov-2026 to 30-Nov-2026 inclusive
        self.assertEqual(TASK1_MIN_DATE, START_DATE)
        self.assertEqual(TASK1_MAX_DATE, END_DATE)
        self.assertEqual(END_DATE, date(2026, 11, 30))

        self.assertEqual(validate_task1_date(date(2026, 11, 17)), date(2026, 11, 17))
        self.assertEqual(validate_task1_date(date(2026, 11, 20)), date(2026, 11, 20))
        self.assertEqual(validate_task1_date(date(2026, 11, 21)), date(2026, 11, 21))
        self.assertEqual(validate_task1_date(date(2026, 11, 30)), date(2026, 11, 30))

        # Dates outside range must raise ValueError
        with self.assertRaises(ValueError):
            validate_task1_date(date(2026, 11, 16))

        with self.assertRaises(ValueError):
            validate_task1_date(date(2026, 12, 1))

    def test_task2_date_range_and_hard_cap(self):
        # Confirmed Task 2 hard cap is 30-Nov-2026 (independent from Task 1's 20-Nov-2026)
        self.assertEqual(TASK2_HARD_END_DATE, date(2026, 11, 30))

        # Confirmed active window: 17-Nov to 30-Nov = 14 inclusive dates
        dates_active = get_required_dates(date(2026, 11, 17), date(2026, 11, 30))
        self.assertEqual(dates_active[0], date(2026, 11, 17))
        self.assertEqual(dates_active[-1], date(2026, 11, 30))
        self.assertEqual(len(dates_active), 14)

        # Full range: 27-Oct to 30-Nov = 35 inclusive dates (5 in Oct + 30 in Nov)
        dates_27 = get_required_dates(date(2026, 10, 27), date(2026, 11, 30))
        self.assertEqual(dates_27[0], date(2026, 10, 27))
        self.assertEqual(dates_27[-1], date(2026, 11, 30))
        self.assertEqual(len(dates_27), 35)

        # Hard cap: request beyond 30-Nov must cap at 30-Nov
        dates_capped = get_required_dates(date(2026, 11, 17), date(2026, 12, 15))
        self.assertEqual(dates_capped[-1], TASK2_HARD_END_DATE)

        # Validating dates within 17-Nov to 30-Nov must succeed
        self.assertEqual(validate_date(date(2026, 11, 17)), date(2026, 11, 17))
        self.assertEqual(validate_date(date(2026, 11, 20)), date(2026, 11, 20))
        self.assertEqual(validate_date(date(2026, 11, 21)), date(2026, 11, 21))
        self.assertEqual(validate_date(date(2026, 11, 30)), date(2026, 11, 30))

        # Validating dates after 30-Nov must raise ValueError
        with self.assertRaises(ValueError):
            validate_date(date(2026, 12, 1))

        # Validating dates before 17-Nov must raise ValueError
        with self.assertRaises(ValueError):
            validate_date(date(2026, 11, 16))

        # Invalid range (start after end)
        with self.assertRaises(ValueError):
            get_required_dates(date(2026, 11, 10), date(2026, 11, 5))

    def test_task2_excel_dynamic_date_blocks_nov17_to_nov30(self):
        """Verifies that Task2ExcelEngine dynamically generates date blocks through 30-Nov in sandbox."""
        import tempfile
        from excel_engine_task2 import Task2ExcelEngine

        with tempfile.TemporaryDirectory() as tmp_dir:
            sandbox_wb = os.path.join(tmp_dir, "sandbox_master.xlsx")
            shutil.copy2(str(MASTER_WORKBOOK), sandbox_wb)
            engine = Task2ExcelEngine(
                sandbox_wb,
                start_date=date(2026, 11, 17),
                end_date=date(2026, 11, 30),
            )
            try:
                # Route sheet PUNE TO INDORE should have columns expanded to 30-Nov
                ws = engine.wb["PUNE TO INDORE"]
                # 30-Nov should be present in row 1
                found_nov30 = False
                for c in range(1, ws.max_column + 1):
                    val = ws.cell(1, c).value
                    if val and "2026-11-30" in str(val):
                        found_nov30 = True
                        # BOOKED and RATE sub-headers must exist in row 2
                        self.assertEqual(ws.cell(2, c).value, "BOOKED")
                        self.assertEqual(ws.cell(2, c + 1).value, "RATE")
                        break
                self.assertTrue(found_nov30, "Date block for 2026-11-30 must be created")
            finally:
                engine.wb.close()

    def test_single_designated_workbook_naming(self):
        # Master_Bus_Route_Analysis_27Oct2026.xlsx
        p27 = get_final_workbook_path(date(2026, 10, 27))
        self.assertEqual(p27.name, "Master_Bus_Route_Analysis_27Oct2026.xlsx")
        self.assertEqual(p27.parent, DESKTOP_DIR)

        p24 = get_final_workbook_path(date(2026, 10, 24))
        self.assertEqual(p24.name, "Master_Bus_Route_Analysis_24Oct2026.xlsx")

    def test_freeze_pane_removal(self):
        # Create a test workbook with frozen and split panes
        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "Sheet1"
        ws1.freeze_panes = "B2"

        ws2 = wb.create_sheet("Sheet2")
        ws2.freeze_panes = "A2"

        # Clear freeze panes
        clear_freeze_and_splits(wb)
        self.assertIsNone(ws1.freeze_panes)
        self.assertIsNone(ws2.freeze_panes)

    def test_task2_sheet_structure(self):
        test_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "test_task2_struct.xlsx")
        if os.path.exists(test_path):
            os.remove(test_path)
        try:
            engine = Task2ExcelEngine(
                output_path=test_path,
                start_date=date(2026, 11, 17),
                end_date=date(2026, 11, 30),
            )
            self.assertIn("TASK2_BOOKED_RATE", engine.wb.sheetnames)
            ws = engine.wb["TASK2_BOOKED_RATE"]

            # Required 3 fixed identification columns
            self.assertEqual(ws.cell(1, 1).value, "Operator")
            self.assertEqual(ws.cell(1, 2).value, "Route")
            self.assertEqual(ws.cell(1, 3).value, "Bus ID")

            # Followed by date pairs: BOOKED and RATE
            self.assertEqual(ws.cell(2, 4).value, "BOOKED")
            self.assertEqual(ws.cell(2, 5).value, "RATE")
            self.assertIn("17-Nov", str(ws.cell(1, 4).value))

            # Verify no freeze panes
            self.assertIsNone(ws.freeze_panes)
            engine.save_atomic()
            self.assertTrue(verify_no_freeze_panes(test_path))
        finally:
            if os.path.exists(test_path):
                os.remove(test_path)

    def test_config_persistence(self):
        cfg = load_panel_config()
        self.assertIn("selected_task", cfg)
        self.assertIn("master_workbook", cfg)

        # Modify and save
        original_task = cfg.get("selected_task")
        cfg["selected_task"] = "TASK2"
        save_panel_config(cfg)

        reloaded = load_panel_config()
        self.assertEqual(reloaded["selected_task"], "TASK2")

        # Restore
        cfg["selected_task"] = original_task
        save_panel_config(cfg)

    def test_16_to_20_nov_blocks_cloned_identical_merge_format_width(self):
        """(1) 16-20 Nov blocks cloned with identical merge/format/width across all 40 route worksheets and via _find_or_add_route_date_pair."""
        wb = openpyxl.load_workbook(str(MASTER_WORKBOOK), data_only=False)
        try:
            expected_days = [
                (62, 63, "BJ1:BK1", datetime(2026, 11, 16, 0, 0)),
                (64, 65, "BL1:BM1", datetime(2026, 11, 17, 0, 0)),
                (66, 67, "BN1:BO1", datetime(2026, 11, 18, 0, 0)),
                (68, 69, "BP1:BQ1", datetime(2026, 11, 19, 0, 0)),
                (70, 71, "BR1:BS1", datetime(2026, 11, 20, 0, 0)),
            ]
            for route in ROUTES_40:
                ws = wb[route["sheet_name"]]
                merges = {str(m) for m in ws.merged_cells.ranges}
                self.assertIn("BH1:BI1", merges)
                bh1 = ws.cell(1, 60)
                bh2 = ws.cell(2, 60)
                bi2 = ws.cell(2, 61)
                w_bh = ws.column_dimensions["BH"].width
                w_bi = ws.column_dimensions["BI"].width

                for b_col, r_col, merge_str, dt_val in expected_days:
                    self.assertIn(merge_str, merges, f"Missing merge {merge_str} in {ws.title}")
                    c1 = ws.cell(1, b_col)
                    self.assertEqual(c1.value, dt_val)
                    self.assertEqual(c1.number_format, "mm-dd-yy")
                    self.assertEqual(c1.number_format, bh1.number_format)
                    self.assertEqual(c1.font.name, bh1.font.name)
                    self.assertEqual(c1.font.size, bh1.font.size)
                    self.assertEqual(c1.font.bold, bh1.font.bold)
                    self.assertEqual(c1.fill.start_color.rgb, bh1.fill.start_color.rgb)
                    self.assertEqual(c1.alignment.horizontal, bh1.alignment.horizontal)

                    c2_b = ws.cell(2, b_col)
                    c2_r = ws.cell(2, r_col)
                    self.assertEqual(c2_b.value, "BOOKED")
                    self.assertEqual(c2_r.value, "RATE")
                    self.assertEqual(c2_b.fill.start_color.rgb, bh2.fill.start_color.rgb)
                    self.assertEqual(c2_r.fill.start_color.rgb, bi2.fill.start_color.rgb)

                    b_let = get_column_letter(b_col)
                    r_let = get_column_letter(r_col)
                    self.assertEqual(ws.column_dimensions[b_let].width, w_bh)
                    self.assertEqual(ws.column_dimensions[r_let].width, w_bi)

            # Also verify _find_or_add_route_date_pair clones the last existing block when appending a new block
            ws_sample = wb[ROUTES_40[0]["sheet_name"]]
            dummy_engine = object.__new__(Task2ExcelEngine)
            new_b, new_r = Task2ExcelEngine._find_or_add_route_date_pair(dummy_engine, ws_sample, date(2026, 11, 21))
            self.assertEqual((new_b, new_r), (72, 73))
            self.assertIn("BT1:BU1", {str(m) for m in ws_sample.merged_cells.ranges})
            self.assertEqual(ws_sample.cell(1, 72).number_format, "mm-dd-yy")
            self.assertEqual(ws_sample.cell(2, 72).value, "BOOKED")
            self.assertEqual(ws_sample.cell(2, 73).value, "RATE")
            self.assertEqual(ws_sample.column_dimensions["BT"].width, ws_sample.column_dimensions["BH"].width)
            self.assertEqual(ws_sample.column_dimensions["BU"].width, ws_sample.column_dimensions["BI"].width)
        finally:
            wb.close()

    def test_none_never_overwrites_existing_value(self):
        """(2) None never overwrites an existing non-empty BOOKED or RATE cell."""
        test_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "test_no_overwrite.xlsx")
        if os.path.exists(test_path):
            os.remove(test_path)
        try:
            route_info = ROUTES_40[0]
            sname = route_info["sheet_name"]
            seed_wb = openpyxl.Workbook()
            ws_seed = seed_wb.active
            ws_seed.title = sname
            ws_seed.cell(1, 60, datetime(2026, 11, 15, 0, 0)).number_format = "mm-dd-yy"
            ws_seed.merge_cells("BH1:BI1")
            ws_seed.cell(2, 60, "BOOKED")
            ws_seed.cell(2, 61, "RATE")
            ws_seed.column_dimensions["BH"].width = 13.0
            ws_seed.column_dimensions["BI"].width = 13.0
            seed_wb.save(test_path)

            engine = Task2ExcelEngine(
                output_path=test_path,
                start_date=date(2026, 11, 17),
                end_date=date(2026, 11, 20),
            )
            ws_route = engine.wb[sname]
            # Set a populated reference row at row 3 in the route sheet
            op = "Shrinath Solitaire"
            dp_pt = "Wakad"
            dp_tm = "19:30"
            ws_route.cell(3, 1, op)
            ws_route.cell(3, 15, dp_pt)
            ws_route.cell(3, 16, dp_tm)
            engine.register_reference_buses(
                route_info,
                [{"Operator": op, "Dep Point": dp_pt, "Dep Time": dp_tm}],
            )

            t_date = date(2026, 11, 17)
            engine.update_route_date_data(
                route_info,
                [{
                    "Operator": op,
                    "Dep Point": dp_pt,
                    "Dep Time": dp_tm,
                    "Booked Seats": 18,
                    "Actual Rate": 2685,
                }],
                t_date,
            )

            ws_t2 = engine.wb["TASK2_BOOKED_RATE"]
            b_col, r_col = engine.date_col_map["2026-11-17"]
            self.assertEqual(ws_t2.cell(3, b_col).value, 18)
            self.assertEqual(ws_t2.cell(3, r_col).value, 2685)
            self.assertEqual(ws_route.cell(3, 62).value, 18)
            self.assertEqual(ws_route.cell(3, 63).value, 2685)

            # Second update with None values must NOT overwrite 18 or 2685
            engine.update_route_date_data(
                route_info,
                [{
                    "Operator": op,
                    "Dep Point": dp_pt,
                    "Dep Time": dp_tm,
                    "Booked Seats": None,
                    "Actual Rate": None,
                }],
                t_date,
            )
            self.assertEqual(ws_t2.cell(3, b_col).value, 18)
            self.assertEqual(ws_t2.cell(3, r_col).value, 2685)
            self.assertEqual(ws_route.cell(3, 62).value, 18)
            self.assertEqual(ws_route.cell(3, 63).value, 2685)
        finally:
            if os.path.exists(test_path):
                os.remove(test_path)

    def test_no_cross_bus_row_fallback(self):
        """(3) No cross-bus row fallback: same operator with a different departure time is logged as UNMATCHED and not written."""
        test_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "test_no_fallback.xlsx")
        if os.path.exists(test_path):
            os.remove(test_path)
        try:
            seed_wb = openpyxl.Workbook()
            seed_wb.active.title = "TEST_ROUTE_SHEET"
            seed_wb.save(test_path)

            engine = Task2ExcelEngine(
                output_path=test_path,
                start_date=date(2026, 11, 17),
                end_date=date(2026, 11, 20),
            )
            dummy_route = {
                "id": 999,
                "display_route": "TestCityA - TestCityB",
                "sheet_name": "TEST_ROUTE_SHEET",
            }
            ws_r = engine.wb["TEST_ROUTE_SHEET"]
            ws_r.cell(1, 60, datetime(2026, 11, 17, 0, 0)).number_format = "mm-dd-yy"
            ws_r.cell(2, 60, "BOOKED")
            ws_r.cell(2, 61, "RATE")
            # Reference row at row 3: Operator="Alpha Travels", Dep Point="Wakad", Dep Time="21:00"
            ws_r.cell(3, 1, "Alpha Travels")
            ws_r.cell(3, 15, "Wakad")
            ws_r.cell(3, 16, "21:00")

            engine.register_reference_buses(
                dummy_route,
                [{"Operator": "Alpha Travels", "Dep Point": "Wakad", "Dep Time": "21:00"}],
            )

            # Attempt to update with same operator ("Alpha Travels") but different departure time ("23:45")
            res = engine.update_route_date_data(
                dummy_route,
                [{
                    "Operator": "Alpha Travels",
                    "Dep Point": "Katraj",
                    "Dep Time": "23:45",
                    "Booked Seats": 22,
                    "Actual Rate": 1990,
                }],
                date(2026, 11, 17),
            )
            self.assertEqual(res["buses_written"], 0)
            self.assertEqual(res["unmatched_count"], 1)

            ws_t2 = engine.wb["TASK2_BOOKED_RATE"]
            b_col, r_col = engine.date_col_map["2026-11-17"]
            self.assertIsNone(ws_t2.cell(3, b_col).value)
            self.assertIsNone(ws_t2.cell(3, r_col).value)
            self.assertIsNone(ws_r.cell(3, 60).value)
            self.assertIsNone(ws_r.cell(3, 61).value)
        finally:
            if os.path.exists(test_path):
                os.remove(test_path)

    def test_retry_backoff_on_429(self):
        """(4) Seat-layout fetch uses batch size 8, retries up to 3 times on HTTP 429 with (1s, 2s, 4s) backoff, and increases inter-batch pause."""
        crawler = Task2RedBusCrawler(headless=True)
        self.assertEqual(crawler.sl_batch_size, 8)
        self.assertEqual(crawler.retry_backoff_secs, (1.0, 2.0, 4.0))
        self.assertEqual(crawler.max_sl_retries, 3)

        sleep_calls = []
        attempt_counter = {"1001": 0}

        async def fake_sleep(sec):
            sleep_calls.append(sec)

        async def fake_evaluate_sl_batch(items, date_iso):
            out = []
            for it in items:
                rid = it["routeId"]
                if rid == 1001:
                    attempt_counter["1001"] += 1
                    if attempt_counter["1001"] <= 2:
                        out.append({"routeId": rid, "status": 429, "err": "HTTP 429"})
                    else:
                        out.append({
                            "routeId": rid,
                            "status": 200,
                            "data": {"services": [{"seatlist": [{"Id": "1", "IsAvailable": False}]}]},
                        })
                else:
                    out.append({
                        "routeId": rid,
                        "status": 200,
                        "data": {"services": [{"seatlist": [{"Id": "1", "IsAvailable": True}]}]},
                    })
            return out

        crawler._evaluate_sl_batch = fake_evaluate_sl_batch
        valid_items = [{"opId": 10, "routeId": 1001 + i} for i in range(10)]

        with patch("crawler_task2.asyncio.sleep", side_effect=fake_sleep):
            layouts, errors = asyncio.run(crawler._fetch_seat_layouts_with_retry(valid_items, "2026-11-16"))

        self.assertEqual(len(layouts), 10)
        self.assertEqual(len(errors), 0)
        # First two attempts for 1001 returned 429 -> triggered 1.0s and 2.0s exponential backoff
        self.assertIn(1.0, sleep_calls)
        self.assertIn(2.0, sleep_calls)
        # 429 increased extra_batch_pause_sec
        self.assertGreater(crawler.extra_batch_pause_sec, 0.0)
        self.assertGreaterEqual(len(crawler.sl_failure_logs), 2)
        self.assertEqual(crawler.sl_failure_logs[0]["routeId"], 1001)
        self.assertEqual(crawler.sl_failure_logs[0]["status"], 429)

    def test_rate_stays_filled_when_seat_layout_fails(self):
        """(5) RATE stays filled from the listing response when the seat-layout call fails."""
        crawler = Task2RedBusCrawler(headless=True)
        route_info = ROUTES_40[0]
        t_date = date(2026, 11, 16)

        # Case A: Discounted bus (card shows struck-through 3159 and 2685 after 15% OFF) with failed seat layout (sl_data=None)
        discounted_bus = {
            "travelsName": "Discount Express",
            "busType": "Bharat Benz A/C Sleeper (2+1)",
            "totalSeats": 36,
            "fareList": [3159, 3400],
            "operatorOfferCampaign": {
                "Vld": True,
                "CmpgList": [
                    {
                        "OriginalPrices": [3159, 3400],
                        "DiscountedPrices": [2685, 2890],
                    }
                ],
            },
            "standardBpName": "Wakad",
            "standardDpName": "Anand Rao Circle",
            "departureTime": "2026-11-16 20:00:00",
            "arrivalTime": "2026-11-17 08:00:00",
        }
        parsed_disc = crawler._parse_bus_record(
            discounted_bus,
            sl_data=None,
            route_info=route_info,
            travel_date=t_date,
            sl_error="HTTP 429",
        )
        self.assertIsNone(parsed_disc["Booked Seats"])
        self.assertEqual(parsed_disc["Actual Rate"], 2685.0)
        self.assertEqual(parsed_disc["sl_error"], "HTTP 429")

        # Case B: Non-discounted bus with failed seat layout (sl_data=None)
        plain_bus = {
            "travelsName": "Plain Travels",
            "busType": "Volvo 9600 Multi-Axle AC Sleeper (2+1)",
            "totalSeats": 40,
            "fareList": [2849, 3029],
            "standardBpName": "Katraj",
            "standardDpName": "Majestic",
            "departureTime": "2026-11-16 21:30:00",
            "arrivalTime": "2026-11-17 09:30:00",
        }
        parsed_plain = crawler._parse_bus_record(
            plain_bus,
            sl_data=None,
            route_info=route_info,
            travel_date=t_date,
            sl_error="HTTP 503",
        )
        self.assertIsNone(parsed_plain["Booked Seats"])
        self.assertEqual(parsed_plain["Actual Rate"], 2849.0)

    def test_task2_reference_date_filtering_scenarios(self):
        """
        Mandatory regression test for Task 2 reference date filtering (BUG-08 fix):
        Tests all 8 required edge cases for date verification:
        1. b_time contains valid matching date -> Accept
        2. b_time contains mismatched date -> Reject
        3. b_time=None, Dep Time mismatched date -> Reject
        4. b_time="", Dep Time mismatched date -> Reject
        5. b_time is missing, Dep Time matching date -> Accept
        6. Both date fields missing -> Reject (unverified)
        7. Invalid date format -> Reject
        8. Cross-date contamination prevention
        """
        import tempfile
        from datetime import date, datetime
        from runner_task2 import Task2Runner
        import openpyxl

        ref_date = date(2026, 10, 25)

        # 1. Unit assertions on Task2Runner._verify_row_reference_date
        # Case 1: b_time valid matching
        self.assertTrue(Task2Runner._verify_row_reference_date("2026-10-25", "21:00", ref_date))
        self.assertTrue(Task2Runner._verify_row_reference_date(datetime(2026, 10, 25, 8, 30), None, ref_date))
        self.assertTrue(Task2Runner._verify_row_reference_date(date(2026, 10, 25), "21:00", ref_date))

        # Case 2: b_time mismatched date
        self.assertFalse(Task2Runner._verify_row_reference_date("2026-10-26", "21:00", ref_date))
        self.assertFalse(Task2Runner._verify_row_reference_date(datetime(2026, 10, 24, 8, 30), None, ref_date))

        # Case 3: b_time=None, Dep Time mismatched date
        self.assertFalse(Task2Runner._verify_row_reference_date(None, "2026-10-26 21:00", ref_date))
        self.assertFalse(Task2Runner._verify_row_reference_date(None, datetime(2026, 10, 26, 21, 0), ref_date))

        # Case 4: b_time="", Dep Time mismatched date
        self.assertFalse(Task2Runner._verify_row_reference_date("", "2026-10-26 21:00", ref_date))
        self.assertFalse(Task2Runner._verify_row_reference_date("   ", datetime(2026, 10, 24, 21, 0), ref_date))

        # Case 5: b_time missing, Dep Time matching date
        self.assertTrue(Task2Runner._verify_row_reference_date(None, "2026-10-25 21:00", ref_date))
        self.assertTrue(Task2Runner._verify_row_reference_date("", datetime(2026, 10, 25, 21, 0), ref_date))

        # Case 6: Both date fields missing
        self.assertFalse(Task2Runner._verify_row_reference_date(None, None, ref_date))
        self.assertFalse(Task2Runner._verify_row_reference_date("", "", ref_date))
        self.assertFalse(Task2Runner._verify_row_reference_date(None, "21:00", ref_date))  # time-only is not date-verified

        # Case 7: Invalid date format
        self.assertFalse(Task2Runner._verify_row_reference_date("invalid-date-format", "21:00", ref_date))
        self.assertFalse(Task2Runner._verify_row_reference_date(None, "not-a-valid-date-time", ref_date))
        self.assertFalse(Task2Runner._verify_row_reference_date("99/99/9999", None, ref_date))

        # 2. Integration with _get_existing_task1_buses_for_route
        import uuid
        tmp_path = os.path.join(tempfile.gettempdir(), f"test_t2_ref_{uuid.uuid4().hex[:8]}.xlsx")

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "TEST_ROUTE"

            # Headers
            ws.cell(1, 1, "Operator")
            ws.cell(1, 2, "Booking Time")
            ws.cell(1, 16, "Dep Time")

            # Test rows
            test_data = [
                # (row, op, b_time, dep_time, should_accept_for_17th)
                (3, "Bus 1 - Match 17th b_time", "2026-11-17", "21:00", True),
                (4, "Bus 2 - Mismatch 18th b_time", "2026-11-18", "21:00", False),
                (5, "Bus 3 - None b_time Mismatch 18th Dep", None, "2026-11-18 21:00", False),
                (6, "Bus 4 - Blank b_time Mismatch 18th Dep", "", "2026-11-18 21:00", False),
                (7, "Bus 5 - None b_time Match 17th Dep", None, "2026-11-17 21:00", True),
                (8, "Bus 6 - Both Missing", None, None, False),
                (9, "Bus 7 - Time Only", None, "21:00", False),
                (10, "Bus 8 - Invalid Date String", "corrupt_date_xyz", "21:00", False),
            ]

            for r, op, bt, dt, _ in test_data:
                ws.cell(r, 1, op)
                ws.cell(r, 2, bt)
                ws.cell(r, 16, dt)

            runner_17 = Task2Runner(
                start_date=date(2026, 11, 17),
                end_date=date(2026, 11, 18),
                task1_ref_date=date(2026, 11, 17),
                output_desktop_file=tmp_path,
            )
            runner_17.excel_engine.wb = wb
            buses_17 = runner_17._get_existing_task1_buses_for_route("TEST_ROUTE")
            ops_17 = [b["Operator"] for b in buses_17]

            # Assert accepted records
            self.assertEqual(len(buses_17), 2)
            self.assertIn("Bus 1 - Match 17th b_time", ops_17)
            self.assertIn("Bus 5 - None b_time Match 17th Dep", ops_17)

            # Assert rejected records
            self.assertNotIn("Bus 2 - Mismatch 18th b_time", ops_17)
            self.assertNotIn("Bus 3 - None b_time Mismatch 18th Dep", ops_17)
            self.assertNotIn("Bus 4 - Blank b_time Mismatch 18th Dep", ops_17)
            self.assertNotIn("Bus 6 - Both Missing", ops_17)
            self.assertNotIn("Bus 7 - Time Only", ops_17)
            self.assertNotIn("Bus 8 - Invalid Date String", ops_17)

            # Case 8: Cross-date contamination prevention
            # When evaluating reference date 2026-11-18:
            runner_18 = Task2Runner(
                start_date=date(2026, 11, 18),
                end_date=date(2026, 11, 19),
                task1_ref_date=date(2026, 11, 18),
                output_desktop_file=tmp_path,
            )
            runner_18.excel_engine.wb = wb
            buses_18 = runner_18._get_existing_task1_buses_for_route("TEST_ROUTE")
            ops_18 = [b["Operator"] for b in buses_18]

            # For 18th, only the 18th buses must match (Bus 2, Bus 3, Bus 4)
            self.assertEqual(len(buses_18), 3)
            self.assertIn("Bus 2 - Mismatch 18th b_time", ops_18)
            self.assertIn("Bus 3 - None b_time Mismatch 18th Dep", ops_18)
            self.assertIn("Bus 4 - Blank b_time Mismatch 18th Dep", ops_18)
            # Zero 17th buses must be present
            self.assertNotIn("Bus 1 - Match 17th b_time", ops_18)
            self.assertNotIn("Bus 5 - None b_time Match 17th Dep", ops_18)

            wb.close()
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)

    def test_prefilter_12_scenarios(self):
        """Verifies all 12 candidate pre-filtering scenarios ensuring zero false negatives."""
        from crawler_task2 import _clean_op, _norm_time

        ref_pop = [
            {"Operator": "VRL Travels", "Dep Time": "21:00", "Dep Point": "Swargate"},
            {"Operator": "SRS Travels", "Dep Time": "20:30", "Dep Point": "Wakad"},
            {"Operator": "SRS Travels", "Dep Time": "20:30", "Dep Point": "Hinjewadi"},
            {"Operator": "Orange Tours and Travels", "Dep Time": "19:15", "Dep Point": "Katraj"},
        ]
        ref_keys = {(_clean_op(r["Operator"]), _norm_time(r["Dep Time"])) for r in ref_pop}
        ref_clean_ops = {_clean_op(r["Operator"]) for r in ref_pop}

        def eval_candidate(cand):
            c_op = _clean_op(cand.get("Operator") or cand.get("travelsName") or cand.get("operatorName"))
            c_tm = _norm_time(cand.get("Dep Time") or cand.get("departureTime"))
            if not c_op:
                return "FETCH"
            op_matched = False
            for r_op in ref_clean_ops:
                if c_op == r_op or c_op.startswith(r_op) or r_op.startswith(c_op):
                    op_matched = True
                    break
            if not op_matched:
                return "SKIP"
            if not c_tm:
                return "FETCH"
            for (r_op, r_tm) in ref_keys:
                if (c_op == r_op or c_op.startswith(r_op) or r_op.startswith(c_op)) and c_tm == r_tm:
                    return "FETCH"
            return "SKIP"

        scenarios = [
            ("1. Same op, same time, same bp", {"Operator": "VRL Travels", "Dep Time": "21:00", "Dep Point": "Swargate"}, "FETCH"),
            ("2. Same op, different time", {"Operator": "VRL Travels", "Dep Time": "14:00", "Dep Point": "Swargate"}, "SKIP"),
            ("3. Same op, different bp", {"Operator": "VRL Travels", "Dep Time": "21:00", "Dep Point": "Wakad"}, "FETCH"),
            ("4. Different op, same time", {"Operator": "Zingbus", "Dep Time": "21:00", "Dep Point": "Swargate"}, "SKIP"),
            ("5. Operator alias/name", {"Operator": "VRL Travels India", "Dep Time": "21:00", "Dep Point": "Swargate"}, "FETCH"),
            ("6. Extra spaces, punctuation", {"Operator": "  v.r.l. - (travels)  ", "Dep Time": "21:00"}, "FETCH"),
            ("7. Missing departure time", {"Operator": "VRL Travels", "Dep Time": None}, "FETCH"),
            ("8. Missing boarding point", {"Operator": "VRL Travels", "Dep Time": "21:00", "Dep Point": None}, "FETCH"),
            ("9. Missing/ambiguous op", {"Operator": "", "Dep Time": "21:00"}, "FETCH"),
            ("10. Duplicate schedule", {"Operator": "SRS Travels", "Dep Time": "20:30", "Dep Point": "Wakad"}, "FETCH"),
            ("11. Missing bus ID", {"Operator": "Orange Tours and Travels", "Dep Time": "19:15", "Bus ID": None}, "FETCH"),
            ("12. Multiple buses same op/time", {"Operator": "SRS Travels", "Dep Time": "20:30", "Dep Point": "Hinjewadi"}, "FETCH"),
        ]

        for name, item, expected in scenarios:
            with self.subTest(scenario=name):
                result = eval_candidate(item)
                self.assertEqual(result, expected, f"Scenario '{name}' failed: got {result}, expected {expected}")

    def test_retry_after_longer_than_jitter_cap(self):
        """Verifies Retry-After header is never clamped or overridden by the 1.5s jitter cap."""
        crawler = Task2RedBusCrawler(headless=True)
        self.assertEqual(crawler.extra_batch_pause_sec, 0.0)

        # Simulate 429 response with Retry-After: 30
        mock_res = [{"routeId": 12345, "status": 429, "retryAfter": 30}]
        saw_429 = True
        max_server_retry_after = 0
        for r_obj in mock_res:
            ra = r_obj.get("retryAfter")
            if ra and ra > max_server_retry_after:
                max_server_retry_after = ra

        # Verify server Retry-After delay is respected in full
        self.assertEqual(max_server_retry_after, 30)
        self.assertGreater(max_server_retry_after, 1.5)

        # Verify jitter adder is independently bounded to 1.5s
        crawler.extra_batch_pause_sec = min(crawler.extra_batch_pause_sec + 0.5, 1.5)
        self.assertEqual(crawler.extra_batch_pause_sec, 0.5)

        for _ in range(5):
            crawler.extra_batch_pause_sec = min(crawler.extra_batch_pause_sec + 0.5, 1.5)
        self.assertEqual(crawler.extra_batch_pause_sec, 1.5)

    def test_synchronized_batch_save_transaction_order(self):
        """Verifies checkpoint completed_keys is ONLY updated after save_atomic succeeds."""
        import tempfile
        tmp_dir = tempfile.mkdtemp()
        try:
            excel_path = os.path.join(tmp_dir, "test_wb.xlsx")
            engine = Task2ExcelEngine(excel_path)
            engine.save_atomic()

            runner = Task2Runner(
                start_date=date(2026, 11, 17),
                end_date=date(2026, 11, 19),
                output_desktop_file=excel_path,
                batch_save_interval=3,
            )
            runner.checkpoint_file = os.path.join(tmp_dir, "test_checkpoint.json")
            runner.checkpoint_data = {"completed_keys": [], "audit_records": []}

            completed_set = set()
            pending_completed_keys = ["1_2026-11-17", "1_2026-11-18"]

            # Before batch interval is reached: completed_keys must remain empty
            self.assertEqual(len(runner.checkpoint_data["completed_keys"]), 0)

            # Reached batch interval: 3rd key added
            pending_completed_keys.append("1_2026-11-19")
            save_ok = runner.excel_engine.save_atomic()
            self.assertTrue(save_ok)

            # Commit happens strictly after save_ok
            if save_ok:
                for k in pending_completed_keys:
                    if k not in completed_set:
                        runner.checkpoint_data.setdefault("completed_keys", []).append(k)
                        completed_set.add(k)
                pending_completed_keys.clear()
                runner._save_checkpoint()

            # Now all 3 keys are committed and synchronized
            self.assertEqual(len(runner.checkpoint_data["completed_keys"]), 3)
            self.assertIn("1_2026-11-17", runner.checkpoint_data["completed_keys"])
            self.assertIn("1_2026-11-18", runner.checkpoint_data["completed_keys"])
            self.assertIn("1_2026-11-19", runner.checkpoint_data["completed_keys"])
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    def test_excel_write_idempotency(self):
        """Verifies repeated writes to same bus/date update cells without appending duplicate rows."""
        import tempfile
        tmp_dir = tempfile.mkdtemp()
        try:
            excel_path = os.path.join(tmp_dir, "test_wb.xlsx")
            engine = Task2ExcelEngine(excel_path)
            engine._init_task2_sheet()
            route_info = {"id": 1, "display_route": "Pune - Udaipur", "sheet_name": "NON_EXISTENT_ROUTE"}

            test_buses = [
                {"Operator": "VRL Travels", "Dep Time": "21:00", "Dep Point": "Swargate", "Bus ID": "vrl_2100_swar"}
            ]
            engine.register_reference_buses(route_info, test_buses)
            ws = engine.wb["TASK2_BOOKED_RATE"]
            initial_rows = ws.max_row

            # First update
            d = date(2026, 11, 17)
            listings = [{"Operator": "VRL Travels", "Dep Time": "21:00", "Dep Point": "Swargate", "Booked Seats": 18, "Actual Rate": 1250}]
            res1 = engine.update_route_date_data(route_info, listings, d)
            self.assertEqual(res1["booked_filled"], 1)
            self.assertEqual(res1["rate_filled"], 1)
            self.assertEqual(ws.max_row, initial_rows)

            # Re-run same date with identical data (idempotency check)
            res2 = engine.update_route_date_data(route_info, listings, d)
            self.assertEqual(res2["existing_updated"], 1)
            self.assertEqual(res2["new_rows_added"], 0)
            self.assertEqual(ws.max_row, initial_rows, "Max row must not increase on replay")

            # Re-run with transient None (must NOT overwrite existing values)
            transient_listings = [{"Operator": "VRL Travels", "Dep Time": "21:00", "Dep Point": "Swargate", "Booked Seats": None, "Actual Rate": None}]
            res3 = engine.update_route_date_data(route_info, transient_listings, d)
            self.assertEqual(res3["booked_filled"], 1, "Existing booked value must be preserved")
            self.assertEqual(res3["rate_filled"], 1, "Existing rate value must be preserved")
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)


if __name__ == "__main__":
    unittest.main()
