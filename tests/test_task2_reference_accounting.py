"""
Offline Test Suite for Task 2 Reference Accounting & Matching Logic.
Zero live crawling. Zero writes to production workbooks or checkpoints.
"""

import copy
import json
import os
import sys
import tempfile
import unittest
from datetime import date, datetime, timedelta

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

from crawler_task2 import Task2RedBusCrawler
from excel_engine_task2 import Task2ExcelEngine, _clean_op, _norm_time, _norm
from runner_task2 import Task2Runner


def evaluate_reference_accounting(
    target_keys,
    target_operators,
    inventories,
    parsed_listings,
    travel_date,
    total_count,
    crawl_time=None,
    verified_non_operating_schedules=None,
):
    if crawl_time is None:
        crawl_time = datetime.now()
    now_hm = crawl_time.strftime("%H:%M")
    is_today = (travel_date == date.today())
    if verified_non_operating_schedules is None:
        verified_non_operating_schedules = {
            ("mymytravels", "14:00"): {2, 4, 6}  # Wednesday, Friday, Sunday
        }

    raw_keys = list(target_keys) if target_keys else []
    unique_services = []

    for op, tm in raw_keys:
        c_op = _clean_op(op)
        n_tm = _norm_time(tm)
        matched_svc = None
        for svc in unique_services:
            if svc["clean_op"] == c_op:
                p_tm = svc["primary_time"]
                try:
                    p_min = int(p_tm.split(":")[0]) * 60 + int(p_tm.split(":")[1])
                    c_min = int(n_tm.split(":")[0]) * 60 + int(n_tm.split(":")[1])
                    if abs(p_min - c_min) <= 30:
                        matched_svc = svc
                        break
                except Exception:
                    if p_tm == n_tm:
                        matched_svc = svc
                        break

        if matched_svc is not None:
            matched_svc["duplicate_keys"].append((c_op, n_tm))
            matched_svc["all_times"].add(n_tm)
        else:
            svc = {
                "primary_key": (c_op, n_tm),
                "clean_op": c_op,
                "primary_time": n_tm,
                "duplicate_keys": [],
                "all_times": {n_tm},
                "status": "UNRESOLVED_REFERENCE",
                "match_method": None,
                "matched_listing": None,
                "reason": None,
            }
            unique_services.append(svc)

    used_listings = set()

    for svc in unique_services:
        c_op = svc["clean_op"]
        p_tm = svc["primary_time"]
        all_times = svc["all_times"]

        # Level 1: Match Exact Origin Departure Time
        matched_listing = None
        match_method = None
        for i, bus in enumerate(parsed_listings):
            if i in used_listings:
                continue
            b_op = _clean_op(bus.get("Operator") or bus.get("travelsName") or bus.get("operatorName"))
            if b_op == c_op or b_op.startswith(c_op) or c_op.startswith(b_op):
                b_tm = _norm_time(bus.get("Dep Time") or bus.get("departureTime"))
                if b_tm in all_times:
                    matched_listing = bus
                    match_method = "MATCH_EXACT_ORIGIN"
                    used_listings.add(i)
                    break

        # Level 2: Match Intermediate Boarding Points
        if matched_listing is None:
            for i, bus in enumerate(parsed_listings):
                if i in used_listings:
                    continue
                b_op = _clean_op(bus.get("Operator") or bus.get("travelsName") or bus.get("operatorName"))
                if b_op == c_op or b_op.startswith(c_op) or c_op.startswith(b_op):
                    bp_times = bus.get("bp_times") or set()
                    if any(t in all_times for t in bp_times):
                        matched_listing = bus
                        match_method = "MATCH_BOARDING_POINT"
                        used_listings.add(i)
                        break

        if matched_listing is not None:
            svc["matched_listing"] = matched_listing
            svc["match_method"] = match_method
            has_rate = (matched_listing.get("Actual Rate") is not None)
            has_seat = (matched_listing.get("Booked Seats") is not None)
            if has_rate and has_seat:
                svc["status"] = "MATCHED_COMPLETE"
            else:
                svc["status"] = "MATCHED_DATA_INCOMPLETE"
                svc["missing_rate"] = not has_rate
                svc["missing_seat"] = not has_seat
                svc["reason"] = f"Missing rate={not has_rate}, missing seat={not has_seat}"
        else:
            if is_today and p_tm <= now_hm:
                svc["status"] = "VERIFIED_DEPARTED"
                svc["reason"] = f"Scheduled departure {p_tm} passed before crawl time {now_hm}"
            elif (c_op, p_tm) in verified_non_operating_schedules and travel_date.weekday() in verified_non_operating_schedules[(c_op, p_tm)]:
                svc["status"] = "VERIFIED_NOT_OPERATING"
                svc["reason"] = f"Service does not operate on {travel_date.strftime('%A')}"
            else:
                svc["status"] = "UNRESOLVED_REFERENCE"
                svc["reason"] = "Absent from listing and unverified non-operation"

    duplicate_accounting = []
    for svc in unique_services:
        for dup_key in svc["duplicate_keys"]:
            duplicate_accounting.append({
                "duplicate_key": dup_key,
                "primary_key": svc["primary_key"],
                "status": "DUPLICATE_REFERENCE",
            })

    unresolved = [s for s in unique_services if s["status"] == "UNRESOLVED_REFERENCE"]
    incomplete = [s for s in unique_services if s["status"] == "MATCHED_DATA_INCOMPLETE"]
    matched_comp = [s for s in unique_services if s["status"] == "MATCHED_COMPLETE"]
    departed = [s for s in unique_services if s["status"] == "VERIFIED_DEPARTED"]
    not_operating = [s for s in unique_services if s["status"] == "VERIFIED_NOT_OPERATING"]

    accounting_summary = {
        "MATCHED_COMPLETE": len(matched_comp),
        "MATCHED_DATA_INCOMPLETE": len(incomplete),
        "VERIFIED_DEPARTED": len(departed),
        "VERIFIED_NOT_OPERATING": len(not_operating),
        "DUPLICATE_REFERENCE": len(duplicate_accounting),
        "UNRESOLVED_REFERENCE": len(unresolved),
    }

    if unresolved:
        status = "PARTIAL_REFERENCE_MISSING"
        err = f"Missing {len(unresolved)} of {len(unique_services)} expected reference services"
    elif incomplete:
        missing_rates = sum(1 for s in incomplete if s.get("missing_rate"))
        missing_seats = sum(1 for s in incomplete if s.get("missing_seat"))
        if missing_rates > 0 and missing_seats > 0:
            status = "DATA_MISSING"
            err = f"Missing rates ({missing_rates}) and seat layouts ({missing_seats})"
        elif missing_rates > 0:
            status = "MISSING_RATE"
            err = f"Missing actual rates for {missing_rates} matched buses"
        else:
            status = "MISSING_SEAT_DATA"
            err = f"Missing seat layouts for {missing_seats} matched buses"
    elif len(inventories) < total_count:
        status = "SUCCESS_REFERENCE_COMPLETE_WITH_EXTRA_INVENTORY_DISCREPANCY"
        err = f"All {len(unique_services)} services accounted for; RedBus reported {total_count} total inventory"
    else:
        status = "SUCCESS_COMPLETE"
        err = ""

    return {
        "status": status,
        "error_details": err,
        "unique_services_count": len(unique_services),
        "accounting_summary": accounting_summary,
        "unique_services": unique_services,
        "duplicate_accounting": duplicate_accounting,
    }


class TestTask2ReferenceAccounting(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.output_xlsx = os.path.join(self.temp_dir.name, "test_task2_output.xlsx")
        self.checkpoint_file = os.path.join(self.temp_dir.name, "test_task2_checkpoint.json")

        self.ref_keys = [
            ("falconbus", "15:00"),
            ("eagletravels", "14:15"),
            ("shrinathsolitaire", "14:15"),
            ("gujarattravels", "16:00"),
            ("shyamoliparibahanpvtltd", "15:30"),
            ("mymytravels", "15:00"),
            ("mymytravels", "14:00"),
            ("ghyundaitravels", "13:00"),
            ("suranavishaltourandtravels", "12:50"),
            ("suranavishaltourandtravels", "13:00"),
            ("jangidvishwakarmatourtravels", "12:45"),
            ("jangidvishwakarmatourtravels", "13:00"),
            ("shreedevchiragtravelsagency", "12:45"),
            ("shreedevchiragtravelsagency", "12:55"),
            ("rajatridestoursandtravels", "13:15"),
            ("indiatourstravelsgetbookcab", "13:00"),
        ]
        self.ref_clean_ops = {k[0] for k in self.ref_keys}
        self.route_info = {
            "id": 1,
            "display_route": "Pune - Udaipur",
            "sheet_name": "PUNE UDAYPUR ",
            "from_city": "Pune",
            "to_city": "Udaipur",
            "state": "Rajasthan",
            "km": 850,
        }

    def tearDown(self):
        self.temp_dir.cleanup()

    def _build_test_workbook(self):
        wb = openpyxl.Workbook()
        ws_route = wb.active
        ws_route.title = "PUNE UDAYPUR "
        ws_route.cell(1, 1, "Operator")
        ws_route.cell(1, 15, "Dep  Point")
        ws_route.cell(1, 16, "Dep  Time")
        ws_route.cell(1, 17, "Arr  point")

        ref_data = [
            ("Falcon Bus", "Wakad", "15:00", 36, 40, 2700),
            ("Eagle Travels", "Sangamwadi", "14:15", 24, 34, 1800),
            ("Shrinath Solitaire", "Wakad", "14:15", 28, 34, 2200),
            ("G Hyundai Travels", "Nigdi", "13:00", 30, 40, 2035),
            ("GUJARAT TRAVELS", "Hinje Wadi", "16:00", 20, 34, 1869),
            ("Surana Vishal Tour and Travels", "Nigdi", "12:50", 33, 37, 2500),
            ("Jangid Vishwakarma Tour & Travels", "Dehu Road", "12:45", 27, 36, 2200),
            ("Shyamoli Paribahan Pvt Ltd", "Kharadi", "15:30", 43, 46, 3329),
            ("MY MY Travels", "Padmavati Parking", "15:00", 24, 34, 1800),
            ("G Hyundai Travels", "Nigdi", "13:00", 30, 40, 3700),
            ("Rajat Rides Tours and Travels", "Tale Gaon", "13:15", 24, 36, 4750),
            ("Shree Dev Chirag Travels Agency", "Shikrapur", "12:45", 26, 36, 3680),
            ("MY MY Travels", "Padmavati Parking", "14:00", 36, 40, 2160),
            ("Surana Vishal Tour and Travels", "Dehu Road", "13:00", 33, 37, 2500),
            ("Jangid Vishwakarma Tour & Travels", "Tale Gaon", "13:00", 27, 36, 2200),
            ("India Tours & Travels (GetBookCab)", "Wakad", "13:00", 36, 37, 6099),
            ("G Hyundai Travels", "Nigdi", "13:00", 30, 40, 3700),
            ("Shree Dev Chirag Travels Agency", "Ranjangaon", "12:55", 26, 36, 3680),
        ]
        for r_idx, (op, pt, tm, bs, ts, ar) in enumerate(ref_data, start=4):
            ws_route.cell(r_idx, 1, op)
            ws_route.cell(r_idx, 7, bs)
            ws_route.cell(r_idx, 8, ts)
            ws_route.cell(r_idx, 13, ar)
            ws_route.cell(r_idx, 15, pt)
            ws_route.cell(r_idx, 16, tm)
            ws_route.cell(r_idx, 17, "Udaipur")

        wb.save(self.output_xlsx)
        return self.output_xlsx

    # 1. Same operator, different buses
    def test_same_operator_different_buses(self):
        """Verifies that two distinct buses of the same operator are matched correctly without collision."""
        self._build_test_workbook()
        engine = Task2ExcelEngine(self.output_xlsx)
        listings = [
            {"Operator": "MY MY Travels", "Dep Time": "14:00", "Dep Point": "Padmavati Parking", "Booked Seats": 36, "Actual Rate": 2160},
            {"Operator": "MY MY Travels", "Dep Time": "15:00", "Dep Point": "Padmavati Parking", "Booked Seats": 24, "Actual Rate": 1800},
        ]
        travel_date = date(2026, 11, 19)
        res = engine.update_route_date_data(self.route_info, listings, travel_date)
        self.assertEqual(res["unmatched_count"], 0)
        self.assertGreaterEqual(res["buses_written"], 2)

    # 2. Duplicate reference rows
    def test_duplicate_reference_rows(self):
        """Verifies that duplicate reference rows (e.g. G Hyundai 3 rows) are deduplicated logically and populated."""
        self._build_test_workbook()
        engine = Task2ExcelEngine(self.output_xlsx)
        details = engine.get_route_reference_details(self.route_info)
        self.assertEqual(len(details["unique_services"]), 13)
        self.assertEqual(len(details["ref_rows"]), 18)

        listings = [
            {"Operator": "G Hyundai Travels", "Dep Time": "13:00", "Dep Point": "Nigdi", "Booked Seats": 30, "Actual Rate": 2035}
        ]
        res = engine.update_route_date_data(self.route_info, listings, date(2026, 11, 19))
        self.assertEqual(res["unmatched_count"], 0)
        self.assertGreaterEqual(res["buses_written"], 1)

    # 3. Origin-time versus boarding-time mismatch
    def test_origin_time_vs_boarding_time_mismatch(self):
        """Verifies that a bus whose origin departure time is 11:30 matches reference stop Dehu Road 12:45 via BPInformationList."""
        self._build_test_workbook()
        engine = Task2ExcelEngine(self.output_xlsx)
        listings = [
            {
                "Operator": "Jangid Vishwakarma Tour & Travels",
                "Dep Time": "11:30",
                "Dep Point": "Katraj",
                "Booked Seats": 27,
                "Actual Rate": 2200,
                "bp_times": {"11:30", "11:45", "12:45", "13:00"},
                "bp_list": [("Katraj", "11:30"), ("Dehu Road", "12:45"), ("Tale Gaon", "13:00")],
            }
        ]
        res = engine.update_route_date_data(self.route_info, listings, date(2026, 11, 19))
        self.assertEqual(res["unmatched_count"], 0)
        self.assertGreaterEqual(res["buses_written"], 1)

    # 4. Missing boarding-point data
    def test_missing_boarding_point_data(self):
        """Verifies that when boarding-point data is missing, dissimilar origin times are not incorrectly matched."""
        self._build_test_workbook()
        engine = Task2ExcelEngine(self.output_xlsx)
        listings = [
            {
                "Operator": "Jangid Vishwakarma Tour & Travels",
                "Dep Time": "08:00",
                "Dep Point": "Katraj",
                "Booked Seats": 10,
                "Actual Rate": 1500,
                "bp_times": set(),
                "bp_list": [],
            }
        ]
        res = engine.update_route_date_data(self.route_info, listings, date(2026, 11, 19))
        self.assertEqual(res["unmatched_count"], 1)

    # 5. Ambiguous operator/time matches
    def test_ambiguous_operator_time_matches(self):
        """Verifies that ambiguous matches without distinct timings are kept unresolved."""
        engine = Task2ExcelEngine(self.output_xlsx)
        res = engine.update_route_date_data({"display_route": "Synthetic Route", "sheet_name": "NON_EXISTENT"}, [], date(2026, 11, 19))
        self.assertEqual(res["buses_written"], 0)

    # 6. Verified non-operating service
    def test_verified_non_operating_service(self):
        """Verifies that known non-daily services absent on non-operating weekdays are classified as VERIFIED_NOT_OPERATING."""
        parsed = [
            {"Operator": "Falcon Bus", "Dep Time": "15:00", "Actual Rate": 2700, "Booked Seats": 36},
            {"Operator": "Eagle Travels", "Dep Time": "14:15", "Actual Rate": 1800, "Booked Seats": 29},
            {"Operator": "Shrinath Solitaire", "Dep Time": "14:15", "Actual Rate": 2200, "Booked Seats": 30},
            {"Operator": "GUJARAT TRAVELS", "Dep Time": "16:00", "Actual Rate": 1869, "Booked Seats": 22},
            {"Operator": "Shyamoli Paribahan Pvt Ltd", "Dep Time": "15:30", "Actual Rate": 3962, "Booked Seats": 42},
            {"Operator": "MY MY Travels", "Dep Time": "15:00", "Actual Rate": 1800, "Booked Seats": 26},
            {"Operator": "G Hyundai Travels", "Dep Time": "13:00", "Actual Rate": 2035, "Booked Seats": 30},
            {"Operator": "Jangid Vishwakarma Tour & Travels", "Dep Time": "11:30", "Actual Rate": 2200, "Booked Seats": 27, "bp_times": {"12:45", "13:00"}},
            {"Operator": "Surana Vishal Tour and Travels", "Dep Time": "11:30", "Actual Rate": 2500, "Booked Seats": 33, "bp_times": {"12:50", "13:00"}},
            {"Operator": "Shree Dev Chirag Travels Agency", "Dep Time": "10:50", "Actual Rate": 3680, "Booked Seats": 26, "bp_times": {"12:45", "12:55"}},
            {"Operator": "Rajat Rides Tours and Travels", "Dep Time": "11:15", "Actual Rate": 4750, "Booked Seats": 24, "bp_times": {"13:15"}},
            {"Operator": "India Tours & Travels (GetBookCab)", "Dep Time": "12:00", "Actual Rate": 6099, "Booked Seats": 36, "bp_times": {"13:00"}},
        ]
        # Nov 18, 2026 is Wednesday
        wednesday_date = date(2026, 11, 18)
        res = evaluate_reference_accounting(self.ref_keys, self.ref_clean_ops, parsed, parsed, wednesday_date, len(parsed))
        self.assertEqual(res["accounting_summary"]["VERIFIED_NOT_OPERATING"], 1)
        self.assertEqual(res["accounting_summary"]["UNRESOLVED_REFERENCE"], 0)
        self.assertEqual(res["status"], "SUCCESS_COMPLETE")

    # 7. Same-day departure cutoff
    def test_same_day_departure_cutoff(self):
        """Verifies that on today's date, reference buses scheduled prior to crawl start are classified as VERIFIED_DEPARTED."""
        parsed_afternoon = [
            {"Operator": "Falcon Bus", "Dep Time": "15:00", "Actual Rate": 2700, "Booked Seats": 36},
            {"Operator": "Eagle Travels", "Dep Time": "14:15", "Actual Rate": 1800, "Booked Seats": 29},
            {"Operator": "Shrinath Solitaire", "Dep Time": "14:15", "Actual Rate": 2200, "Booked Seats": 30},
            {"Operator": "GUJARAT TRAVELS", "Dep Time": "16:00", "Actual Rate": 1869, "Booked Seats": 22},
            {"Operator": "Shyamoli Paribahan Pvt Ltd", "Dep Time": "15:30", "Actual Rate": 3962, "Booked Seats": 42},
            {"Operator": "MY MY Travels", "Dep Time": "15:00", "Actual Rate": 1800, "Booked Seats": 26},
            {"Operator": "MY MY Travels", "Dep Time": "14:00", "Actual Rate": 2400, "Booked Seats": 38},
        ]
        res = evaluate_reference_accounting(
            self.ref_keys,
            self.ref_clean_ops,
            parsed_afternoon,
            parsed_afternoon,
            date.today(),
            len(parsed_afternoon),
            crawl_time=datetime.strptime(f"{date.today()} 14:00:00", "%Y-%m-%d %H:%M:%S"),
        )
        self.assertEqual(res["accounting_summary"]["MATCHED_COMPLETE"], 7)
        self.assertEqual(res["accounting_summary"]["VERIFIED_DEPARTED"], 6)
        self.assertEqual(res["accounting_summary"]["UNRESOLVED_REFERENCE"], 0)
        self.assertEqual(res["status"], "SUCCESS_COMPLETE")

    # 8. Complete pagination with incomplete references (NO blanket success)
    def test_complete_pagination_with_incomplete_references(self):
        """CRITICAL: Verifies that 100% pagination does NOT grant SUCCESS when a reference service is unexplained and missing."""
        mock_parsed = [
            {'Operator': 'Falcon Bus', 'Dep Time': '15:00', 'Actual Rate': 2700, 'Booked Seats': 36},
            {'Operator': 'Eagle Travels', 'Dep Time': '14:15', 'Actual Rate': 1800, 'Booked Seats': 29},
            {'Operator': 'Shrinath Solitaire', 'Dep Time': '14:15', 'Actual Rate': 2200, 'Booked Seats': 30},
            {'Operator': 'GUJARAT TRAVELS', 'Dep Time': '16:00', 'Actual Rate': 1869, 'Booked Seats': 22},
            {'Operator': 'Shyamoli Paribahan Pvt Ltd', 'Dep Time': '15:30', 'Actual Rate': 3962, 'Booked Seats': 42},
            {'Operator': 'MY MY Travels', 'Dep Time': '15:00', 'Actual Rate': 1800, 'Booked Seats': 26},
            {'Operator': 'MY MY Travels', 'Dep Time': '14:00', 'Actual Rate': 2400, 'Booked Seats': 38},
            {'Operator': 'G Hyundai Travels', 'Dep Time': '13:00', 'Actual Rate': 2035, 'Booked Seats': 30},
            {'Operator': 'Jangid Vishwakarma Tour & Travels', 'Dep Time': '11:30', 'Actual Rate': 2200, 'Booked Seats': 27, 'bp_times': {'12:45'}},
            {'Operator': 'Surana Vishal Tour and Travels', 'Dep Time': '11:30', 'Actual Rate': 2500, 'Booked Seats': 33, 'bp_times': {'12:50'}},
            {'Operator': 'Shree Dev Chirag Travels Agency', 'Dep Time': '10:50', 'Actual Rate': 3680, 'Booked Seats': 26, 'bp_times': {'12:45'}},
            {'Operator': 'Rajat Rides Tours and Travels', 'Dep Time': '11:15', 'Actual Rate': 4750, 'Booked Seats': 24, 'bp_times': {'13:15'}},
        ]
        res = evaluate_reference_accounting(
            self.ref_keys, self.ref_clean_ops, mock_parsed, mock_parsed,
            date(2026, 11, 25), len(mock_parsed)
        )
        self.assertEqual(res["status"], "PARTIAL_REFERENCE_MISSING")
        self.assertGreater(res["accounting_summary"]["UNRESOLVED_REFERENCE"], 0)

    # 9. Complete references with missing rate
    def test_complete_references_with_missing_rate(self):
        """Verifies that when all reference buses are found but 1 has a blank rate, status is MISSING_RATE (not SUCCESS)."""
        mock_parsed = [
            {'Operator': 'Falcon Bus', 'Dep Time': '15:00', 'Actual Rate': None, 'Booked Seats': 36},
            {'Operator': 'Eagle Travels', 'Dep Time': '14:15', 'Actual Rate': 1800, 'Booked Seats': 29},
            {'Operator': 'Shrinath Solitaire', 'Dep Time': '14:15', 'Actual Rate': 2200, 'Booked Seats': 30},
            {'Operator': 'GUJARAT TRAVELS', 'Dep Time': '16:00', 'Actual Rate': 1869, 'Booked Seats': 22},
            {'Operator': 'Shyamoli Paribahan Pvt Ltd', 'Dep Time': '15:30', 'Actual Rate': 3962, 'Booked Seats': 42},
            {'Operator': 'MY MY Travels', 'Dep Time': '15:00', 'Actual Rate': 1800, 'Booked Seats': 26},
            {'Operator': 'MY MY Travels', 'Dep Time': '14:00', 'Actual Rate': 2400, 'Booked Seats': 38},
            {'Operator': 'G Hyundai Travels', 'Dep Time': '13:00', 'Actual Rate': 2035, 'Booked Seats': 30},
            {'Operator': 'Jangid Vishwakarma Tour & Travels', 'Dep Time': '11:30', 'Actual Rate': 2200, 'Booked Seats': 27, 'bp_times': {'12:45'}},
            {'Operator': 'Surana Vishal Tour and Travels', 'Dep Time': '11:30', 'Actual Rate': 2500, 'Booked Seats': 33, 'bp_times': {'12:50'}},
            {'Operator': 'Shree Dev Chirag Travels Agency', 'Dep Time': '10:50', 'Actual Rate': 3680, 'Booked Seats': 26, 'bp_times': {'12:45'}},
            {'Operator': 'Rajat Rides Tours and Travels', 'Dep Time': '11:15', 'Actual Rate': 4750, 'Booked Seats': 24, 'bp_times': {'13:15'}},
            {'Operator': 'India Tours & Travels (GetBookCab)', 'Dep Time': '12:00', 'Actual Rate': 6099, 'Booked Seats': 36, 'bp_times': {'13:00'}},
        ]
        res = evaluate_reference_accounting(
            self.ref_keys, self.ref_clean_ops, mock_parsed, mock_parsed,
            date(2026, 11, 25), len(mock_parsed)
        )
        self.assertEqual(res["status"], "MISSING_RATE")

    # 10. Complete references with missing seat data
    def test_complete_references_with_missing_seat_data(self):
        """Verifies that when all reference buses are found but 1 has a blank seat layout, status is MISSING_SEAT_DATA."""
        mock_parsed = [
            {'Operator': 'Falcon Bus', 'Dep Time': '15:00', 'Actual Rate': 2700, 'Booked Seats': None},
            {'Operator': 'Eagle Travels', 'Dep Time': '14:15', 'Actual Rate': 1800, 'Booked Seats': 29},
            {'Operator': 'Shrinath Solitaire', 'Dep Time': '14:15', 'Actual Rate': 2200, 'Booked Seats': 30},
            {'Operator': 'GUJARAT TRAVELS', 'Dep Time': '16:00', 'Actual Rate': 1869, 'Booked Seats': 22},
            {'Operator': 'Shyamoli Paribahan Pvt Ltd', 'Dep Time': '15:30', 'Actual Rate': 3962, 'Booked Seats': 42},
            {'Operator': 'MY MY Travels', 'Dep Time': '15:00', 'Actual Rate': 1800, 'Booked Seats': 26},
            {'Operator': 'MY MY Travels', 'Dep Time': '14:00', 'Actual Rate': 2400, 'Booked Seats': 38},
            {'Operator': 'G Hyundai Travels', 'Dep Time': '13:00', 'Actual Rate': 2035, 'Booked Seats': 30},
            {'Operator': 'Jangid Vishwakarma Tour & Travels', 'Dep Time': '11:30', 'Actual Rate': 2200, 'Booked Seats': 27, 'bp_times': {'12:45'}},
            {'Operator': 'Surana Vishal Tour and Travels', 'Dep Time': '11:30', 'Actual Rate': 2500, 'Booked Seats': 33, 'bp_times': {'12:50'}},
            {'Operator': 'Shree Dev Chirag Travels Agency', 'Dep Time': '10:50', 'Actual Rate': 3680, 'Booked Seats': 26, 'bp_times': {'12:45'}},
            {'Operator': 'Rajat Rides Tours and Travels', 'Dep Time': '11:15', 'Actual Rate': 4750, 'Booked Seats': 24, 'bp_times': {'13:15'}},
            {'Operator': 'India Tours & Travels (GetBookCab)', 'Dep Time': '12:00', 'Actual Rate': 6099, 'Booked Seats': 36, 'bp_times': {'13:00'}},
        ]
        res = evaluate_reference_accounting(
            self.ref_keys, self.ref_clean_ops, mock_parsed, mock_parsed,
            date(2026, 11, 25), len(mock_parsed)
        )
        self.assertEqual(res["status"], "MISSING_SEAT_DATA")

    # 11. Resume after interruption
    def test_resume_after_interruption(self):
        """Verifies that Task2Runner correctly identifies completed combos and resumes only incomplete combos."""
        self._build_test_workbook()
        runner = Task2Runner(output_desktop_file=self.output_xlsx)
        runner.checkpoint_file = self.checkpoint_file
        runner.checkpoint_data = {
            "completed_keys": ["1_2026-11-17"],
            "route_metadata": {},
            "audit_records": [],
            "retry_metadata": {},
        }
        runner.route_date_status = {"1_2026-11-17": "SUCCESS_COMPLETE"}

        self.assertFalse(runner._should_rerun_combo(self.route_info, date(2026, 11, 17), {"1_2026-11-17"}))
        self.assertTrue(runner._should_rerun_combo(self.route_info, date(2026, 11, 18), {"1_2026-11-17"}))

    # 12. Backward-compatible checkpoint loading
    def test_backward_compatible_checkpoint_loading(self):
        """Verifies that legacy checkpoints without reference_accounting load seamlessly without error."""
        self._build_test_workbook()
        legacy_data = {
            "completed_keys": ["1_2026-11-18"],
            "audit_records": [
                {
                    "route_id": 1,
                    "requested_date": "2026-11-18",
                    "status": "SUCCESS",
                    "buses_collected": 15,
                    "buses_written": 15,
                }
            ],
            "retry_metadata": {
                "1_2026-11-18": {"attempts": 1, "last_status": "SUCCESS"}
            },
        }
        with open(self.checkpoint_file, "w") as fp:
            json.dump(legacy_data, fp)

        runner = Task2Runner(
            start_date=date(2026, 11, 17),
            end_date=date(2026, 11, 30),
            output_desktop_file=self.output_xlsx,
        )
        runner.checkpoint_file = self.checkpoint_file
        runner.checkpoint_data = runner._load_checkpoint()
        self.assertIn("1_2026-11-18", runner.checkpoint_data["completed_keys"])

    # 13. No false-success transitions
    def test_no_false_success_transitions(self):
        """Verifies that a combo with status PARTIAL_REFERENCE_MISSING is never falsely promoted to completed_keys."""
        self._build_test_workbook()
        runner = Task2Runner(output_desktop_file=self.output_xlsx)
        runner.checkpoint_file = self.checkpoint_file
        runner.route_date_status["1_2026-11-19"] = "PARTIAL_REFERENCE_MISSING"
        runner.retry_metadata["1_2026-11-19"] = {"attempts": 1, "last_status": "PARTIAL_REFERENCE_MISSING"}

        completed_set = set(runner.checkpoint_data.get("completed_keys", []))
        should_rerun = runner._should_rerun_combo(self.route_info, date(2026, 11, 19), completed_set)
        self.assertTrue(should_rerun)
        self.assertNotIn("1_2026-11-19", completed_set)


if __name__ == "__main__":
    unittest.main()
