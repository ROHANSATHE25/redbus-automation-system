"""
Independent Golden Regression, Integration, Concurrency & Mutation Test Suite
for RedBus Automation Pricing & Booked Seats Protection (v2.0.0).

All expected values are independently established from first principles —
NEVER computed by calling the production functions under test.
"""

import concurrent.futures
import os
import sqlite3
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List
from unittest import mock

import openpyxl

import rate_calculator as rc
from crawler_task1 import RedBusTask1Crawler
from crawler_task2 import Task2RedBusCrawler


def _seat(
    sid: str,
    *,
    available: Any = True,
    blocked: bool = False,
    reserved: bool = False,
    seat_status: str = "",
    seat_type: str = "SLEEPER",
    z: Any = None,
    amount: Any = None,
    gst: float = 0.0,
    dp: Any = None,
    op: Any = None,
    basic_fare: Any = None,
    is_offer: bool = False,
    width: int = 2,
    height: int = 1,
) -> Dict[str, Any]:
    fares: Dict[str, Any] = {
        "seatType": seat_type,
        "BusOperatorGST": gst,
        "GST": 0,
        "tax": 0,
    }
    if amount is not None:
        fares["amount"] = amount
    if dp is not None:
        fares["DP"] = dp
    if op is not None:
        fares["OP"] = op
    if basic_fare is not None:
        fares["basicFare"] = basic_fare
    s: Dict[str, Any] = {
        "Id": sid,
        "fares": fares,
        "Width": width,
        "Height": height,
        "IsOffer": is_offer,
    }
    if available is not None:
        s["IsAvailable"] = available
    if blocked:
        s["IsBlocked"] = True
    if reserved:
        s["IsReserved"] = True
    if seat_status:
        s["seatStatus"] = seat_status
    if z is not None:
        s["Z"] = z
    return s


class TestGoldenActualRate(unittest.TestCase):
    """Section 2 & 7: ACTUAL RATE = Exact Final RedBus Listing Card Rate."""

    def test_discounted_campaign_fare_never_original_crossed_out(self):
        bus = {
            "operatorOfferCampaign": {
                "Vld": True,
                "CmpgList": [{"OriginalPrices": [2043], "DiscountedPrices": [1943]}],
            },
            "fareList": [2043, 2543],
        }
        val, st = rc.extract_listing_actual_rate_with_status(bus)
        self.assertEqual(val, 1943.0)
        self.assertEqual(st, rc.STATUS_VERIFIED)

    def test_non_discounted_normal_listing_fare(self):
        bus = {"cardFare": 2043, "fareList": [2043, 2500]}
        val, st = rc.extract_listing_actual_rate_with_status(bus)
        self.assertEqual(val, 2043.0)
        self.assertEqual(st, rc.STATUS_VERIFIED)

    def test_direct_top_level_discounted_fare_priority(self):
        bus = {"cardFare": 2043, "discountedFare": 1899, "fareList": [2043]}
        val, st = rc.extract_listing_actual_rate_with_status(bus)
        self.assertEqual(val, 1899.0)
        self.assertEqual(st, rc.STATUS_VERIFIED)

    def test_fare_details_by_seat_type_discounted_and_base(self):
        bus_disc = {
            "fareDetailsBySeatType": {
                "SLEEPER": [{"basePrice": 2200, "discountedPrice": 1990}]
            }
        }
        self.assertEqual(rc.extract_listing_actual_rate(bus_disc), 1990.0)

        bus_norm = {
            "fareDetailsBySeatType": {
                "SEATER": [{"basePrice": 1250}],
                "SLEEPER": [{"basePrice": 1850}],
            }
        }
        self.assertEqual(rc.extract_listing_actual_rate(bus_norm), 1250.0)

    def test_missing_listing_fare_returns_unverified_never_zero(self):
        bus = {"fareList": [0, -100, None], "cardFare": None}
        val, st = rc.extract_listing_actual_rate_with_status(bus)
        self.assertIsNone(val)
        self.assertEqual(st, rc.STATUS_ACTUAL_RATE_UNVERIFIED)

    def test_changed_source_schema_triggers_schema_changed_status(self):
        bus = {"travelsName": "Future Bus", "newRedBusPriceV9": 1500}
        val, st = rc.extract_listing_actual_rate_with_status(bus)
        self.assertIsNone(val)
        self.assertEqual(st, rc.STATUS_SOURCE_SCHEMA_CHANGED)


class TestGoldenAverageAndBasicRate(unittest.TestCase):
    """Sections 3 & 4: AVERAGE RATE (MODE) & BASIC RATE (MAX original/base)."""

    def test_mode_exact_example_from_specification(self):
        # 4x1943, 12x2043, 6x2543, 3x3043 -> MODE = 2043 (NOT mean 2263, NOT min, NOT max)
        seats = []
        idx = 1
        for fare, cnt in [(1943, 4), (2043, 12), (2543, 6), (3043, 3)]:
            for _ in range(cnt):
                seats.append(_seat(f"S{idx}", available=True, amount=fare, basic_fare=fare))
                idx += 1
        res = rc.calculate_seat_layout_rates({"seatlist": seats})
        self.assertTrue(res["seat_layout_complete"])
        self.assertEqual(res["average_rate"], 2043.0)
        self.assertEqual(res["basic_rate"], 3043.0)
        self.assertEqual(res["rate_status"], rc.STATUS_VERIFIED)

    def test_mode_deterministic_lowest_tie_break(self):
        seats = [
            _seat("L1", amount=1800, basic_fare=1800),
            _seat("L2", amount=1800, basic_fare=1800),
            _seat("U1", amount=1500, basic_fare=1500),
            _seat("U2", amount=1500, basic_fare=1500),
        ]
        res = rc.calculate_seat_layout_rates({"seatlist": seats})
        self.assertEqual(res["average_rate"], 1500.0)
        self.assertTrue(res["average_rate_tie"])
        self.assertEqual(res["average_rate_tied_modes"], [1500.0, 1800.0])

    def test_basic_rate_exact_max_original_base_example(self):
        # L1=2200, L2=2500, L3=3000, U1=4000, U2=4900 (discounted DP=3900) -> BASIC = 4900
        seats = [
            _seat("L1", z=0, dp=2000, op=2200, is_offer=True),
            _seat("L2", z=0, dp=2300, op=2500, is_offer=True),
            _seat("L3", z=0, dp=2800, op=3000, is_offer=True),
            _seat("U1", z=1, dp=3500, op=4000, is_offer=True),
            _seat("U2", z=1, dp=3900, op=4900, is_offer=True),
        ]
        res = rc.calculate_seat_layout_rates({"seatlist": seats})
        self.assertEqual(res["basic_rate"], 4900.0)
        self.assertEqual(res["basic_rate_status"], rc.STATUS_VERIFIED)

    def test_discounted_seat_without_original_fare_marks_basic_unverified(self):
        # Discounted DP only, NO OP/basicFare/higher amount -> MUST NOT use DP as Basic Rate
        seats = [
            _seat("L1", dp=1500, is_offer=True),
            _seat("L2", dp=1500, is_offer=True),
        ]
        res = rc.calculate_seat_layout_rates({"seatlist": seats})
        self.assertEqual(res["average_rate"], 1500.0)
        self.assertIsNone(res["basic_rate"])
        self.assertEqual(res["basic_rate_status"], rc.STATUS_BASIC_RATE_UNVERIFIED)

        # Crawler wrapper MUST propagate basic_rate_status (never false VERIFIED!)
        b_val, b_st = RedBusTask1Crawler._extract_basic_rate_with_status({}, {"seatlist": seats})
        self.assertIsNone(b_val)
        self.assertEqual(b_st, rc.STATUS_BASIC_RATE_UNVERIFIED)
        b_val2, b_st2 = Task2RedBusCrawler._extract_basic_rate_with_status({}, {"seatlist": seats})
        self.assertIsNone(b_val2)
        self.assertEqual(b_st2, rc.STATUS_BASIC_RATE_UNVERIFIED)

    def test_consistent_explicit_gst_treatment_no_arbitrary_5pct(self):
        # Explicit GST=50 on amount=1050 -> both current and base fare = 1000.00 (no float noise)
        # Seat with GST=0 and amount=1200 -> remains exact 1200.00 (no arbitrary 5% cut!)
        seats = [
            _seat("L1", amount=1050, gst=50),
            _seat("L2", amount=1050, gst=50),
            _seat("U1", amount=1200, gst=0),
        ]
        res = rc.calculate_seat_layout_rates({"seatlist": seats})
        self.assertEqual(res["average_rate"], 1000.0)
        self.assertEqual(res["basic_rate"], 1200.0)


class TestGoldenBookedTotalAndBookPercent(unittest.TestCase):
    """Sections 5 & 6: BOOKED SEATS, TOTAL SEATS, BOOK PERCENT."""

    def test_upper_lower_decks_same_number_preserved_and_same_deck_dupes_removed(self):
        seats = [
            _seat("1", z=0, available=False, amount=1500),  # Lower 1 booked
            _seat("1", z=0, available=False, amount=1500),  # Duplicate Lower 1 -> ignored
            _seat("1", z=1, available=True, amount=1800),   # Upper 1 available -> preserved!
            _seat("2", z=1, available=False, amount=1800),  # Upper 2 booked
            _seat("RB_EXIT", z=0, available=False, amount=1500),  # Non-passenger -> excluded
            _seat("AISLE_1", z=0, available=False, seat_type="AISLE", width=0, height=0),
        ]
        res = rc.calculate_booked_and_total_seats_with_status({"seatlist": seats})
        self.assertEqual(res["total_seats"], 3)
        self.assertEqual(res["booked_seats"], 2)
        self.assertEqual(res["available_seats"], 1)
        self.assertEqual(res["book_percent"], 66.67)
        self.assertEqual(res["booked_seats_status"], rc.STATUS_VERIFIED)

    def test_blocked_and_reserved_seats_not_counted_as_booked(self):
        seats = (
            [_seat(f"B{i}", available=False, amount=1500) for i in range(18)]
            + [_seat(f"A{i}", available=True, amount=1500) for i in range(19)]
            + [_seat("BLK1", available=False, blocked=True, amount=1500)]
            + [_seat("RES1", available=False, reserved=True, amount=1500)]
            + [_seat("QT1", available=False, seat_status="QUOTA_BLOCKED", amount=1500)]
        )
        res = rc.calculate_booked_and_total_seats_with_status({"seatlist": seats})
        self.assertEqual(res["total_seats"], 40)
        self.assertEqual(res["booked_seats"], 18)
        self.assertEqual(res["blocked_reserved_seats"], 3)
        self.assertEqual(res["book_percent"], 45.0)
        self.assertEqual(res["booked_seats_status"], rc.STATUS_VERIFIED)

    def test_fully_booked_and_completely_available_buses(self):
        full = [_seat(f"S{i}", available=False, amount=2000) for i in range(30)]
        r_full = rc.calculate_booked_and_total_seats_with_status({"seatlist": full})
        self.assertEqual(r_full["booked_seats"], 30)
        self.assertEqual(r_full["total_seats"], 30)
        self.assertEqual(r_full["book_percent"], 100.0)

        empty = [_seat(f"S{i}", available=True, amount=2000) for i in range(30)]
        r_empty = rc.calculate_booked_and_total_seats_with_status({"seatlist": empty})
        self.assertEqual(r_empty["booked_seats"], 0)
        self.assertEqual(r_empty["total_seats"], 30)
        self.assertEqual(r_empty["book_percent"], 0.0)

    def test_incomplete_and_unknown_availability_never_zero_bookings(self):
        # Missing layout
        r_none = rc.calculate_booked_and_total_seats_with_status(None)
        self.assertIsNone(r_none["booked_seats"])
        self.assertEqual(r_none["booked_seats_status"], rc.STATUS_PARTIAL_SEAT_LAYOUT_MISSING)

        # Incomplete flagged layout
        r_inc = rc.calculate_booked_and_total_seats_with_status(
            {"incomplete": True, "seatlist": [_seat("S1", available=True)]}
        )
        self.assertIsNone(r_inc["booked_seats"])
        self.assertEqual(r_inc["booked_seats_status"], rc.STATUS_PARTIAL_SEAT_LAYOUT_MISSING)

        # Partial seat count < expected
        r_part = rc.calculate_booked_and_total_seats_with_status(
            {"seatlist": [_seat("S1", available=True)]}, expected_total_seats=40
        )
        self.assertIsNone(r_part["booked_seats"])
        self.assertEqual(r_part["booked_seats_status"], rc.STATUS_PARTIAL_SEAT_LAYOUT_MISSING)

        # Unknown availability seat
        r_unk = rc.calculate_booked_and_total_seats_with_status(
            {"seatlist": [_seat("S1", available=True), _seat("S2", available=None)]}
        )
        self.assertIsNone(r_unk["booked_seats"])
        self.assertEqual(r_unk["booked_seats_status"], rc.STATUS_BOOKED_SEATS_UNVERIFIED)

    def test_book_percent_invariants(self):
        self.assertEqual(rc.calculate_book_percent(18, 40), 45.0)
        self.assertEqual(rc.calculate_book_percent(0, 40), 0.0)
        self.assertEqual(rc.calculate_book_percent(40, 40), 100.0)
        self.assertIsNone(rc.calculate_book_percent(None, 40))
        self.assertIsNone(rc.calculate_book_percent(10, 0))
        self.assertIsNone(rc.calculate_book_percent(45, 40))
        self.assertIsNone(rc.calculate_book_percent(-1, 40))


class TestTask1Task2SyncAndIsolation(unittest.TestCase):
    """Sections 7, 8, 13, 15, 17, 19: Sync, Multi-Date, Concurrency, Excel Mapping."""

    def _sample_bus_and_layout(self, doj: str, card_fare: float, booked_cnt: int, total_cnt: int = 40):
        bus = {
            "travelsName": "Golden Express",
            "operatorId": 501,
            "routeId": 9001,
            "busType": "Volvo 9600 AC Sleeper",
            "departureTime": f"{doj} 21:00:00",
            "arrivalTime": f"{doj} 23:30:00",
            "standardBpName": "Wakad",
            "standardDpName": "Udaipur",
            "doj": doj,
            "operatorOfferCampaign": {
                "Vld": True,
                "CmpgList": [{"OriginalPrices": [card_fare + 100], "DiscountedPrices": [card_fare]}],
            },
            "fareList": [card_fare + 100],
        }
        seats = (
            [_seat(f"B{i}", available=False, dp=card_fare, op=card_fare + 100, is_offer=True) for i in range(booked_cnt)]
            + [_seat(f"A{i}", available=True, dp=card_fare + 100, op=card_fare + 500, is_offer=True) for i in range(total_cnt - booked_cnt)]
        )
        return bus, {"seatlist": seats, "DateOfJourney": doj}

    def test_task1_and_task2_exact_synchronization(self):
        route = {"id": 1, "display_route": "Pune - Udaipur", "state": "Rajasthan", "km": 920, "direction": "ONWARD"}
        t_date = date(2026, 12, 1)
        bus, sl = self._sample_bus_and_layout("2026-12-01", 1943.0, 18, 40)

        t1_rec = RedBusTask1Crawler()._parse_bus_record(bus, sl, route, t_date)
        t2_rec = Task2RedBusCrawler()._parse_bus_record(bus, sl, route, t_date)

        self.assertEqual(t1_rec["Actual Rate"], 1943.0)
        self.assertEqual(t2_rec["Actual Rate"], 1943.0)
        self.assertEqual(t2_rec["Date Rate"], 1943.0)
        self.assertEqual(t1_rec["Actual Rate"], t2_rec["Date Rate"])
        self.assertEqual(t1_rec["Booked Seats"], 18)
        self.assertEqual(t2_rec["Booked Seats"], 18)
        self.assertEqual(t1_rec["Total Seats"], 40)
        self.assertEqual(t2_rec["Total Seats"], 40)
        self.assertEqual(t1_rec["Book Percent"], 45.0)
        self.assertEqual(t2_rec["Book Percent"], 45.0)
        self.assertEqual(t1_rec["calculation_version"], rc.CALCULATION_VERSION)
        self.assertEqual(t2_rec["calculation_version"], rc.CALCULATION_VERSION)

    def test_same_bus_different_travel_dates_isolated(self):
        route = {"id": 1, "display_route": "Pune - Udaipur", "state": "Rajasthan", "km": 920, "direction": "ONWARD"}
        c2 = Task2RedBusCrawler()
        expected = [
            (date(2026, 12, 1), 1943.0, 18),
            (date(2026, 12, 2), 1843.0, 12),
            (date(2026, 12, 3), 1743.0, 9),
            (date(2026, 12, 4), 2043.0, 7),
        ]
        for d, rate, bkd in expected:
            bus, sl = self._sample_bus_and_layout(d.isoformat(), rate, bkd, 40)
            rec = c2._parse_bus_record(bus, sl, route, d)
            self.assertEqual(rec["Date Rate"], rate)
            self.assertEqual(rec["Booked Seats"], bkd)
            self.assertEqual(rec["actual_doj"], d.isoformat())

    def test_concurrent_worker_counts_produce_identical_outputs(self):
        route = {"id": 1, "display_route": "Pune - Udaipur", "state": "Rajasthan", "km": 920, "direction": "ONWARD"}
        dataset = [
            self._sample_bus_and_layout(f"2026-12-{day:02d}", 1500.0 + day * 50, day, 40)
            for day in range(1, 16)
        ]

        def compute_one(idx: int):
            bus, sl = dataset[idx]
            d = date(2026, 12, idx + 1)
            t1 = RedBusTask1Crawler()._parse_bus_record(bus, sl, route, d)
            t2 = Task2RedBusCrawler()._parse_bus_record(bus, sl, route, d)
            return (
                t1["Actual Rate"], t1["Average Rate"], t1["Basic Rate"],
                t1["Booked Seats"], t1["Total Seats"], t1["Book Percent"],
                t2["Date Rate"], t2["Booked Seats"],
            )

        baseline = [compute_one(i) for i in range(len(dataset))]
        for workers in (1, 2, 4, 6):
            with concurrent.futures.ThreadPoolExecutor(max_workers=workers) as ex:
                got = list(ex.map(compute_one, range(len(dataset))))
            self.assertEqual(got, baseline, f"Concurrency mismatch at workers={workers}")

    def test_cross_date_and_cross_bus_contamination_rejected_by_validator(self):
        from validation_pipeline import validate_task1_record, validate_task2_record
        bus, sl = self._sample_bus_and_layout("2026-12-02", 1843.0, 12, 40)
        route = {"id": 1, "display_route": "Pune - Udaipur", "state": "Rajasthan", "km": 920, "direction": "ONWARD"}
        rec = RedBusTask1Crawler()._parse_bus_record(bus, sl, route, date(2026, 12, 1))
        ok1, reasons1 = validate_task1_record(rec, bus, sl, 1, date(2026, 12, 1), execution_id="GOLDEN_TEST")
        self.assertFalse(ok1)
        self.assertTrue(any("CROSS_DATE" in r or "DOJ_MISMATCH" in r for r in reasons1))

        t2_rec = Task2RedBusCrawler()._parse_bus_record(bus, sl, route, date(2026, 12, 1))
        ok2, reasons2 = validate_task2_record(t2_rec, bus, sl, 1, date(2026, 12, 1))
        self.assertFalse(ok2)
        self.assertTrue(any("CROSS_DATE" in r for r in reasons2))

    def test_excel_task1_column_mapping_and_book_percent_no_double_multiply(self):
        from excel_engine_task1 import Task1ExcelEngine
        with tempfile.TemporaryDirectory() as td:
            out_path = os.path.join(td, "test_t1.xlsx")
            tpl_path = str(Path(__file__).resolve().parent / "NEW ROUTE.xlsx")
            eng = Task1ExcelEngine(tpl_path, out_path)
            ws = eng.wb[eng.wb.sheetnames[0]]
            bus = {
                "Operator": "Golden Express",
                "Route": "Pune - Udaipur",
                "State": "Rajasthan",
                "Km": 920,
                "Model Type": "Volvo 9600",
                "Booked Seats": 18,
                "Total Seats": 40,
                "Average Rate": 2043,
                "Basic Rate": 4900,
                "Actual Rate": 1943,
                "Dep Point": "Wakad",
                "Dep Time": datetime(2026, 12, 1, 21, 0),
                "Arr Point": "Udaipur",
                "Arr Time": datetime(2026, 12, 2, 10, 0),
                "Washroom": "Yes",
                "Bus Routes": "Pune > Udaipur",
            }
            eng._write_bus_row(ws, 3, bus, date(2026, 12, 1))
            eng.wb.save(out_path)

            wb_check = openpyxl.load_workbook(out_path, data_only=False)
            ws_c = wb_check[wb_check.sheetnames[0]]
            self.assertEqual(ws_c.cell(3, 7).value, 18)       # BOOKED SEATS
            self.assertEqual(ws_c.cell(3, 8).value, 40)       # TOTAL SEATS
            self.assertEqual(ws_c.cell(3, 9).value, "=G3/H3*100")
            self.assertEqual(ws_c.cell(3, 9).number_format, '0.00"%"')
            self.assertEqual(ws_c.cell(3, 10).value, 2043)    # AVERAGE RATE
            self.assertEqual(ws_c.cell(3, 11).value, 4900)    # BASIC RATE
            self.assertEqual(ws_c.cell(3, 12).value, "=(K3-J3)/K3*100")
            self.assertEqual(ws_c.cell(3, 12).number_format, '0.00"%"')
            self.assertEqual(ws_c.cell(3, 13).value, 1943)    # ACTUAL RATE
            self.assertEqual(ws_c.cell(3, 14).value, "=(K3-M3)/K3*100")
            self.assertEqual(ws_c.cell(3, 14).number_format, '0.00"%"')
            self.assertEqual(ws_c.cell(3, 19).value, "=MOD(R3-P3,1*24)")
            self.assertEqual(ws_c.cell(3, 19).number_format, "[h]:mm")
            wb_check.close()


class TestMandatoryExcelFormulasAndZingbus(unittest.TestCase):
    """Sections 10, 11, 12, 18: Mandatory Exact Formulas, Row-Shift Reconciliation & ZINGBUS Case."""

    def test_zingbus_plus_conditional_expected_values(self):
        # Independent expected calculations for supplied ZINGBUS PLUS example
        self.assertEqual(rc.calculate_book_percent(16, 34), 47.06)
        self.assertEqual(rc.calculate_basic_per_rate_high(1026, 631), 38.50)
        self.assertEqual(rc.calculate_discount_percent(1026, 580), 43.47)
        mins, st = rc.calculate_running_hours_minutes(
            datetime(2026, 12, 1, 22, 55), datetime(2026, 12, 2, 5, 10)
        )
        self.assertEqual(st, rc.STATUS_VERIFIED)
        self.assertEqual(mins, 6 * 60 + 15)  # 06:15

    def test_zingbus_discounted_listing_extracts_580(self):
        bus = {
            "travelsName": "zingbus plus",
            "fareList": [663, 960],
            "operatorOfferCampaign": {
                "Vld": True,
                "CmpgList": [{"OriginalPrices": [663, 960], "DiscountedPrices": [580, 840]}],
            },
        }
        val, st = rc.extract_listing_actual_rate_with_status(bus)
        self.assertEqual(val, 580.0)
        self.assertEqual(st, rc.STATUS_VERIFIED)

    def test_running_hours_same_day_overnight_multiday_and_invalid(self):
        m1, s1 = rc.calculate_running_hours_minutes(datetime(2026, 12, 1, 8, 0), datetime(2026, 12, 1, 14, 30))
        self.assertEqual((m1, s1), (390, rc.STATUS_VERIFIED))
        m2, s2 = rc.calculate_running_hours_minutes(datetime(2026, 12, 1, 22, 0), datetime(2026, 12, 3, 2, 0))
        self.assertEqual((m2, s2), (28 * 60, rc.STATUS_VERIFIED))
        m3, s3 = rc.calculate_running_hours_minutes(datetime(2026, 12, 2, 10, 0), datetime(2026, 12, 1, 22, 0))
        self.assertEqual((m3, s3), (None, rc.STATUS_INVALID_DATETIME))
        m4, s4 = rc.calculate_running_hours_minutes("2026-12-01 22:00", datetime(2026, 12, 2, 5, 0))
        self.assertEqual((m4, s4), (None, rc.STATUS_INVALID_DATETIME))

    def test_zero_denominator_and_missing_formula_inputs(self):
        self.assertIsNone(rc.calculate_basic_per_rate_high(0, 500))
        self.assertIsNone(rc.calculate_basic_per_rate_high(None, 500))
        self.assertIsNone(rc.calculate_discount_percent(0, 500))
        self.assertIsNone(rc.calculate_discount_percent(1000, None))

    def test_dynamic_row_formulas_and_delete_row_reconciliation(self):
        from excel_engine_task1 import Task1ExcelEngine
        with tempfile.TemporaryDirectory() as td:
            out_path = os.path.join(td, "test_shift.xlsx")
            tpl_path = str(Path(__file__).resolve().parent / "NEW ROUTE.xlsx")
            eng = Task1ExcelEngine(tpl_path, out_path)
            ws = eng.wb[eng.wb.sheetnames[0]]
            for r in (3, 4, 5):
                eng._write_bus_row(ws, r, {
                    "Operator": f"Bus {r}", "Route": "Pune - Hyderabad", "State": "Telangana",
                    "Km": 560, "Booked Seats": 16, "Total Seats": 34,
                    "Average Rate": 631, "Basic Rate": 1026, "Actual Rate": 580,
                    "Dep Time": datetime(2026, 12, 1, 22, 55), "Arr Time": datetime(2026, 12, 2, 5, 10),
                }, date(2026, 12, 1))
            # Simulate row deletion that previously shifted Row 4 -> Row 3 with stale Row 4 refs
            ws.delete_rows(3, 1)
            eng.reconcile_sheet_formulas(ws)
            for r in (3, 4):
                self.assertEqual(ws.cell(r, 9).value, f"=G{r}/H{r}*100")
                self.assertEqual(ws.cell(r, 9).number_format, '0.00"%"')
                self.assertEqual(ws.cell(r, 12).value, f"=(K{r}-J{r})/K{r}*100")
                self.assertEqual(ws.cell(r, 14).value, f"=(K{r}-M{r})/K{r}*100")
                self.assertEqual(ws.cell(r, 19).value, f"=MOD(R{r}-P{r},1*24)")
                self.assertEqual(ws.cell(r, 19).number_format, "[h]:mm")


def run_golden_regression_suite(verbose: bool = False) -> Dict[str, Any]:
    """Runs all independent golden unit, integration, and concurrency tests."""
    loader = unittest.TestLoader()
    suite = unittest.TestSuite()
    for cls in (
        TestGoldenActualRate,
        TestGoldenAverageAndBasicRate,
        TestGoldenBookedTotalAndBookPercent,
        TestTask1Task2SyncAndIsolation,
        TestMandatoryExcelFormulasAndZingbus,
    ):
        suite.addTests(loader.loadTestsFromTestCase(cls))

    runner = unittest.TextTestRunner(verbosity=2 if verbose else 0, stream=open(os.devnull, "w") if not verbose else None)
    res = runner.run(suite)
    return {
        "passed": res.wasSuccessful(),
        "tests_run": res.testsRun,
        "failures": len(res.failures),
        "errors": len(res.errors),
        "failure_messages": [str(f[1]) for f in res.failures + res.errors],
    }


def run_mutation_tests() -> Dict[str, Any]:
    """
    Section 13: Mutation Testing.
    Intentionally injects 5 business-logic bugs and verifies that the Golden Regression
    Suite detects EVERY SINGLE ONE (100% kill rate).
    """
    mutations = [
        (
            "actual_rate_returns_crossed_out_original",
            "extract_listing_actual_rate_with_status",
            lambda bus: (2043.0, rc.STATUS_VERIFIED),
        ),
        (
            "average_rate_uses_arithmetic_mean",
            "calculate_mode_with_tie_info",
            lambda fares: {
                "average_rate": round(sum(fares) / len(fares), 2) if fares else None,
                "is_tie": False,
                "tied_modes": [],
                "mode_frequency": 1,
                "valid_count": len(fares),
            },
        ),
        (
            "basic_rate_uses_discounted_dp",
            "parse_seat_original_base_fare",
            lambda seat: rc.parse_seat_fare(seat),
        ),
        (
            "booked_seats_counts_blocked_as_booked",
            "classify_seat_status",
            lambda seat: "BOOKED" if seat.get("IsAvailable") is False else "AVAILABLE",
        ),
        (
            "book_percent_broken_division",
            "calculate_book_percent",
            lambda b, t: 0.0,
        ),
        (
            "formula_wrong_row_reference",
            "build_task1_row_formulas",
            lambda r: {
                9: (f"=G{r+1}/H{r+1}*100", '0.00"%"'),
                12: (f"=(K{r+1}-J{r+1})/K{r+1}*100", '0.00"%"'),
                14: (f"=(K{r+1}-M{r+1})/K{r+1}*100", '0.00"%"'),
                19: (f"=MOD(R{r+1}-P{r+1},1*24)", "[h]:mm"),
            },
        ),
        (
            "formula_wrong_percentage_number_format",
            "build_task1_row_formulas",
            lambda r: {
                9: (f"=G{r}/H{r}*100", "0.00%"),
                12: (f"=(K{r}-J{r})/K{r}*100", "0.00%"),
                14: (f"=(K{r}-M{r})/K{r}*100", "0.00%"),
                19: (f"=MOD(R{r}-P{r},1*24)", "[h]:mm"),
            },
        ),
    ]

    killed = 0
    details = []
    for name, attr, mutated_fn in mutations:
        with mock.patch.object(rc, attr, mutated_fn):
            res = run_golden_regression_suite(verbose=False)
            was_killed = not res["passed"]
            if was_killed:
                killed += 1
            details.append({
                "mutation": name,
                "detected": was_killed,
                "failures_triggered": res["failures"] + res["errors"],
            })

    return {
        "total_mutations": len(mutations),
        "killed": killed,
        "kill_rate_pct": round((killed / len(mutations)) * 100.0, 2),
        "all_killed": killed == len(mutations),
        "details": details,
    }


if __name__ == "__main__":
    reg = run_golden_regression_suite(verbose=True)
    print("GOLDEN_REGRESSION:", reg)
    mut = run_mutation_tests()
    print("MUTATION_TESTS:", mut)
    raise SystemExit(0 if (reg["passed"] and mut["all_killed"]) else 1)
