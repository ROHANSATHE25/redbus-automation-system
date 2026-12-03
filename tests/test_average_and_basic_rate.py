"""
Comprehensive Offline Verification Suite for Average Rate & Basic Rate Implementation
While Strictly Protecting Actual Rate (All 18 Required Test Categories).
Zero live network requests. Zero modifications to production workbooks or checkpoints.
"""

import hashlib
import inspect
import math
import os
import shutil
import sys
import tempfile
import unittest
from datetime import date, datetime

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from config_task1 import ROUTES_40
from crawler_task1 import (
    RedBusTask1Crawler,
    calculate_average_rate as calculate_avg_t1,
)
from crawler_task2 import (
    Task2RedBusCrawler,
    calculate_average_rate as calculate_avg_t2,
)
from excel_engine_task1 import Task1ExcelEngine
from excel_engine_task2 import Task2ExcelEngine
from paths import DESKTOP_DIR, MASTER_WORKBOOK

# Expected immutable SHA-256 hashes of Actual Rate extraction functions
EXPECTED_TASK1_ACTUAL_RATE_SHA256 = (
    "039bad31dc9236b3b6d054aea7d434c043b15dfe25b86d3bb375215c87393cba"
)
EXPECTED_TASK2_ACTUAL_RATE_SHA256 = (
    "8cc05373b5e37fc11b5f983fc3222dd83cea4fb4766522dfd917ae29e8027fd6"
)


def _file_sha256(path: str) -> str:
    with open(path, "rb") as f:
        return hashlib.sha256(f.read()).hexdigest()


class TestAverageAndBasicRateImplementation(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp_dir = tempfile.mkdtemp(prefix="test_avg_basic_rate_")
        cls.master_hash_before = _file_sha256(str(MASTER_WORKBOOK))

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.temp_dir, ignore_errors=True)

    def setUp(self):
        self.t1_crawler = RedBusTask1Crawler(headless=True)
        self.t2_crawler = Task2RedBusCrawler(headless=True)
        self.sample_route = ROUTES_40[0]
        self.travel_date = date(2026, 11, 18)

    # 1. Actual Rate output remains exactly unchanged
    def test_01_actual_rate_output_remains_exactly_unchanged(self):
        fixtures = [
            (
                {
                    "travelsName": "Falcon Bus",
                    "operatorOfferCampaign": {
                        "Vld": True,
                        "CmpgList": [
                            {
                                "OriginalPrices": [3500.0, 3800.0],
                                "DiscountedPrices": [2975.0, 3230.0],
                            }
                        ],
                    },
                    "fareList": [3500.0, 3800.0],
                },
                2975.0,
                2975.0,
            ),
            (
                {
                    "travelsName": "IntrCity SmartBus",
                    "fareDetailsBySeatType": {
                        "SLEEPER": [{"discountedPrice": 1260.0, "basePrice": 1500.0}],
                        "SEATER": [{"discountedPrice": 980.0, "basePrice": 1150.0}],
                    },
                    "fareList": [1150.0, 1500.0],
                },
                980.0,
                980.0,
            ),
            (
                {
                    "travelsName": "Eagle Travels",
                    "cardFare": 2450.0,
                    "fareList": [2500.0, 2800.0],
                },
                2450.0,
                2500.0,
            ),
            (
                {
                    "travelsName": "VRL Travels",
                    "fareList": [1800.0, 2100.0, 1650.0],
                },
                1650.0,
                1650.0,
            ),
            (
                {"travelsName": "Empty Fare Bus", "fareList": []},
                None,
                None,
            ),
        ]

        sl_override_attempt = {
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 500.0, "basicFare": 550.0}},
                {"Id": "L2", "IsAvailable": False, "fares": {"amount": 9999.0, "basicFare": 9999.0}},
            ]
        }

        for bus, expected_t1, expected_t2 in fixtures:
            self.assertEqual(
                RedBusTask1Crawler._extract_listing_actual_rate(bus), expected_t1
            )
            self.assertEqual(
                Task2RedBusCrawler._extract_listing_actual_rate(bus), expected_t2
            )
            rec_t1 = self.t1_crawler._parse_bus_record(
                bus, sl_override_attempt, self.sample_route, self.travel_date
            )
            rec_t2 = self.t2_crawler._parse_bus_record(
                bus, sl_override_attempt, self.sample_route, self.travel_date
            )
            self.assertEqual(rec_t1["Actual Rate"], expected_t1)
            self.assertEqual(rec_t2["Actual Rate"], expected_t2)
            self.assertEqual(rec_t2["Date Rate"], expected_t2)

    # 2. Actual Rate function source remains unchanged
    def test_02_actual_rate_function_source_remains_unchanged(self):
        src1 = inspect.getsource(RedBusTask1Crawler._extract_listing_actual_rate)
        h1 = hashlib.sha256(src1.encode("utf-8")).hexdigest()
        self.assertEqual(h1, EXPECTED_TASK1_ACTUAL_RATE_SHA256)

        src2 = inspect.getsource(Task2RedBusCrawler._extract_listing_actual_rate)
        h2 = hashlib.sha256(src2.encode("utf-8")).hexdigest()
        self.assertEqual(h2, EXPECTED_TASK2_ACTUAL_RATE_SHA256)

    # 3. Average Rate calculation with multiple valid values (preserving source precision)
    def test_03_average_rate_multiple_valid_values(self):
        fares = [1200, 1500, 1800, 2100]
        self.assertEqual(calculate_avg_t1(fares), 1650.0)
        self.assertEqual(calculate_avg_t2(fares), 1650.0)

        # Precision preservation check: [1000, 1100, 1250] -> 3350 / 3 = 1116.6666666666667
        frac_fares = [1000, 1100, 1250]
        expected_exact = 3350.0 / 3.0
        self.assertEqual(calculate_avg_t1(frac_fares), expected_exact)
        self.assertEqual(calculate_avg_t2(frac_fares), expected_exact)

        bus = {"travelsName": "Precision Express", "fareList": [1000, 1100, 1250]}
        r1 = self.t1_crawler._parse_bus_record(bus, None, self.sample_route, self.travel_date)
        r2 = self.t2_crawler._parse_bus_record(bus, None, self.sample_route, self.travel_date)
        self.assertEqual(r1["Average Rate"], expected_exact)
        self.assertEqual(r2["Average Rate"], expected_exact)

    # 4. Average Rate with null/blank/invalid values (never converts missing to zero)
    def test_04_average_rate_with_null_and_blank_values(self):
        dirty_fares = [
            None,
            "",
            "   ",
            "N/A",
            "null",
            0,
            0.0,
            -450,
            True,
            False,
            float("nan"),
            float("inf"),
            1000.0,
            "2000.0",
        ]
        # Only 1000.0 and 2000.0 are valid -> average MUST be 1500.0 (never diluted by 0s)
        self.assertEqual(calculate_avg_t1(dirty_fares), 1500.0)
        self.assertEqual(calculate_avg_t2(dirty_fares), 1500.0)

    # 5. Average Rate with duplicate entries (deduplicated before averaging)
    def test_05_average_rate_with_duplicate_entries(self):
        # 10 repeated entries of 1000 and 1 entry of 2000 -> distinct tiers are [1000.0, 2000.0] -> average 1500.0
        dup_fares = [1000.0] * 10 + [2000.0]
        self.assertEqual(calculate_avg_t1(dup_fares), 1500.0)
        self.assertEqual(calculate_avg_t2(dup_fares), 1500.0)

        sl_data = {
            "seatlist": [
                {"Id": f"S{i}", "IsAvailable": True, "fares": {"amount": 1000.0}}
                for i in range(1, 21)
            ]
            + [
                {"Id": "U1", "IsAvailable": True, "fares": {"amount": 2000.0}},
                {"Id": "RB_DOOR", "IsAvailable": False, "fares": {"amount": 5000.0}},
            ]
        }
        bus = {"travelsName": "Dedup Bus", "fareList": [1000.0, 2000.0]}
        r1 = self.t1_crawler._parse_bus_record(bus, sl_data, self.sample_route, self.travel_date)
        r2 = self.t2_crawler._parse_bus_record(bus, sl_data, self.sample_route, self.travel_date)
        self.assertEqual(r1["Average Rate"], 1500.0)
        self.assertEqual(r2["Average Rate"], 1500.0)

    # 6. Average Rate with only one valid value
    def test_06_average_rate_with_single_valid_value(self):
        self.assertEqual(calculate_avg_t1([1850.0]), 1850.0)
        self.assertEqual(calculate_avg_t2([None, "", 0, 1850.0, 1850.0]), 1850.0)

        bus = {"travelsName": "Single Fare Bus", "fareList": [1850.0]}
        r1 = self.t1_crawler._parse_bus_record(bus, None, self.sample_route, self.travel_date)
        r2 = self.t2_crawler._parse_bus_record(bus, None, self.sample_route, self.travel_date)
        self.assertEqual(r1["Average Rate"], 1850.0)
        self.assertEqual(r2["Average Rate"], 1850.0)

    # 7. Average Rate with no valid values (remains blank / None)
    def test_07_average_rate_with_no_valid_values(self):
        self.assertIsNone(calculate_avg_t1([]))
        self.assertIsNone(calculate_avg_t1(None))
        self.assertIsNone(calculate_avg_t1([None, "", "invalid", 0, -100, False]))
        self.assertIsNone(calculate_avg_t2([None, "", "invalid", 0, -100, False]))

        bus = {"travelsName": "No Valid Fare", "fareList": [None, "", 0, -200]}
        r1 = self.t1_crawler._parse_bus_record(bus, None, self.sample_route, self.travel_date)
        r2 = self.t2_crawler._parse_bus_record(bus, None, self.sample_route, self.travel_date)
        self.assertIsNone(r1["Average Rate"])
        self.assertIsNone(r2["Average Rate"])

    # 8. Basic Rate from explicit source field
    def test_08_basic_rate_from_explicit_source_field(self):
        # Case A: Top-level basicFare on bus
        bus_a = {"travelsName": "Explicit A", "basicFare": 2200.0, "fareList": [1980.0]}
        val_a1, st_a1 = RedBusTask1Crawler._extract_basic_rate_with_status(bus_a, None)
        val_a2, st_a2 = Task2RedBusCrawler._extract_basic_rate_with_status(bus_a, None)
        self.assertEqual((val_a1, st_a1), (2200.0, "EXPLICIT_SOURCE_FIELD"))
        self.assertEqual((val_a2, st_a2), (2200.0, "EXPLICIT_SOURCE_FIELD"))

        # Case B: fareDetailsBySeatType basePrice
        bus_b = {
            "travelsName": "Explicit B",
            "fareDetailsBySeatType": {
                "SLEEPER": [{"discountedPrice": 1350.0, "basePrice": 1500.0}]
            },
        }
        val_b1, st_b1 = RedBusTask1Crawler._extract_basic_rate_with_status(bus_b, None)
        val_b2, st_b2 = Task2RedBusCrawler._extract_basic_rate_with_status(bus_b, None)
        self.assertEqual((val_b1, st_b1), (1500.0, "EXPLICIT_SOURCE_FIELD"))
        self.assertEqual((val_b2, st_b2), (1500.0, "EXPLICIT_SOURCE_FIELD"))

        # Case C: operatorOfferCampaign OriginalPrices
        bus_c = {
            "travelsName": "Explicit C",
            "operatorOfferCampaign": {
                "Vld": True,
                "CmpgList": [{"OriginalPrices": [3159.0, 3400.0], "DiscountedPrices": [2685.0, 2890.0]}],
            },
        }
        val_c1, st_c1 = RedBusTask1Crawler._extract_basic_rate_with_status(bus_c, None)
        val_c2, st_c2 = Task2RedBusCrawler._extract_basic_rate_with_status(bus_c, None)
        self.assertEqual((val_c1, st_c1), (3400.0, "EXPLICIT_SOURCE_FIELD"))
        self.assertEqual((val_c2, st_c2), (3159.0, "EXPLICIT_SOURCE_FIELD"))

        # Case D: Seat-layout real seat basicFare
        bus_d = {"travelsName": "Explicit D", "fareList": [1480.0, 2099.0]}
        sl_d = {
            "seatlist": [
                {"Id": "RB_EXIT", "IsAvailable": False, "fares": {"amount": 500.0, "basicFare": 500.0}},
                {"Id": "U1", "IsAvailable": True, "fares": {"amount": 1480.0, "basicFare": 1480.0}},
                {"Id": "U2", "IsAvailable": True, "fares": {"amount": 2099.0, "basicFare": 2099.0}},
            ]
        }
        val_d1, st_d1 = RedBusTask1Crawler._extract_basic_rate_with_status(bus_d, sl_d)
        val_d2, st_d2 = Task2RedBusCrawler._extract_basic_rate_with_status(bus_d, sl_d)
        self.assertEqual((val_d1, st_d1), (2099.0, "EXPLICIT_SOURCE_FIELD"))
        self.assertEqual((val_d2, st_d2), (1480.0, "EXPLICIT_SOURCE_FIELD"))

    # 9. Basic Rate from verified fare breakdown
    def test_09_basic_rate_from_verified_fare_breakdown(self):
        # Case A: Gross totalFare minus GST and convenienceFee
        bus_bd1 = {
            "travelsName": "Breakdown Bus 1",
            "fareList": [1180.0],
            "fareBreakup": {
                "totalFare": 1180.0,
                "gst": 80.0,
                "convenienceFee": 100.0,
            },
        }
        val1_t1, st1_t1 = RedBusTask1Crawler._extract_basic_rate_with_status(bus_bd1, None)
        val1_t2, st1_t2 = Task2RedBusCrawler._extract_basic_rate_with_status(bus_bd1, None)
        self.assertEqual((val1_t1, st1_t1), (1000.0, "VERIFIED_FARE_BREAKDOWN"))
        self.assertEqual((val1_t2, st1_t2), (1000.0, "VERIFIED_FARE_BREAKDOWN"))

        # Case B: Discounted netFare + explicit discountAmount - tax
        bus_bd2 = {
            "travelsName": "Breakdown Bus 2",
            "fareList": [950.0],
            "fareBreakdown": {
                "discountedFare": 950.0,
                "discountAmount": 150.0,
                "tax": 50.0,
            },
        }
        val2_t1, st2_t1 = RedBusTask1Crawler._extract_basic_rate_with_status(bus_bd2, None)
        val2_t2, st2_t2 = Task2RedBusCrawler._extract_basic_rate_with_status(bus_bd2, None)
        self.assertEqual((val2_t1, st2_t1), (1050.0, "VERIFIED_FARE_BREAKDOWN"))
        self.assertEqual((val2_t2, st2_t2), (1050.0, "VERIFIED_FARE_BREAKDOWN"))

        # Case C: Seat-layout seat with amount and positive GST (when basicFare is 0)
        bus_bd3 = {"travelsName": "Breakdown Bus 3", "fareList": [1575.0]}
        sl_bd3 = {
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 1575.0, "GST": 75.0, "basicFare": 0}}
            ]
        }
        val3_t1, st3_t1 = RedBusTask1Crawler._extract_basic_rate_with_status(bus_bd3, sl_bd3)
        val3_t2, st3_t2 = Task2RedBusCrawler._extract_basic_rate_with_status(bus_bd3, sl_bd3)
        self.assertEqual((val3_t1, st3_t1), (1500.0, "VERIFIED_FARE_BREAKDOWN"))
        self.assertEqual((val3_t2, st3_t2), (1500.0, "VERIFIED_FARE_BREAKDOWN"))

    # 10. Basic Rate unavailable — remains blank and records BASIC_FARE_UNAVAILABLE
    def test_10_basic_rate_unavailable_remains_blank(self):
        bus_only_card = {
            "travelsName": "Card Only Travels",
            "cardFare": 1400.0,
            "fareList": [1400.0, 1600.0],
        }
        r1 = self.t1_crawler._parse_bus_record(bus_only_card, None, self.sample_route, self.travel_date)
        r2 = self.t2_crawler._parse_bus_record(bus_only_card, None, self.sample_route, self.travel_date)
        self.assertIsNone(r1["Basic Rate"])
        self.assertIsNone(r2["Basic Rate"])
        self.assertEqual(r1["basic_rate_status"], "BASIC_FARE_UNAVAILABLE")
        self.assertEqual(r2["basic_rate_status"], "BASIC_FARE_UNAVAILABLE")

    # 11. No guessed values (no percentage assumption, no Actual Rate or max(fareList) copy)
    def test_11_no_guessed_values(self):
        # Percentage-only discount without OriginalPrices or currency discount amount must NOT be guessed
        bus_pct_only = {
            "travelsName": "Pct Only Bus",
            "cardFare": 850.0,
            "fareList": [850.0, 1200.0],
            "DiscPercentage": 15,
        }
        r1 = self.t1_crawler._parse_bus_record(bus_pct_only, None, self.sample_route, self.travel_date)
        r2 = self.t2_crawler._parse_bus_record(bus_pct_only, None, self.sample_route, self.travel_date)
        self.assertEqual(r1["Actual Rate"], 850.0)
        self.assertEqual(r2["Actual Rate"], 850.0)
        self.assertIsNone(r1["Basic Rate"], "Must not guess Basic Rate from DiscPercentage or max(fareList)")
        self.assertIsNone(r2["Basic Rate"], "Must not guess Basic Rate from DiscPercentage or max(fareList)")

        # Unpopulated all-zero seat template with basicFare=0 must NOT treat amount as Basic Rate
        sl_zero_template = {
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 1200.0, "basicFare": 0, "GST": 0, "tax": 0}}
            ]
        }
        r1_sl = self.t1_crawler._parse_bus_record(bus_pct_only, sl_zero_template, self.sample_route, self.travel_date)
        r2_sl = self.t2_crawler._parse_bus_record(bus_pct_only, sl_zero_template, self.sample_route, self.travel_date)
        self.assertIsNone(r1_sl["Basic Rate"])
        self.assertIsNone(r2_sl["Basic Rate"])

    # 12. No cross-bus fare mixing & no boarding-point extra fare mixing
    def test_12_no_cross_bus_or_boarding_point_fare_mixing(self):
        bus_1 = {
            "travelsName": "Operator One",
            "fareList": [1000.0, 1200.0],
            "basicFare": 1000.0,
            "boardingPoints": [{"bpName": "Wakad", "BpTm": "18:00", "extraFare": 500.0, "boardingPassAmt": 200.0}],
        }
        bus_2 = {
            "travelsName": "Operator Two",
            "fareList": [3000.0, 3400.0],
            "basicFare": 3000.0,
        }
        rec1 = self.t1_crawler._parse_bus_record(bus_1, None, self.sample_route, self.travel_date)
        rec2 = self.t1_crawler._parse_bus_record(bus_2, None, self.sample_route, self.travel_date)

        self.assertEqual(rec1["Average Rate"], 1100.0)
        self.assertEqual(rec1["Basic Rate"], 1000.0)
        self.assertEqual(rec1["Actual Rate"], 1000.0)

        self.assertEqual(rec2["Average Rate"], 3200.0)
        self.assertEqual(rec2["Basic Rate"], 3000.0)
        self.assertEqual(rec2["Actual Rate"], 3000.0)

    # 13. No cross-date fare mixing
    def test_13_no_cross_date_fare_mixing(self):
        date_a = date(2026, 11, 18)
        date_b = date(2026, 11, 19)
        bus_day_a = {"travelsName": "Daily Service", "fareList": [1500.0, 1700.0], "basicFare": 1500.0}
        bus_day_b = {"travelsName": "Daily Service", "fareList": [2500.0, 2900.0], "basicFare": 2500.0}

        rec_a = self.t2_crawler._parse_bus_record(bus_day_a, None, self.sample_route, date_a)
        rec_b = self.t2_crawler._parse_bus_record(bus_day_b, None, self.sample_route, date_b)

        self.assertEqual(rec_a["Average Rate"], 1600.0)
        self.assertEqual(rec_a["Basic Rate"], 1500.0)
        self.assertEqual(rec_b["Average Rate"], 2700.0)
        self.assertEqual(rec_b["Basic Rate"], 2500.0)

    # 14, 15, 16. Existing Excel formulas intact, formatting intact, repeated execution idempotent (no duplicate columns)
    def test_14_15_16_excel_formulas_formatting_and_idempotency(self):
        t1_wb_path = os.path.join(self.temp_dir, "test_t1_excel.xlsx")
        t2_wb_path = os.path.join(self.temp_dir, "test_t2_excel.xlsx")

        # --- Task 1 Excel Verification ---
        eng1 = Task1ExcelEngine(
            master_path=str(MASTER_WORKBOOK),
            output_path=t1_wb_path,
            project_master_path=None,
        )
        sname = self.sample_route["sheet_name"]
        ws1 = eng1.wb[sname]
        initial_max_col_1 = ws1.max_column

        listing_1 = {
            "Operator": "Excel Test Travels",
            "Booking Time": datetime(2026, 11, 18, 0, 0),
            "Route": self.sample_route["display_route"],
            "State": self.sample_route["state"],
            "Km": self.sample_route["km"],
            "Model Type": "Volvo 9600",
            "Booked Seats": 20,
            "Total Seats": 40,
            "Average Rate": 1750.5,
            "Basic Rate": 2000.0,
            "Actual Rate": 1600.0,
            "Dep Point": "Wakad",
            "Dep Time": datetime(2026, 11, 18, 19, 30),
            "Arr Point": "Paras Circle",
            "Arr Time": datetime(2026, 11, 19, 8, 30),
            "Washroom": "Yes",
            "Bus Routes": "Pune > Udaipur",
        }
        res_run1 = eng1.update_route_listings(sname, [listing_1], self.travel_date)
        self.assertEqual(res_run1["written"], 1)
        # Repeated execution must update in place without adding rows or columns
        res_run2 = eng1.update_route_listings(sname, [listing_1], self.travel_date)
        self.assertEqual(res_run2["existing_updated"], 1)
        self.assertEqual(res_run2["new_rows"], 0)
        self.assertEqual(ws1.max_column, initial_max_col_1, "No duplicate columns on repeated runs")

        # Locate the written row
        blocks = eng1._find_date_blocks(ws1)
        b18 = next(b for b in blocks if b["date"] == self.travel_date)
        r_idx = b18["start_row"]

        # Verify values and intact formulas
        self.assertEqual(ws1.cell(r_idx, 9).value, f"=G{r_idx}/H{r_idx}*100")
        self.assertEqual(ws1.cell(r_idx, 10).value, 1750.5)
        self.assertEqual(ws1.cell(r_idx, 10).number_format, "#,##0")
        self.assertEqual(ws1.cell(r_idx, 11).value, 2000.0)
        self.assertEqual(ws1.cell(r_idx, 11).number_format, "#,##0")
        self.assertEqual(ws1.cell(r_idx, 12).value, f"=(K{r_idx}-J{r_idx})/K{r_idx}*100")
        self.assertEqual(ws1.cell(r_idx, 13).value, 1600.0)
        self.assertEqual(ws1.cell(r_idx, 13).number_format, "#,##0")
        self.assertEqual(ws1.cell(r_idx, 14).value, f"=(K{r_idx}-M{r_idx})/K{r_idx}*100")
        self.assertEqual(ws1.cell(r_idx, 19).value, f"=MOD(R{r_idx}-P{r_idx},1*24)")
        eng1.save_checkpoint()
        eng1.wb.close()

        # --- Task 2 Excel Verification ---
        shutil.copy2(t1_wb_path, t2_wb_path)
        eng2 = Task2ExcelEngine(
            output_path=t2_wb_path,
            start_date=date(2026, 11, 18),
            end_date=date(2026, 11, 20),
        )
        ws2_route = eng2.wb[sname]
        ws2_t2 = eng2.wb["TASK2_BOOKED_RATE"]
        col_count_before = ws2_t2.max_column
        route_col_count_before = ws2_route.max_column

        t2_listing = {
            "Operator": "Excel Test Travels",
            "Dep Point": "Wakad",
            "Dep Time": "19:30",
            "Booked Seats": 25,
            "Average Rate": 1825.25,
            "Basic Rate": 2100.0,
            "Actual Rate": 1650.0,
        }
        eng2.register_reference_buses(self.sample_route, [t2_listing])
        upd1 = eng2.update_route_date_data(self.sample_route, [t2_listing], self.travel_date)
        upd2 = eng2.update_route_date_data(self.sample_route, [t2_listing], self.travel_date)

        self.assertEqual(upd1["rate_filled"], 1)
        self.assertEqual(upd2["rate_filled"], 1)
        self.assertEqual(ws2_t2.max_column, col_count_before, "No duplicate columns in TASK2_BOOKED_RATE")
        self.assertEqual(ws2_route.max_column, route_col_count_before, "No duplicate columns in route sheet")

        # Verify route sheet Col J (10) and Col K (11) updated while Col M (13) and formulas remain intact
        self.assertEqual(ws2_route.cell(r_idx, 10).value, 1825.25)
        self.assertEqual(ws2_route.cell(r_idx, 10).number_format, "#,##0")
        self.assertEqual(ws2_route.cell(r_idx, 11).value, 2100.0)
        self.assertEqual(ws2_route.cell(r_idx, 11).number_format, "#,##0")
        self.assertEqual(ws2_route.cell(r_idx, 13).value, 1600.0, "Col 13 Actual Rate must not be overwritten")
        self.assertEqual(ws2_route.cell(r_idx, 12).value, f"=(K{r_idx}-J{r_idx})/K{r_idx}*100")
        self.assertEqual(ws2_route.cell(r_idx, 14).value, f"=(K{r_idx}-M{r_idx})/K{r_idx}*100")

        b_col, r_col = eng2.date_col_map["2026-11-18"]
        self.assertEqual(ws2_t2.cell(3, b_col).value, 25)
        self.assertEqual(ws2_t2.cell(3, r_col).value, 1650.0, "TASK2_BOOKED_RATE RATE column must equal Actual Rate")
        eng2.wb.close()

    # 17 & 18. Production workbook hashes remain unchanged & Task 1/Task 2 Actual Rate outputs identical
    def test_17_18_production_workbook_hashes_and_cross_task_actual_rate_parity(self):
        current_master_hash = _file_sha256(str(MASTER_WORKBOOK))
        self.assertEqual(current_master_hash, self.master_hash_before)
        self.assertEqual(
            current_master_hash,
            "bb87d7e323444a9ed226903718644e03e40b4935a75f92db9c71c0d29b013220",
        )

        shared_fixtures = [
            {
                "operatorOfferCampaign": {
                    "Vld": True,
                    "CmpgList": [{"OriginalPrices": [2000.0], "DiscountedPrices": [1700.0, 1850.0]}],
                },
                "fareList": [2000.0, 2200.0],
            },
            {
                "fareDetailsBySeatType": {
                    "SLEEPER": [{"discountedPrice": 1420.0, "basePrice": 1600.0}]
                },
                "fareList": [1600.0],
            },
            {
                "fareList": [999.0, 1199.0, 1399.0],
                "basicFare": 999.0,
            },
            {
                "fareList": [],
            },
        ]
        for fx in shared_fixtures:
            ar1 = RedBusTask1Crawler._extract_listing_actual_rate(fx)
            ar2 = Task2RedBusCrawler._extract_listing_actual_rate(fx)
            self.assertEqual(ar1, ar2)

    # 19. Task 1 booked-seat historical fares & CRS block placeholder exclusion
    def test_19_task1_booked_seat_and_crs_placeholder_exclusion(self):
        # Case A: 39 booked seats at historical 1700, 1 available seat at 3346 -> must not use 1700
        bus_indore = {"travelsName": "Raj Ratan Tours And Travels", "cardFare": 3346.0, "fareList": [3346.0, 4046.0]}
        sl_indore = {
            "seatlist": [
                {"Id": f"B{i}", "IsAvailable": False, "fares": {"amount": 1700.0, "basicFare": 1700.0}}
                for i in range(1, 40)
            ]
            + [
                {"Id": "A1", "IsAvailable": True, "fares": {"amount": 3346.0, "basicFare": 4046.0}, "OP": 4046.0, "DP": 3346.0, "IsOffer": True}
            ]
        }
        rec_indore = self.t1_crawler._parse_bus_record(bus_indore, sl_indore, self.sample_route, self.travel_date)
        self.assertEqual(rec_indore["Actual Rate"], 3346.0)
        self.assertEqual(rec_indore["Average Rate"], 3346.0)
        self.assertEqual(rec_indore["Basic Rate"], 4046.0)

        # Case B: CRS block placeholder (6011.0 on a 1261-1421 bus) excluded from Average Rate and Basic Rate
        bus_dolphin = {"travelsName": "Dolphin Travel House", "cardFare": 1261.0, "fareList": [1261.0, 1311.0, 1421.0]}
        sl_dolphin = {
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 1261.0, "basicFare": 1261.0}},
                {"Id": "L2", "IsAvailable": True, "fares": {"amount": 1311.0, "basicFare": 1311.0}},
                {"Id": "L3", "IsAvailable": True, "fares": {"amount": 1421.0, "basicFare": 1421.0}},
                {"Id": "U_BLOCK", "IsAvailable": True, "fares": {"amount": 6011.0, "basicFare": 6011.0}},
            ]
        }
        rec_dolphin = self.t1_crawler._parse_bus_record(bus_dolphin, sl_dolphin, self.sample_route, self.travel_date)
        self.assertEqual(rec_dolphin["Actual Rate"], 1261.0)
        self.assertAlmostEqual(rec_dolphin["Average Rate"], (1261.0 + 1311.0 + 1421.0) / 3.0)
        self.assertEqual(rec_dolphin["Basic Rate"], 1421.0)

    # 20. Task 1 pre-GST normalization & seat-level OP/DP offer handling
    def test_20_task1_pre_gst_normalization_and_seat_offer_op(self):
        # Case A: Hans Travels with 5% GST in seatlist amount (3148.95 = 2999 + 149.95, 3673.95 = 3499 + 174.95)
        bus_hans = {"travelsName": "Hans Travels", "cardFare": 2999.0, "fareList": [2999.0, 3499.0]}
        sl_hans = {
            "seatlist": [
                {"Id": "L1", "IsAvailable": True, "fares": {"amount": 3148.95, "basicFare": 2999.0, "GST": 149.95}},
                {"Id": "U1", "IsAvailable": True, "fares": {"amount": 3673.95, "basicFare": 3499.0, "GST": 174.95}},
            ]
        }
        rec_hans = self.t1_crawler._parse_bus_record(bus_hans, sl_hans, self.sample_route, self.travel_date)
        self.assertEqual(rec_hans["Actual Rate"], 2999.0)
        self.assertEqual(rec_hans["Average Rate"], 3249.0)
        self.assertEqual(rec_hans["Basic Rate"], 3499.0)

        # Case B: VSR Travels seat-level offer (OP=1249, DP=789, DiscAmt=460, fares.basicFare=789)
        bus_vsr = {"travelsName": "VSR Tours", "cardFare": 789.0, "fareList": [789.0, 949.0]}
        sl_vsr = {
            "seatlist": [
                {"Id": "U1", "IsAvailable": True, "IsOffer": True, "OP": 949.0, "DP": 789.0, "DiscAmt": 160.0, "fares": {"amount": 789.0, "basicFare": 789.0}},
                {"Id": "L1", "IsAvailable": True, "IsOffer": True, "OP": 1249.0, "DP": 949.0, "DiscAmt": 300.0, "fares": {"amount": 949.0, "basicFare": 949.0}},
            ]
        }
        rec_vsr = self.t1_crawler._parse_bus_record(bus_vsr, sl_vsr, self.sample_route, self.travel_date)
        self.assertEqual(rec_vsr["Actual Rate"], 789.0)
        self.assertEqual(rec_vsr["Average Rate"], (789.0 + 949.0) / 2.0)
        self.assertEqual(rec_vsr["Basic Rate"], 1249.0)

    # 21. Task 1 verification against real saved RedBus response (sample_seat_layout.json)
    def test_21_task1_real_sample_seat_layout_fixture(self):
        import json
        sample_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "sample_seat_layout.json")
        with open(sample_path, "r", encoding="utf-8") as f:
            raw_sl = json.load(f)
        sl_svc = raw_sl["services"][0]
        bus = {
            "travelsName": "BSR Tours And Travels",
            "busType": "A/C Sleeper (2+1)",
            "fareList": [1480, 1499, 1699, 1899, 2099, 2299],
        }
        rec = self.t1_crawler._parse_bus_record(bus, sl_svc, self.sample_route, self.travel_date)
        self.assertEqual(rec["Total Seats"], 36)
        self.assertEqual(rec["Booked Seats"], 8)
        self.assertEqual(rec["Actual Rate"], 1480.0)
        self.assertAlmostEqual(rec["Average Rate"], (1480 + 1499 + 1699 + 1899 + 2099 + 2299) / 6.0)
        self.assertEqual(rec["Basic Rate"], 2299.0)
        self.assertEqual(rec["basic_rate_status"], "EXPLICIT_SOURCE_FIELD")

    # 22. Undiscounted seat-type basePrice alone is not assumed to be Basic Rate
    def test_22_undiscounted_seat_type_baseprice_not_assumed_as_basic_rate(self):
        bus = {
            "travelsName": "Plain SeatType Bus",
            "fareDetailsBySeatType": {
                "SLEEPER": [{"basePrice": 1100.0, "fare": 1100.0}]
            },
        }
        rec = self.t1_crawler._parse_bus_record(bus, None, self.sample_route, self.travel_date)
        self.assertEqual(rec["Actual Rate"], 1100.0)
        self.assertEqual(rec["Average Rate"], 1100.0)
        self.assertIsNone(rec["Basic Rate"])
        self.assertEqual(rec["basic_rate_status"], "BASIC_FARE_UNAVAILABLE")


if __name__ == "__main__":
    unittest.main()
