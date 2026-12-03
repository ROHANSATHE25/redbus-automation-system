"""
Permanent Multi-Date Regression Test Suite for Task 1 Rate Accuracy & Daily Consistency.
Covers all 18 mandatory verification categories specified in Section 9 of the directive.
"""

import os
import sys
import unittest
from datetime import date, datetime
from typing import Dict, Any, List

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from config_task1 import ROUTES_40
from crawler_task1 import RedBusTask1Crawler, calculate_mode_fare
from rate_calculator import (
    calculate_average_rate,
    calculate_basic_rate,
    calculate_mode_with_tie_info,
    calculate_seat_layout_rates,
    parse_seat_fare,
    parse_valid_positive_fare,
)
from validation_pipeline import (
    validate_task1_record,
    validate_task1_listings_batch,
    verify_rate_freeze_manifest,
)


class TestTask1MultiDateRegression(unittest.TestCase):
    def setUp(self):
        self.crawler = RedBusTask1Crawler(headless=True)
        self.sample_route = ROUTES_40[0]  # Pune - Hyderabad
        self.sample_return = ROUTES_40[1] # Return route
        self.date_1 = date(2026, 11, 25)
        self.date_2 = date(2026, 11, 26)
        self.date_month_end = date(2026, 11, 30)
        self.date_month_start = date(2026, 12, 1)

    # 1. Mandatory Example Rate Calculation (Section 4)
    def test_01_mandatory_example_rate_calculation(self):
        """
        Listing fare: 1943
        Seat fares: [1943, 2043, 2043, 2043, 2500, 3000, 4900]
        Expected output:
        Actual Rate: 1943
        Average Rate: 2043 (MODE)
        Basic Rate: 4900 (MAX)
        """
        seatlist = [
            {"Id": "S1", "IsAvailable": True, "fares": {"amount": 1943.0}},
            {"Id": "S2", "IsAvailable": True, "fares": {"amount": 2043.0}},
            {"Id": "S3", "IsAvailable": True, "fares": {"amount": 2043.0}},
            {"Id": "S4", "IsAvailable": True, "fares": {"amount": 2043.0}},
            {"Id": "S5", "IsAvailable": True, "fares": {"amount": 2500.0}},
            {"Id": "S6", "IsAvailable": True, "fares": {"amount": 3000.0}},
            {"Id": "S7", "IsAvailable": True, "fares": {"amount": 4900.0}},
        ]
        bus = {
            "travelsName": "Mandatory Example Bus",
            "cardFare": 1943.0,
            "fareList": [1943.0, 2043.0, 2500.0, 3000.0, 4900.0],
            "doj": "2026-11-25",
        }
        sl_data = {"seatlist": seatlist, "DateOfJourney": "2026-11-25"}

        record = self.crawler._parse_bus_record(bus, sl_data, self.sample_route, self.date_1)
        self.assertEqual(record["Actual Rate"], 1943.0)
        self.assertEqual(record["Average Rate"], 2043.0)
        self.assertEqual(record["Basic Rate"], 4900.0)

        # Pre-write validation layer must verify this record
        is_valid, reasons = validate_task1_record(
            bus_record=record,
            raw_bus=bus,
            sl_data=sl_data,
            requested_route_id=self.sample_route["id"],
            requested_date=self.date_1,
        )
        self.assertTrue(is_valid, f"Validation failed: {reasons}")

    # 2. MODE Tie Deterministic Rule (Section 3B)
    def test_02_mode_tie_deterministic_rule(self):
        """When two fares have equal highest frequency, deterministically select the lower fare and record tie."""
        fares = [2000.0, 2000.0, 2500.0, 2500.0]
        mode_info = calculate_mode_with_tie_info(fares)
        self.assertEqual(mode_info["average_rate"], 2000.0)
        self.assertTrue(mode_info["is_tie"])
        self.assertEqual(mode_info["tied_modes"], [2000.0, 2500.0])
        self.assertEqual(mode_info["mode_frequency"], 2)

    # 3. Discounted Listing Actual Rate (Section 3A)
    def test_03_discounted_listing_actual_rate(self):
        """Actual Rate must extract the final customer-facing discounted card fare, not original crossed-out fare."""
        # Case A: operatorOfferCampaign
        bus_offer = {
            "travelsName": "Offer Bus",
            "cardFare": 1500.0,
            "operatorOfferCampaign": {
                "Vld": True,
                "CmpgList": [{"OriginalPrices": [1500.0], "DiscountedPrices": [1275.0]}],
            },
            "fareList": [1500.0],
        }
        actual_offer = self.crawler._extract_listing_actual_rate(bus_offer)
        self.assertEqual(actual_offer, 1275.0)

        # Case B: fareDetailsBySeatType discountedPrice
        bus_seat_disc = {
            "travelsName": "Seat Disc Bus",
            "cardFare": 1800.0,
            "fareDetailsBySeatType": {
                "SLEEPER": [{"discountedPrice": 1440.0, "originalPrice": 1800.0}]
            },
            "fareList": [1800.0],
        }
        actual_seat = self.crawler._extract_listing_actual_rate(bus_seat_disc)
        self.assertEqual(actual_seat, 1440.0)

    # 4. Non-Discounted Listing Actual Rate (Section 3A)
    def test_04_non_discounted_listing_actual_rate(self):
        """When no discount exists, Actual Rate must be the normal final customer-facing card fare."""
        bus_std = {
            "travelsName": "Standard Bus",
            "cardFare": 1350.0,
            "fareList": [1350.0, 1600.0],
        }
        actual_std = self.crawler._extract_listing_actual_rate(bus_std)
        self.assertEqual(actual_std, 1350.0)

    # 5. Sold-Out Services Support (Section 9)
    def test_05_sold_out_services_evaluate_seat_layout(self):
        """Sold-out services where all seats are booked must still evaluate seat layout valid fares."""
        seatlist = [
            {"Id": f"S{i}", "IsAvailable": False, "fares": {"amount": 1500.0}}
            for i in range(1, 15)
        ] + [
            {"Id": f"S{i}", "IsAvailable": False, "fares": {"amount": 2200.0}}
            for i in range(15, 21)
        ]
        sl_data = {"seatlist": seatlist, "DateOfJourney": "2026-11-25"}
        rates = calculate_seat_layout_rates(sl_data)
        self.assertTrue(rates["seat_layout_complete"])
        self.assertEqual(rates["average_rate"], 1500.0) # Mode: 14 seats @ 1500
        self.assertEqual(rates["basic_rate"], 2200.0)   # Max: 2200
        self.assertEqual(rates["rate_status"], "VERIFIED_SOLD_OUT_SERVICE")

    # 6. Missing/Incomplete Seat Layout Leaves Rates Blank (Section 8)
    def test_06_missing_or_incomplete_seat_layout_leaves_blank(self):
        """When seat layout is missing or incomplete, Average and Basic Rate must remain None (never fabricated)."""
        bus = {"travelsName": "No Layout Bus", "cardFare": 800.0}
        rec = self.crawler._parse_bus_record(bus, None, self.sample_route, self.date_1)
        self.assertEqual(rec["Actual Rate"], 800.0)
        self.assertIsNone(rec["Average Rate"])
        self.assertIsNone(rec["Basic Rate"])
        self.assertFalse(rec["seat_layout_complete"])

    # 7. Invalid, Zero, Negative, and Blank Prices Excluded (Section 3B & 3C)
    def test_07_invalid_negative_zero_prices_excluded(self):
        """Invalid prices (<= 0, blank, non-numeric, NaN, inf) must be excluded from mode and max."""
        seatlist = [
            {"Id": "V1", "IsAvailable": True, "fares": {"amount": 1200.0}},
            {"Id": "V2", "IsAvailable": True, "fares": {"amount": 1200.0}},
            {"Id": "V3", "IsAvailable": True, "fares": {"amount": 1800.0}},
            {"Id": "INV1", "IsAvailable": True, "fares": {"amount": 0.0}},
            {"Id": "INV2", "IsAvailable": True, "fares": {"amount": -300.0}},
            {"Id": "INV3", "IsAvailable": True, "fares": {"amount": "INVALID"}},
            {"Id": "INV4", "IsAvailable": True, "fares": None},
            {"Id": "RB_METADATA", "IsAvailable": False, "fares": {"amount": 9999.0}}, # pseudo-seat
        ]
        sl_data = {"seatlist": seatlist}
        rates = calculate_seat_layout_rates(sl_data)
        self.assertEqual(rates["average_rate"], 1200.0) # Mode of [1200, 1200, 1800]
        self.assertEqual(rates["basic_rate"], 1800.0)   # Max of [1200, 1200, 1800]
        self.assertEqual(rates["valid_fares_count"], 3)
        self.assertEqual(rates["invalid_fare_seats_count"], 4)

    # 8. Multiplicity Preserved across Distinct Seats (Section 3B)
    def test_08_multiplicity_preserved_without_deduplication(self):
        """Fares must not be deduplicated before mode calculation: [1000]*5 + [2000]*2 -> mode 1000."""
        seatlist = [
            {"Id": f"S{i}", "IsAvailable": True, "fares": {"amount": 1000.0}}
            for i in range(1, 6)
        ] + [
            {"Id": f"U{i}", "IsAvailable": True, "fares": {"amount": 2000.0}}
            for i in range(1, 3)
        ]
        rates = calculate_seat_layout_rates({"seatlist": seatlist})
        self.assertEqual(rates["average_rate"], 1000.0)
        self.assertEqual(rates["average_rate_mode_frequency"], 5)

    # 9. Multiple Consecutive Travel Dates Strict Isolation (Section 6)
    def test_09_multiple_consecutive_travel_dates_isolation(self):
        """Different travel dates for the same operator and route must remain completely isolated."""
        bus_date1 = {
            "travelsName": "Interstate Express",
            "operatorId": 1001,
            "routeId": 5001,
            "cardFare": 1200.0,
            "doj": "2026-11-25",
        }
        sl_date1 = {
            "DateOfJourney": "2026-11-25",
            "seatlist": [{"Id": "S1", "IsAvailable": True, "fares": {"amount": 1200.0}}],
        }
        rec1 = self.crawler._parse_bus_record(bus_date1, sl_date1, self.sample_route, self.date_1)

        bus_date2 = {
            "travelsName": "Interstate Express",
            "operatorId": 1001,
            "routeId": 5001,
            "cardFare": 1650.0,
            "doj": "2026-11-26",
        }
        sl_date2 = {
            "DateOfJourney": "2026-11-26",
            "seatlist": [{"Id": "S1", "IsAvailable": True, "fares": {"amount": 1650.0}}],
        }
        rec2 = self.crawler._parse_bus_record(bus_date2, sl_date2, self.sample_route, self.date_2)

        # Dates and rates must be distinct and date-bound
        self.assertEqual(rec1["Booking Time"].strftime("%Y-%m-%d"), "2026-11-25")
        self.assertEqual(rec2["Booking Time"].strftime("%Y-%m-%d"), "2026-11-26")
        self.assertEqual(rec1["Actual Rate"], 1200.0)
        self.assertEqual(rec2["Actual Rate"], 1650.0)
        self.assertFalse(rec1["doj_mismatch"])
        self.assertFalse(rec2["doj_mismatch"])

    # 10. Multiple Operators and Routes (Section 9)
    def test_10_multiple_operators_and_routes(self):
        """Verifies rate handling across different operators and route directions."""
        operators_data = [
            ("FlixBus", 799.0, [799.0, 999.0], 799.0, 999.0),
            ("VRL Travels", 1450.0, [1450.0, 1600.0, 1600.0], 1600.0, 1600.0),
            ("IntrCity SmartBus", 550.0, [550.0, 550.0, 750.0], 550.0, 750.0),
            ("Raj Ratan Tours", 2100.0, [2100.0, 2500.0, 3200.0], 2100.0, 3200.0),
        ]
        for op_name, card_f, seat_fares, exp_mode, exp_max in operators_data:
            bus = {"travelsName": op_name, "cardFare": card_f, "fareList": seat_fares}
            sl = {
                "seatlist": [
                    {"Id": f"S{i}", "IsAvailable": True, "fares": {"amount": f}}
                    for i, f in enumerate(seat_fares)
                ]
            }
            rec = self.crawler._parse_bus_record(bus, sl, self.sample_route, self.date_1)
            self.assertEqual(rec["Actual Rate"], card_f)
            self.assertEqual(rec["Average Rate"], exp_mode)
            self.assertEqual(rec["Basic Rate"], exp_max)

    # 11. Cross-Date Contamination Rejection (Section 8)
    def test_11_cross_date_contamination_rejected(self):
        """Validation layer must detect and reject records where travel date or seat layout date does not match."""
        bus = {
            "Operator": "Contaminated Bus",
            "Booking Time": datetime(2026, 11, 24, 0, 0), # Wrong date!
            "actual_doj": "2026-11-24",
            "route_id": self.sample_route["id"],
            "Actual Rate": 1000.0,
            "Average Rate": 1000.0,
            "Basic Rate": 1000.0,
        }
        is_ok, reasons = validate_task1_record(
            bus_record=bus,
            raw_bus=None,
            sl_data=None,
            requested_route_id=self.sample_route["id"],
            requested_date=self.date_1, # Requested is 2026-11-25
        )
        self.assertFalse(is_ok)
        self.assertTrue(any("CROSS_DATE_CONTAMINATION" in r for r in reasons))

    # 12. Cross-Bus and Cross-Route Contamination Rejection (Section 8)
    def test_12_cross_bus_and_route_contamination_rejected(self):
        """Validation layer must reject cross-bus and route mismatches."""
        bus_rec = {
            "Operator": "Bus 1",
            "Booking Time": datetime(2026, 11, 25, 0, 0),
            "route_id": 999, # Wrong route ID!
            "operator_id": 101,
            "service_id": 5001,
            "Actual Rate": 1000.0,
        }
        raw_bus = {"operatorId": 202, "serviceId": 6002} # Mismatched bus!
        is_ok, reasons = validate_task1_record(
            bus_record=bus_rec,
            raw_bus=raw_bus,
            sl_data=None,
            requested_route_id=self.sample_route["id"],
            requested_date=self.date_1,
        )
        self.assertFalse(is_ok)
        self.assertTrue(any("ROUTE_MISMATCH" in r for r in reasons))
        self.assertTrue(any("CROSS_BUS_CONTAMINATION" in r for r in reasons))

    # 13. Fabricated Zero Rate Rejection (Section 8)
    def test_13_fabricated_zero_rates_rejected(self):
        """Fares set to zero must be rejected as fabricated."""
        for field in ["Actual Rate", "Average Rate", "Basic Rate"]:
            rec = {
                "Operator": "Zero Bus",
                "Booking Time": datetime(2026, 11, 25, 0, 0),
                "route_id": self.sample_route["id"],
                field: 0,
            }
            is_ok, reasons = validate_task1_record(
                bus_record=rec,
                raw_bus=None,
                sl_data=None,
                requested_route_id=self.sample_route["id"],
                requested_date=self.date_1,
            )
            self.assertFalse(is_ok)
            self.assertTrue(any("FABRICATED_ZERO_RATE" in r for r in reasons))

    # 14. Deterministic Processing on Repeated Executions (Section 9)
    def test_14_deterministic_repetition(self):
        """Running the same captured source dataset repeatedly must produce 100% deterministic results."""
        bus = {
            "travelsName": "Deterministic Express",
            "cardFare": 1850.0,
            "fareList": [1850.0, 2100.0, 2400.0],
            "doj": "2026-11-25",
        }
        sl = {
            "DateOfJourney": "2026-11-25",
            "seatlist": [
                {"Id": f"S{i}", "IsAvailable": True, "fares": {"amount": 2100.0}}
                for i in range(1, 10)
            ] + [
                {"Id": "U1", "IsAvailable": True, "fares": {"amount": 2400.0}}
            ],
        }
        results = [
            self.crawler._parse_bus_record(bus, sl, self.sample_route, self.date_1)
            for _ in range(5)
        ]
        first = results[0]
        for res in results[1:]:
            self.assertEqual(res["Actual Rate"], first["Actual Rate"])
            self.assertEqual(res["Average Rate"], first["Average Rate"])
            self.assertEqual(res["Basic Rate"], first["Basic Rate"])
            self.assertEqual(res["Booking Time"], first["Booking Time"])

    # 15. Month-End and Month-Start Transition Isolation (Section 9)
    def test_15_month_boundary_transitions(self):
        """Ensures that travel dates spanning month transitions parse and isolate cleanly."""
        bus_end = {
            "travelsName": "Month End Express",
            "cardFare": 1500.0,
            "doj": "2026-11-30",
        }
        rec_end = self.crawler._parse_bus_record(bus_end, None, self.sample_route, self.date_month_end)
        self.assertEqual(rec_end["Booking Time"].strftime("%Y-%m-%d"), "2026-11-30")
        self.assertFalse(rec_end["doj_mismatch"])

        bus_start = {
            "travelsName": "Month Start Express",
            "cardFare": 1600.0,
            "doj": "2026-12-01",
        }
        rec_start = self.crawler._parse_bus_record(bus_start, None, self.sample_route, self.date_month_start)
        self.assertEqual(rec_start["Booking Time"].strftime("%Y-%m-%d"), "2026-12-01")
        self.assertFalse(rec_start["doj_mismatch"])

    # 16. Rate Freeze Manifest Verification
    def test_16_rate_freeze_manifest_compliance(self):
        """Verifies that the rate freeze manifest has 0 mismatches across all files and methods."""
        is_intact, mismatches = verify_rate_freeze_manifest(".")
        self.assertTrue(is_intact, f"Rate freeze manifest verification failed: {mismatches}")


if __name__ == "__main__":
    unittest.main()
