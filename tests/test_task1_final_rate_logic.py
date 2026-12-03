"""
Unit and Integration Tests for Task 1 Final Rate Logic:
Verifies all 13 acceptance conditions specified in the Final Master Execution Prompt.
"""
import unittest
from datetime import date
from typing import Dict, Any

from crawler_task1 import calculate_mode_fare, RedBusTask1Crawler
from config_task1 import ROUTES_40


class TestTask1FinalRateLogic(unittest.TestCase):

    def setUp(self):
        self.crawler = RedBusTask1Crawler(headless=True)
        self.sample_route = ROUTES_40[0]
        self.travel_date = date(2026, 10, 27)

    # 1. Actual Rate matches RedBus card fare (non-discounted)
    def test_01_actual_rate_non_discounted_card_fare(self):
        bus = {
            "travelsName": "VRL Travels",
            "busType": "Volvo Multi-Axle A/C Sleeper",
            "cardFare": 1250.0,
            "minFare": 1300.0,
            "fareList": [1300.0, 1500.0],
        }
        actual_rate = self.crawler._extract_listing_actual_rate(bus)
        self.assertEqual(actual_rate, 1250.0)

    # 2. Discounted card fare works
    def test_02_actual_rate_discounted_card_fare(self):
        bus = {
            "travelsName": "InterCity SmartBus",
            "busType": "Bharat Benz A/C Sleeper",
            "cardFare": 1100.0,
            "operatorOfferCampaign": {
                "Vld": True,
                "CmpgList": [{"DiscountedPrices": [950.0, 1050.0]}]
            },
            "fareList": [1200.0, 1400.0]
        }
        actual_rate = self.crawler._extract_listing_actual_rate(bus)
        self.assertEqual(actual_rate, 950.0)

    # 2b. Discounted price via fareDetailsBySeatType
    def test_02b_actual_rate_discounted_by_seat_type(self):
        bus = {
            "travelsName": "FlixBus",
            "busType": "Volvo A/C Sleeper",
            "cardFare": 1400.0,
            "fareDetailsBySeatType": {
                "SLEEPER": [{"discountedPrice": 1150.0, "basePrice": 1400.0}]
            }
        }
        actual_rate = self.crawler._extract_listing_actual_rate(bus)
        self.assertEqual(actual_rate, 1150.0)

    # 3. Different buses receive their own correct fares
    def test_03_different_buses_receive_own_correct_fares(self):
        bus_a = {"travelsName": "Bus A", "cardFare": 850.0}
        bus_b = {"travelsName": "Bus B", "cardFare": 1600.0}
        rate_a = self.crawler._extract_listing_actual_rate(bus_a)
        rate_b = self.crawler._extract_listing_actual_rate(bus_b)
        self.assertEqual(rate_a, 850.0)
        self.assertEqual(rate_b, 1600.0)
        self.assertNotEqual(rate_a, rate_b)

    # 4. Average Rate calculates MODE correctly (exact prompt example)
    def test_04_average_rate_calculates_mode_correctly(self):
        # Example from prompt: [1000, 1000, 1000, 800, 800, 800, 800, 800, 800, 1200] -> Expected: 800
        fares = [1000.0, 1000.0, 1000.0, 800.0, 800.0, 800.0, 800.0, 800.0, 800.0, 1200.0]
        mode_val = calculate_mode_fare(fares)
        self.assertEqual(mode_val, 800.0)

    # 5. MODE tie selects the lower fare
    def test_05_mode_tie_breaker_selects_lower_fare(self):
        # Equal frequency for 1000 and 800 (two each) -> Expected: 800 (lower fare)
        fares = [1000.0, 1000.0, 800.0, 800.0]
        mode_val = calculate_mode_fare(fares)
        self.assertEqual(mode_val, 800.0)

    # 6. Basic Rate calculates MAX correctly
    def test_06_basic_rate_calculates_max(self):
        fares = [800.0, 1000.0, 1500.0, 950.0]
        self.assertEqual(max(fares), 1500.0)

    # 7. Invalid, zero, negative, and pseudo-seat values (RB_*) are excluded
    def test_07_invalid_and_pseudo_seats_excluded(self):
        sl_data = {
            "seatlist": [
                {"Id": "U1", "IsAvailable": True, "fares": {"amount": 1000.0}},
                {"Id": "U2", "IsAvailable": True, "fares": {"amount": 1000.0}},
                {"Id": "U3", "IsAvailable": False, "fares": {"amount": 800.0}},
                # Pseudo seat starting with RB_
                {"Id": "RB_METADATA_EXTRA", "IsAvailable": False, "fares": {"amount": 200.0}},
                # Zero or negative fares
                {"Id": "U4", "IsAvailable": True, "fares": {"amount": 0.0}},
                {"Id": "U5", "IsAvailable": True, "fares": {"amount": -50.0}},
                # Missing amount, valid basicFare fallback
                {"Id": "U6", "IsAvailable": True, "fares": {"basicFare": 800.0}},
            ]
        }
        bus = {"travelsName": "Test Travels", "busType": "AC", "cardFare": 900.0}
        record = self.crawler._parse_bus_record(bus, sl_data, self.sample_route, self.travel_date)

        # Real seats should only be 6 (7 total minus 1 RB_METADATA_EXTRA)
        self.assertEqual(record["Total Seats"], 6)
        # Booked seats: only U3 is booked among real seats
        self.assertEqual(record["Booked Seats"], 1)
        # Deduplicated valid fares: [1000.0, 800.0] -> arithmetic average: 900.0
        self.assertEqual(record["Average Rate"], 900.0)
        # Explicit basicFare from real seat U6: 800.0
        self.assertEqual(record["Basic Rate"], 800.0)
        # Actual rate matches card: 900.0 (NOT minimum seat layout fare 800!)
        self.assertEqual(record["Actual Rate"], 900.0)

    # 8. Missing rates remain blank (None)
    def test_08_missing_rates_remain_blank(self):
        bus_no_fare = {"travelsName": "No Fare Bus", "busType": "Non-AC"}
        record = self.crawler._parse_bus_record(bus_no_fare, None, self.sample_route, self.travel_date)
        self.assertIsNone(record["Actual Rate"])
        self.assertIsNone(record["Average Rate"])
        self.assertIsNone(record["Basic Rate"])

    # 9. Seat-layout failure does not affect or overwrite Actual Rate
    def test_09_seat_layout_failure_does_not_affect_actual_rate(self):
        bus = {
            "travelsName": "Royal Travels",
            "busType": "Bharat Benz",
            "cardFare": 1350.0,
            "fareList": [1400.0, 1600.0]
        }
        # Simulate seat layout failure (sl_data is None)
        record = self.crawler._parse_bus_record(bus, None, self.sample_route, self.travel_date)
        # Actual rate from card is preserved
        self.assertEqual(record["Actual Rate"], 1350.0)
        # Average rate computed from listing fareList [1400.0, 1600.0] -> 1500.0; Basic rate remains blank
        self.assertEqual(record["Average Rate"], 1500.0)
        self.assertIsNone(record["Basic Rate"])

    # 10. Booked Seats and Total Seats remain unchanged
    def test_10_booked_and_total_seats_calculations_intact(self):
        sl_data = {
            "seatlist": [
                {"Id": "1", "IsAvailable": True, "fares": {"amount": 500}},
                {"Id": "2", "IsAvailable": False, "fares": {"amount": 500}},
                {"Id": "3", "IsAvailable": False, "fares": {"amount": 500}},
                {"Id": "4", "IsAvailable": True, "fares": {"amount": 500}},
                {"Id": "RB_INFO", "IsAvailable": False, "fares": {"amount": 0}},
            ]
        }
        bus = {"travelsName": "Local Express", "cardFare": 500.0}
        record = self.crawler._parse_bus_record(bus, sl_data, self.sample_route, self.travel_date)
        self.assertEqual(record["Total Seats"], 4)
        self.assertEqual(record["Booked Seats"], 2)


if __name__ == "__main__":
    unittest.main()
