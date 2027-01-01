"""
Tests for Daily Live RedBus Website-to-Excel Pricing & Booked-Seats Verification Engine.
"""

import os
import sys
import tempfile
import unittest
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from redbus_store import RedBusDataStore
from website_verifier import (
    STATUS_BOOKED_SEATS_MISMATCH,
    STATUS_EXACT_WEBSITE_MATCH,
    STATUS_PARTIALLY_VERIFIED,
    STATUS_PRICE_CHANGED,
    STATUS_PRICING_MISMATCH,
    STATUS_VERIFICATION_UNAVAILABLE,
    compare_single_record,
    summarize_website_verification,
    verify_task3_against_verified_task2_evidence,
)


class TestWebsiteToExcelVerification(unittest.TestCase):
    def test_exact_website_match_zero_tolerance(self):
        rec = compare_single_record(
            route="HYDERABAD TO GOA",
            operator="Zingbus Plus",
            bus_identity="svc_101",
            travel_date="2026-12-07",
            excel_rate=580.0,
            excel_booked=14,
            website_evidence={
                "website_displayed_rate": 580.0,
                "website_booked_seats": 14,
                "source_evidence_ref": "LIVE_REDBUS_DOM_LISTING_CARD",
                "website_verification_timestamp": "2026-12-07 16:30:00",
            },
            collection_timestamp="2026-12-07 16:29:50",
        )
        self.assertEqual(rec.verification_status, STATUS_EXACT_WEBSITE_MATCH)
        self.assertEqual(rec.rate_difference, 0.0)
        self.assertEqual(rec.booked_difference, 0)

    def test_automatic_580_vs_631_mismatch_detection(self):
        rec = compare_single_record(
            route="HYDERABAD TO GOA",
            operator="Zingbus Plus",
            bus_identity="svc_101",
            travel_date="2026-12-07",
            excel_rate=631.0,
            excel_booked=14,
            website_evidence={
                "website_displayed_rate": 580.0,
                "website_booked_seats": 14,
                "source_evidence_ref": "LIVE_REDBUS_DOM_LISTING_CARD",
            },
        )
        self.assertEqual(rec.verification_status, STATUS_PRICING_MISMATCH)
        self.assertEqual(rec.rate_difference, 51.0)
        self.assertIn("+51.00", rec.diagnosis)

    def test_distinguishes_genuine_price_change_during_verification(self):
        rec = compare_single_record(
            route="HYDERABAD TO GOA",
            operator="Zingbus Plus",
            bus_identity="svc_101",
            travel_date="2026-12-07",
            excel_rate=580.0,
            excel_booked=14,
            website_evidence={
                "collection_time_dom_rate": 580.0,
                "website_displayed_rate": 650.0,
                "website_booked_seats": 14,
                "source_evidence_ref": "LIVE_REDBUS_DOM_RECHECK",
            },
        )
        self.assertEqual(rec.verification_status, STATUS_PRICE_CHANGED)

    def test_booked_seats_mismatch_detected(self):
        rec = compare_single_record(
            route="HYDERABAD TO GOA",
            operator="Orange",
            bus_identity="svc_202",
            travel_date="2026-12-07",
            excel_rate=900.0,
            excel_booked=10,
            website_evidence={
                "website_displayed_rate": 900.0,
                "website_booked_seats": 12,
                "source_evidence_ref": "LIVE_REDBUS_DOM_LISTING_CARD",
            },
        )
        self.assertEqual(rec.verification_status, STATUS_BOOKED_SEATS_MISMATCH)
        self.assertEqual(rec.booked_difference, -2)

    def test_no_website_evidence_never_claims_exact_match(self):
        rec = compare_single_record(
            route="HYDERABAD TO GOA",
            operator="Orange",
            bus_identity="svc_202",
            travel_date="2026-12-07",
            excel_rate=900.0,
            excel_booked=10,
            website_evidence=None,
        )
        self.assertEqual(rec.verification_status, STATUS_VERIFICATION_UNAVAILABLE)
        summary = summarize_website_verification([rec])
        self.assertEqual(summary["final_status"], STATUS_VERIFICATION_UNAVAILABLE)
        self.assertEqual(summary["website_verification_coverage_pct"], 0.0)

    def test_task3_historical_verified_against_verified_task2_evidence_and_db_persistence(self):
        t3_recs = [
            {
                "route_id": 1,
                "route_name": "HYDERABAD TO GOA",
                "bus_id": "svc_101",
                "operator_name": "Zingbus",
                "collection_date": "2026-12-05",
                "journey_date": "2026-12-07",
                "booked_seats": 15,
                "actual_rate": 580.0,
                "collected_at": "2026-12-05 10:00:00",
            }
        ]
        verified_t2 = {
            (1, "svc_101", "2026-12-05", "2026-12-07"): {
                "website_displayed_rate": 580.0,
                "website_booked_seats": 15,
                "source_evidence_ref": "VERIFIED_TASK2_DOM_SNAPSHOT_20261205",
                "website_verification_timestamp": "2026-12-05 10:00:05",
            }
        }
        summary = verify_task3_against_verified_task2_evidence(t3_recs, verified_t2)
        self.assertEqual(summary["final_status"], STATUS_EXACT_WEBSITE_MATCH)
        self.assertEqual(summary["exact_pricing_matches"], 1)

        with tempfile.TemporaryDirectory() as td:
            store = RedBusDataStore(os.path.join(td, "web_ver.db"))
            saved = store.record_website_verifications("RUN_1", "SNAP_1", summary["records"])
            self.assertEqual(saved, 1)


if __name__ == "__main__":
    unittest.main(verbosity=2)
