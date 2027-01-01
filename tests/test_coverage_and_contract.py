"""
Section 14 Mandatory Contract, Coverage Ledger, Recovery, and Future-Date Discovery Tests.
"""

import os
import sys
import tempfile
import unittest
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from config import ROUTES_40
from coverage_ledger import (
    LEDGER_COMPLETE_VERIFIED,
    LEDGER_EVIDENCE_MISSING,
    LEDGER_PARTIAL_PAGINATION,
    LEDGER_PARTIAL_SEAT_LAYOUT_MISSING,
    LEDGER_RATE_MISMATCH,
    LEDGER_RETRYABLE_FAILURE,
    LEDGER_VERIFIED_NO_SERVICES,
    CoverageLedgerEntry,
    RouteDateCoverageLedger,
    classify_route_date_status,
    merge_recovered_records,
)
from excel_engine_task2 import Task2ExcelEngine
from website_verifier import (
    STATUS_ACCEPTABLE_RATE_DIFFERENCE,
    STATUS_EXACT_WEBSITE_MATCH,
    STATUS_PRICING_MISMATCH,
    compare_single_record,
)


class TestPermanentContractAndRecovery(unittest.TestCase):
    def test_approved_thirty_rupee_rate_tolerance_boundaries(self):
        ev = {
            "website_displayed_rate": 580.0,
            "website_booked_seats": 10,
            "source_evidence_ref": "LIVE_REDBUS_DOM_LISTING_CARD",
        }
        # Exact match (₹0.00)
        r0 = compare_single_record("PUNE TO GOA", "Zingbus", "svc_1", "2026-12-08", 580.0, 10, ev)
        self.assertEqual(r0.verification_status, STATUS_EXACT_WEBSITE_MATCH)
        # Acceptable within ₹30.00 (both positive and negative: ±1.00, ±15.00, ±29.99, ±30.00)
        for delta in (1.00, -1.00, 15.00, -15.00, 29.99, -29.99, 30.00, -30.00):
            r_ok = compare_single_record("PUNE TO GOA", "Zingbus", "svc_1", "2026-12-08", 580.0 + delta, 10, ev)
            self.assertEqual(r_ok.verification_status, STATUS_ACCEPTABLE_RATE_DIFFERENCE, f"Failed for delta={delta}")
        # Unacceptable above ₹30.00 (both positive and negative: ±30.01, ±31.00, ±51.00)
        for delta in (30.01, -30.01, 31.00, -31.00, 51.00, -51.00):
            r_bad = compare_single_record("PUNE TO GOA", "Zingbus", "svc_1", "2026-12-08", 580.0 + delta, 10, ev)
            self.assertEqual(r_bad.verification_status, STATUS_PRICING_MISMATCH, f"Should fail for delta={delta}")
        # Booked seats difference of 1 MUST fail (0 tolerance)
        r_bk = compare_single_record("PUNE TO GOA", "Zingbus", "svc_1", "2026-12-08", 580.0, 11, ev)
        self.assertEqual(r_bk.verification_status, "BOOKED SEATS MISMATCH")
        # Task 3 historical reconciliation MUST remain strictly ₹0.00 tolerance (₹1.00 fails)
        from website_verifier import verify_task3_against_verified_task2_evidence
        t3_bad = verify_task3_against_verified_task2_evidence(
            [{"route_id": 1, "bus_id": "s1", "operator_name": "Z", "collection_date": "2026-12-08", "journey_date": "2026-12-09", "actual_rate": 581.0, "booked_seats": 10}],
            {(1, "s1", "2026-12-08", "2026-12-09"): ev},
        )
        self.assertEqual(t3_bad["final_status"], STATUS_PRICING_MISMATCH)

    def test_new_future_date_bus_service_preserved_in_task2(self):
        with tempfile.TemporaryDirectory() as td:
            wb_path = os.path.join(td, "t2_future.xlsx")
            t2 = Task2ExcelEngine(wb_path, start_date=date(2026, 12, 7), end_date=date(2026, 12, 15))
            route = ROUTES_40[0]
            # Day 1 (07-Dec): 1 bus exists
            t2.update_route_date_data(
                route,
                [{"Operator": "OpA", "Dep Time": "20:00", "Dep Point": "P1", "serviceId": "s1", "Booked Seats": 10, "Actual Rate": 800}],
                date(2026, 12, 7),
            )
            # Day 2 (08-Dec): genuinely new future-date bus OpB appears -> must be appended, NOT discarded!
            stats = t2.update_route_date_data(
                route,
                [
                    {"Operator": "OpA", "Dep Time": "20:00", "Dep Point": "P1", "serviceId": "s1", "Booked Seats": 12, "Actual Rate": 850},
                    {"Operator": "OpB", "Dep Time": "21:30", "Dep Point": "P2", "serviceId": "s2", "Booked Seats": 5, "Actual Rate": 950},
                ],
                date(2026, 12, 8),
            )
            self.assertEqual(stats["new_rows_added"], 1)
            self.assertEqual(stats["buses_written"], 2)

    def test_coverage_ledger_statuses_and_targeted_recovery(self):
        self.assertEqual(
            classify_route_date_status(10, 10, 10, 10, website_evidence_verified=True),
            LEDGER_COMPLETE_VERIFIED,
        )
        self.assertEqual(
            classify_route_date_status(10, 10, 10, 10, website_evidence_verified=False),
            LEDGER_EVIDENCE_MISSING,
        )
        self.assertEqual(
            classify_route_date_status(10, 8, 8, 8, website_evidence_verified=True),
            LEDGER_PARTIAL_PAGINATION,
        )
        self.assertEqual(
            classify_route_date_status(10, 10, 10, 9, website_evidence_verified=True),
            LEDGER_PARTIAL_SEAT_LAYOUT_MISSING,
        )
        self.assertEqual(
            classify_route_date_status(0, 0, 0, 0, source_response_valid=True),
            LEDGER_VERIFIED_NO_SERVICES,
        )
        self.assertEqual(
            classify_route_date_status(None, 0, 0, 0, source_response_valid=True),
            LEDGER_RETRYABLE_FAILURE,
        )

        ledger = RouteDateCoverageLedger()
        ledger.record(CoverageLedgerEntry(1, "R1", "2026-12-07", 10, 10, 10, 10, 10, 10, 0, 0, 0, True, LEDGER_COMPLETE_VERIFIED))
        ledger.record(CoverageLedgerEntry(2, "R2", "2026-12-08", 10, 10, 10, 10, 8, 10, 2, 0, 1, True, LEDGER_PARTIAL_SEAT_LAYOUT_MISSING))
        targets = ledger.identify_recovery_targets(max_retries=3)
        self.assertEqual(len(targets), 1)
        self.assertEqual(targets[0].route_id, 2)

    def test_recovery_merge_never_overwrites_verified_values_with_none(self):
        existing = [{"serviceId": "s1", "Operator": "OpA", "Actual Rate": 800, "Booked Seats": None}]
        recovered = [{"serviceId": "s1", "Operator": "OpA", "Actual Rate": None, "Booked Seats": 14}]
        merged = merge_recovered_records(existing, recovered)
        self.assertEqual(len(merged), 1)
        self.assertEqual(merged[0]["Actual Rate"], 800)
        self.assertEqual(merged[0]["Booked Seats"], 14)

    def test_permanent_contract_docs_and_agents_md_exist(self):
        root = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
        for rel in (
            "AGENTS.md",
            os.path.join("docs", "PERMANENT_DATA_CONTRACT.md"),
            os.path.join("docs", "RATE_DEFINITIONS.md"),
            os.path.join("docs", "DATA_COMPLETENESS_RULES.md"),
            os.path.join("docs", "VERIFICATION_POLICY.md"),
            os.path.join("docs", "PRODUCTION_ACCEPTANCE_CRITERIA.md"),
        ):
            self.assertTrue(os.path.isfile(os.path.join(root, rel)), f"Missing required contract doc: {rel}")


if __name__ == "__main__":
    unittest.main(verbosity=2)
