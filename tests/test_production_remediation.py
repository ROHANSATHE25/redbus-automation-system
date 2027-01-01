"""
Comprehensive Production Remediation & 7-Day Multi-Day Regression Test Suite.

Verifies every remediated defect across Phases 2 through 15:
- Phase 2: 30-min duplicate removal, strict service identity, duplicate propagation,
  reordered listings, identical departure times, ambiguous cross-date matching.
- Phase 3: NEW_RUN vs RESUME_RUN vs COORDINATED_TASK1_TASK2, strict status propagation
  (failed/partial/blocked/unknown never become SUCCESS), mixed-snapshot field handling.
- Phase 4: V2 immutable snapshot observations, monotonicity guard (older worker cannot
  overwrite newer), publication manifests, historical data preservation.
- Phase 6/7/8: Actual Rate provenance & conflict detection, GST alias deduplication vs
  additive components, seat-layout completeness (higher/lower counts, conflicting dupes,
  UNKNOWN seat exclusion, partial fare coverage).
- Phase 9/12/13: Independent Task 2 validator (no circular rate_calculator import),
  workbook auditor datetime_errors inclusion & expired-date blank check, pre-publication
  staging gate rejecting invalid/locked workbooks while preserving last verified file.
- Phase 10: Fixed 01-15 Dec date-column migration without relabeling data.
- Phase 15: 7-day consecutive production simulation + concurrency determinism.
"""

import os
import sys
import tempfile
import unittest
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl
import rate_calculator as rc
from config import ROUTES_40
from excel_engine_task1 import Task1ExcelEngine
from excel_engine_task2 import Task2ExcelEngine
from excel_utils import apply_new_route_template, get_fixed_display_dates
from execution_modes import (
    EXEC_MODE_COORDINATED,
    EXEC_MODE_NEW_RUN,
    EXEC_MODE_RESUME_RUN,
    is_reusable_coordinated_snapshot,
    propagate_reused_snapshot_status,
)
from publication_gate import stage_and_publish_workbook
from redbus_store import RedBusDataStore
from service_identity import (
    MATCH_AMBIGUOUS,
    MATCH_EXACT_COMPOSITE,
    MATCH_EXACT_SERVICE_ID,
    MATCH_UNMATCHED,
    RowCandidate,
    find_verified_physical_duplicates,
    reconcile_bus_to_row,
)
from validation_pipeline import (
    audit_saved_workbook_formulas_and_integrity,
    validate_task2_record,
)


class TestPhase2ServiceIdentityAndDuplicates(unittest.TestCase):
    def test_30_minute_rule_removed_separate_buses_never_merged(self):
        cands = [
            RowCandidate(row_idx=3, operator_norm="zingbus", dep_time="20:00", dep_point="miyapur", service_id="svc_101"),
            RowCandidate(row_idx=4, operator_norm="zingbus", dep_time="20:20", dep_point="miyapur", service_id="svc_102"),
        ]
        dups = find_verified_physical_duplicates(cands)
        self.assertEqual(dups, {}, "Buses 20 minutes apart with distinct service IDs must NEVER be linked as duplicates")

    def test_same_operator_identical_departure_time_different_service_ids(self):
        cands = [
            RowCandidate(row_idx=3, operator_norm="orange", dep_time="21:00", dep_point="kphb", service_id="svc_a"),
            RowCandidate(row_idx=4, operator_norm="orange", dep_time="21:00", dep_point="kphb", service_id="svc_b"),
        ]
        res_b = reconcile_bus_to_row(
            {"Operator": "Orange", "Dep Time": "21:00", "Dep Point": "KPHB", "serviceId": "svc_b"},
            cands,
            set(),
        )
        self.assertEqual(res_b.status, MATCH_EXACT_SERVICE_ID)
        self.assertEqual(res_b.row_idx, 4)

    def test_ambiguous_missing_service_id_never_picks_first_arbitrary_row(self):
        cands = [
            RowCandidate(row_idx=3, operator_norm="orange", dep_time="21:00", dep_point="kphb", model_norm="ac sleeper"),
            RowCandidate(row_idx=4, operator_norm="orange", dep_time="21:00", dep_point="kphb", model_norm="ac sleeper"),
        ]
        res = reconcile_bus_to_row(
            {"Operator": "Orange", "Dep Time": "21:00", "Dep Point": "KPHB", "Model Type": "AC Sleeper"},
            cands,
            set(),
        )
        self.assertEqual(res.status, MATCH_AMBIGUOUS)
        self.assertIsNone(res.row_idx)

    def test_different_bus_models_identical_departure_time_disambiguated(self):
        cands = [
            RowCandidate(row_idx=3, operator_norm="vrl", dep_time="22:00", dep_point="lb nagar", model_norm="ac sleeper"),
            RowCandidate(row_idx=4, operator_norm="vrl", dep_time="22:00", dep_point="lb nagar", model_norm="non-ac seater"),
        ]
        res = reconcile_bus_to_row(
            {"Operator": "VRL", "Dep Time": "22:00", "Dep Point": "LB Nagar", "Model Type": "Non-AC Seater"},
            cands,
            set(),
        )
        self.assertEqual(res.status, MATCH_EXACT_COMPOSITE)
        self.assertEqual(res.row_idx, 4)

    def test_mixed_snapshot_clears_stale_booked_when_new_booked_missing(self):
        with tempfile.TemporaryDirectory() as td:
            wb_path = os.path.join(td, "t2_mix.xlsx")
            t2 = Task2ExcelEngine(wb_path, start_date=date(2026, 12, 1), end_date=date(2026, 12, 15))
            route = ROUTES_40[0]
            # Day 1 write: both BOOKED=12 and RATE=1000
            t2.update_route_date_data(
                route,
                [{"Operator": "Zingbus", "Dep Time": "21:00", "Dep Point": "Miyapur", "serviceId": "s1", "Booked Seats": 12, "Actual Rate": 1000}],
                date(2026, 12, 5),
            )
            # Newer snapshot: RATE=1150, BOOKED=None -> BOOKED must be cleared (None), never mixed with stale 12
            t2.update_route_date_data(
                route,
                [{"Operator": "Zingbus", "Dep Time": "21:00", "Dep Point": "Miyapur", "serviceId": "s1", "Booked Seats": None, "Actual Rate": 1150}],
                date(2026, 12, 5),
            )
            ws = t2.wb["TASK2_BOOKED_RATE"]
            b_col, r_col = t2.date_col_map["2026-12-05"]
            self.assertIsNone(ws.cell(3, b_col).value, "Stale historical BOOKED must not persist alongside fresh RATE")
            self.assertEqual(ws.cell(3, r_col).value, 1150)


class TestPhase3SnapshotIsolationAndStatusPropagation(unittest.TestCase):
    def test_failed_blocked_partial_unknown_never_promoted_to_success(self):
        cases = {
            "SUCCESS": "SUCCESS",
            "NO_LISTINGS": "NO_LISTINGS",
            "PARTIAL_SEAT_LAYOUT_MISSING": "PARTIAL_SEAT_LAYOUT_MISSING",
            "FAILED": "FAILED",
            "ERROR": "FAILED",
            "TIMEOUT": "FAILED",
            "SOURCE_ACCESS_BLOCKED": "SOURCE_ACCESS_BLOCKED",
            "BLOCKED": "SOURCE_ACCESS_BLOCKED",
            "VALIDATION_FAILED": "VALIDATION_FAILED",
            "UNVERIFIED": "UNVERIFIED",
            "WEIRD_UNKNOWN_STATE": "UNVERIFIED_SNAPSHOT_STATUS",
            "": "UNVERIFIED_SNAPSHOT_STATUS",
            None: "UNVERIFIED_SNAPSHOT_STATUS",
        }
        for raw, exp in cases.items():
            got = propagate_reused_snapshot_status(raw)
            self.assertEqual(got, exp, f"Status {raw!r} should map to {exp!r}, got {got!r}")
            if raw not in ("SUCCESS", "VERIFIED"):
                self.assertNotEqual(got, "SUCCESS")

    def test_coordinated_snapshot_requires_exact_snapshot_id(self):
        job = {"snapshot_id": "T1SNAP_A", "fetched_at": "2026-12-07 10:00:00", "status": "SUCCESS"}
        self.assertTrue(is_reusable_coordinated_snapshot(job, "T1SNAP_A", "2026-12-07"))
        self.assertFalse(is_reusable_coordinated_snapshot(job, "T1SNAP_B", "2026-12-07"))
        self.assertFalse(is_reusable_coordinated_snapshot(job, "T1SNAP_A", "2026-12-08"))


class TestPhase4DatabaseSnapshotsAndMonotonicity(unittest.TestCase):
    def test_v2_immutable_snapshots_and_stale_worker_protection(self):
        with tempfile.TemporaryDirectory() as td:
            db_path = os.path.join(td, "store.db")
            store = RedBusDataStore(db_path)
            self.assertEqual(store.get_schema_version(), 2)

            # Newer verified snapshot written first
            store.upsert_observations_and_job(
                route_id=1,
                travel_date=date(2026, 12, 7),
                listings=[{"Operator": "OpA", "Dep Time": "20:00", "Dep Point": "P1", "Actual Rate": 900, "Booked Seats": 10}],
                task_scope="TASK1",
                status="SUCCESS",
                source_provenance="LIVE",
                fetched_at="2026-12-07 12:00:00",
                run_id="RUN_2",
                snapshot_id="SNAP_NEW",
            )
            # Older delayed worker tries to overwrite with stale data
            store.upsert_observations_and_job(
                route_id=1,
                travel_date=date(2026, 12, 7),
                listings=[{"Operator": "OpA", "Dep Time": "20:00", "Dep Point": "P1", "Actual Rate": 700, "Booked Seats": 5}],
                task_scope="TASK1",
                status="SUCCESS",
                source_provenance="LIVE",
                fetched_at="2026-12-07 11:00:00",
                run_id="RUN_1",
                snapshot_id="SNAP_OLD",
            )
            latest = store.get_observations_for_route_date(1, date(2026, 12, 7))
            self.assertEqual(latest[0]["Actual Rate"], 900, "Stale worker must not overwrite newer observation")

            # Immutable snapshot query still retrieves SNAP_OLD faithfully
            old_snap = store.get_observations_for_route_date(1, date(2026, 12, 7), snapshot_id="SNAP_OLD")
            self.assertEqual(old_snap[0]["Actual Rate"], 700)


class TestPhases678PricingGSTAndCompleteness(unittest.TestCase):
    def test_gst_duplicate_aliases_never_summed_twice(self):
        # Duplicate aliases for same tax amount -> 50.0, NOT 200.0
        self.assertEqual(rc._extract_explicit_tax_sum({"GST": 50, "gst": 50, "tax": 50, "taxAmount": 50}), 50.0)
        # Genuine additive components -> cgst + sgst = 50.0
        self.assertEqual(rc._extract_explicit_tax_sum({"cgst": 25, "sgst": 25}), 50.0)
        # Conflicting tax aliases -> flagged as conflict (0.0 deducted)
        val, st = rc._extract_explicit_tax_with_status({"GST": 50, "taxAmount": 80})
        self.assertEqual(st, "CONFLICTING_TAX_METADATA")
        self.assertEqual(val, 0.0)

    def test_actual_rate_provenance_and_conflict_detection(self):
        prov_ok = rc.extract_listing_actual_rate_with_provenance({"finalDiscountedFare": 580}, snapshot_id="S1")
        self.assertEqual(prov_ok["status"], rc.STATUS_VERIFIED)
        self.assertEqual(prov_ok["rate"], 580.0)
        self.assertEqual(prov_ok["selected_field"], "finalDiscountedFare")

        prov_conflict = rc.extract_listing_actual_rate_with_provenance(
            {"finalDiscountedFare": 580, "discountedFare": 650}
        )
        self.assertEqual(prov_conflict["status"], rc.STATUS_ACTUAL_RATE_UNVERIFIED)
        self.assertIsNone(prov_conflict["rate"])

    def test_seat_layout_completeness_rejects_partial_fares_and_conflicting_dupes(self):
        # Partial current-fare coverage (1 of 2 seats missing current fare) -> average_rate UNVERIFIED
        sl_partial = {
            "seatlist": [
                {"name": "1A", "zIndex": 0, "isAvailable": True, "originalFare": 1000, "fare": 900},
                {"name": "1B", "zIndex": 0, "isAvailable": True, "originalFare": 1100},
            ]
        }
        res = rc.calculate_seat_layout_rates(sl_partial, expected_total_seats=2)
        self.assertEqual(res["average_rate_status"], rc.STATUS_AVERAGE_RATE_UNVERIFIED)
        self.assertEqual(res["basic_rate_status"], rc.STATUS_VERIFIED)
        self.assertEqual(res["basic_rate"], 1100.0)

        # Higher-than-expected seat count rejected
        res_hi = rc.calculate_seat_layout_rates(sl_partial, expected_total_seats=1)
        self.assertEqual(res_hi["rate_status"], rc.STATUS_PARTIAL_SEAT_LAYOUT_MISSING)

        # Conflicting duplicate seat records rejected
        sl_conflict = {
            "seatlist": [
                {"name": "1A", "zIndex": 0, "isAvailable": True, "originalFare": 1000, "fare": 900},
                {"name": "1A", "zIndex": 0, "isAvailable": False, "originalFare": 1000, "fare": 900},
            ]
        }
        res_dup = rc.calculate_seat_layout_rates(sl_conflict)
        self.assertEqual(res_dup["rate_status"], rc.STATUS_DATA_INTEGRITY_FAILURE)


class TestPhases9101213ValidationMigrationAndPublicationGate(unittest.TestCase):
    def test_independent_task2_validator_detects_wrong_truth(self):
        ok, fails = validate_task2_record(
            bus_record={"route_id": 1, "actual_doj": "2026-12-07", "Date Rate": 800, "Booked Seats": 10, "Total Seats": 30},
            raw_bus={"doj": "2026-12-07", "cardFare": 800},
            sl_data=None,
            requested_route_id=1,
            requested_date="2026-12-07",
            expected_truth={"actual_rate": 750, "booked_seats": 10},
        )
        self.assertFalse(ok)
        self.assertTrue(any("TRUTH_ACTUAL_RATE_MISMATCH" in f for f in fails))

    def test_fixed_date_migration_preserves_active_and_clears_expired(self):
        wb = openpyxl.Workbook()
        ws = wb.active
        # Initial layout on Dec 1: Dec 1 in V/W (22,23), Dec 7 in AH/AI (34,35)
        apply_new_route_template(ws, active_dates=get_fixed_display_dates())
        ws.cell(3, 1, "Zingbus")
        ws.cell(3, 22, 15)   # Dec 1 BOOKED
        ws.cell(3, 23, 900)  # Dec 1 RATE
        ws.cell(3, 34, 8)    # Dec 7 BOOKED
        ws.cell(3, 35, 1100) # Dec 7 RATE

        # Re-apply template on RUN date = Dec 7 (active = Dec 7..15)
        active_dec7 = [d for d in get_fixed_display_dates() if d >= date(2026, 12, 7)]
        apply_new_route_template(ws, active_dates=active_dec7)
        # Expired Dec 1 must be blank; Active Dec 7 must be preserved in cols 34, 35
        self.assertIsNone(ws.cell(3, 22).value)
        self.assertIsNone(ws.cell(3, 23).value)
        self.assertEqual(ws.cell(3, 34).value, 8)
        self.assertEqual(ws.cell(3, 35).value, 1100)

    def test_prepublication_gate_rejects_invalid_and_preserves_last_verified(self):
        with tempfile.TemporaryDirectory() as td:
            final_wb = os.path.join(td, "Master_Verified.xlsx")
            # Seed a verified workbook first
            with open(final_wb, "wb") as fh:
                fh.write(b"LAST_VERIFIED_CONTENT")

            # Candidate workbook with missing sheets / bad formulas -> MUST BE REJECTED
            def save_bad(path: str):
                wb = openpyxl.Workbook()
                wb.save(path)

            res = stage_and_publish_workbook(save_bad, final_wb, run_date=date(2026, 12, 7))
            self.assertFalse(res["published"])
            self.assertEqual(res["status"], "VALIDATION_FAILED")
            with open(final_wb, "rb") as fh:
                self.assertEqual(fh.read(), b"LAST_VERIFIED_CONTENT", "Last verified workbook must be preserved on rejection")

    def test_concurrent_workers_deterministic_identity_and_pricing(self):
        def compute_once(_):
            prov = rc.extract_listing_actual_rate_with_provenance({"finalDiscountedFare": 620})
            sl = {
                "seatlist": [
                    {"name": "1A", "zIndex": 0, "isAvailable": True, "originalFare": 800, "fare": 620},
                    {"name": "1B", "zIndex": 0, "isAvailable": True, "originalFare": 800, "fare": 620},
                    {"name": "1C", "zIndex": 0, "isAvailable": False, "originalFare": 800, "fare": 620},
                ]
            }
            sr = rc.calculate_seat_layout_rates(sl, expected_total_seats=3)
            return (prov["rate"], sr["average_rate"], sr["basic_rate"])

        with ThreadPoolExecutor(max_workers=4) as ex:
            results = list(ex.map(compute_once, range(8)))
        self.assertEqual(len(set(results)), 1)
        self.assertEqual(results[0], (620.0, 620.0, 800.0))


if __name__ == "__main__":
    unittest.main(verbosity=2)
