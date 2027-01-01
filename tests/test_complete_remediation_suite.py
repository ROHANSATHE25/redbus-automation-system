"""
Comprehensive Regression & Verification Suite for Complete Production Remediation:
1. Protected Core SHA-256 equality
2. Live website verification (DOM traversal, DOM-to-Excel mapping, ₹1-2 timing diffs, zero fabrication)
3. Production Coverage Ledger integration, RTC/private sectionInvCount pagination, duplicate Bus IDs
4. Future-date service preservation & missing Task 1 reference handling
5. Permanent dynamic date window (01-15 Dec 2026, 16-31 Dec 2026, year-end, leap year 2028, explicit reruns, Day 1..N)
6. CLI argument validation & exit codes
7. Non-blocking 15-minute (900s) acceptance gate policy
8. Controlled SQLite recovery snapshots (WAL backup, gzip, SHA-256 dedup, retention, atomic restore)
9. Checkpoint resume resolved-date metadata & Excel read-back verification
10. Git .gitignore exclusion of DBs, checkpoints, logs, secrets, and generated Excel files
"""

import asyncio
import os
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path
from unittest import mock

import openpyxl

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
REPO_ROOT = os.path.dirname(PROJECT_DIR)
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

import cli
from config import IST_TZ, ROUTES_40, resolve_date_config, resolve_reporting_period, validate_date
from config_task2 import get_required_dates as t2_get_required_dates
from config_task3 import get_task3_dates, get_task3_output_filename, get_task3_visible_collection_dates
from coverage_ledger import (
    LEDGER_COMPLETE_VERIFIED,
    LEDGER_EVIDENCE_MISSING,
    LEDGER_PARTIAL_PAGINATION,
    CoverageLedgerEntry,
    RouteDateCoverageLedger,
    classify_route_date_status,
    detect_duplicate_bus_identities,
    extract_authoritative_inventory_counts,
)
from db_recovery import (
    create_recovery_snapshot,
    list_recovery_snapshots,
    restore_recovery_snapshot,
    verify_recovery_snapshot,
)
from excel_engine_task2 import Task2ExcelEngine
from excel_utils import verify_no_freeze_panes
from pipeline_orchestrator import DEFAULT_PERFORMANCE_TARGET_SEC, evaluate_acceptance_gate
from redbus_store import RedBusDataStore
from run_manifest import RunManifest
from task2_checkpoint_store import Task2CheckpointStore
from validation_pipeline import verify_rate_freeze_manifest
from website_verifier import (
    STATUS_ACCEPTABLE_RATE_DIFFERENCE,
    STATUS_EXACT_WEBSITE_MATCH,
    STATUS_PRICING_MISMATCH,
    STATUS_VERIFICATION_UNAVAILABLE,
    build_dom_evidence_map,
    extract_live_dom_listing_cards,
    verify_task1_workbook_against_website,
    verify_task2_workbook_against_website,
)


class _FakeVirtualizedPage:
    """Simulates a RedBus virtualized SRP DOM that mounts different cards as the page scrolls."""

    def __init__(self):
        self.scroll_step = 0
        self.windows = [
            [
                {"service_id": "1001", "operator": "VRL Travels", "dep_time": "21:00", "raw_fare": "1200", "raw_card_text": "VRL Travels | 21:00 | ₹1200"},
                {"service_id": "1002", "operator": "Zingbus Plus", "dep_time": "21:30", "raw_fare": "580", "raw_card_text": "Zingbus Plus | 21:30 | ₹580"},
            ],
            [
                # Card 1001 unmounted; 1002 still visible; 1003 newly mounted
                {"service_id": "1002", "operator": "Zingbus Plus", "dep_time": "21:30", "raw_fare": "580", "raw_card_text": "Zingbus Plus | 21:30 | ₹580"},
                {"service_id": "1003", "operator": "MSRTC Shivneri", "dep_time": "22:15", "raw_fare": "850", "raw_card_text": "MSRTC Shivneri | 22:15 | ₹850"},
            ],
            [
                # End of list (no new cards)
                {"service_id": "1003", "operator": "MSRTC Shivneri", "dep_time": "22:15", "raw_fare": "850", "raw_card_text": "MSRTC Shivneri | 22:15 | ₹850"},
            ],
        ]

    async def evaluate(self, script, *args):
        if "scrollBy" in script:
            self.scroll_step += 1
            return None
        idx = min(self.scroll_step, len(self.windows) - 1)
        return list(self.windows[idx])

    async def wait_for_timeout(self, ms):
        return None


class TestCompleteRemediationSuite(unittest.TestCase):
    def setUp(self):
        self.tmp_dir = tempfile.mkdtemp(prefix="redbus_rem_suite_")

    def tearDown(self):
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    # 1. Protected Core SHA-256 Equality
    def test_01_protected_core_sha256_strictly_intact(self):
        ok, errs = verify_rate_freeze_manifest(PROJECT_DIR)
        self.assertTrue(ok, f"Protected Core hash mismatch detected: {errs}")
        self.assertEqual(errs, [])

    # 2. Virtualized DOM Traversal & DOM Evidence Mapping
    def test_02_virtualized_dom_traversal_and_evidence_mapping(self):
        page = _FakeVirtualizedPage()
        cards = asyncio.run(
            extract_live_dom_listing_cards(page, scroll_virtual_list=True, max_scroll_steps=10, stall_limit=2, scroll_delay_ms=1)
        )
        self.assertEqual(len(cards), 3, "Virtualized scroll must retain unmounted card 1001 plus newly mounted 1003")
        sids = {c["service_id"] for c in cards}
        self.assertEqual(sids, {"1001", "1002", "1003"})
        self.assertTrue(all(c["source_evidence_ref"] == "LIVE_REDBUS_DOM_LISTING_CARD" for c in cards))

        # Test service_id cross-reference for abbreviated DOM operator name
        listings = [{"service_id": "1002", "Operator": "Zingbus Plus Premium", "Dep Time": "21:30", "Actual Rate": 580.0}]
        ev_t1 = build_dom_evidence_map("PUNE UDAYPUR ", cards, listings=listings, travel_date_iso=None)
        self.assertIn(("pune udaypur", "zingbus plus", "21:30"), ev_t1)
        self.assertIn(("pune udaypur", "zingbus plus premium", "21:30"), ev_t1)
        self.assertEqual(ev_t1[("pune udaypur", "zingbus plus premium", "21:30")]["website_displayed_rate"], 580.0)

        ev_t2 = build_dom_evidence_map("PUNE UDAYPUR ", cards, listings=listings, travel_date_iso="2026-12-11")
        self.assertIn(("pune udaypur", "2026-12-11", "vrl travels", "21:00"), ev_t2)

    # 3. RTC / Private sectionInvCount Pagination & Duplicate Detection
    def test_03_rtc_private_pagination_metadata_and_duplicate_detection(self):
        # Collapsed RTC section: totalCount=58, sectionInvCount={private: 55, rtc: 3}
        inner_rtc = {
            "totalCount": 58,
            "metaData": {"totalCount": 58, "sectionInvCount": {"private": 55, "rtc": 3}},
            "inventories": [{"serviceId": i} for i in range(10)],
        }
        counts = extract_authoritative_inventory_counts(inner_rtc)
        self.assertEqual(counts["reported_total_count"], 58)
        self.assertEqual(counts["private_count"], 55)
        self.assertEqual(counts["rtc_count"], 3)
        self.assertEqual(counts["rtc_collapsed_count"], 3)
        self.assertEqual(counts["authoritative_expected_count"], 55)

        # Duplicate Bus ID detection
        dups = detect_duplicate_bus_identities([
            {"service_id": "9001", "Operator": "Op A", "Dep Time": "20:00"},
            {"service_id": "9001", "Operator": "Op A", "Dep Time": "20:00"},
            {"service_id": "9002", "Operator": "Op B", "Dep Time": "21:00"},
        ])
        self.assertEqual(dups["duplicate_count"], 1)
        self.assertEqual(dups["duplicate_service_ids"], ["9001"])
        self.assertEqual(dups["unique_identities"], 2)

    # 4. Permanent Dynamic Date Window (Dec 1-15, Dec 16-31, Year-End, Leap Year 2028, Explicit Historical Reruns)
    def test_04_dynamic_date_window_rollover_leap_year_and_day_progression(self):
        def _ist(y, m, d):
            return datetime(y, m, d, 11, 0, 0, tzinfo=IST_TZ)

        # Approved current window: 11 Dec 2026 -> 01..15 Dec 2026
        r_dec11 = resolve_date_config(now_override=_ist(2026, 12, 11))
        self.assertEqual(r_dec11.reporting_period_start, date(2026, 12, 1))
        self.assertEqual(r_dec11.reporting_period_end, date(2026, 12, 15))
        self.assertEqual(r_dec11.task1_default_date, date(2026, 12, 11))
        self.assertEqual(r_dec11.task2_active_dates[0], date(2026, 12, 11))
        self.assertEqual(r_dec11.task2_active_dates[-1], date(2026, 12, 15))
        self.assertFalse(r_dec11.task2_window_expired)

        # Automatic rollover after Dec 15 -> 16..31 Dec 2026
        r_dec16 = resolve_date_config(now_override=_ist(2026, 12, 16))
        self.assertEqual(r_dec16.reporting_period_start, date(2026, 12, 16))
        self.assertEqual(r_dec16.reporting_period_end, date(2026, 12, 31))
        self.assertEqual(r_dec16.task1_default_date, date(2026, 12, 16))
        self.assertEqual(len(r_dec16.task2_active_dates), 16)
        self.assertFalse(r_dec16.task2_window_expired)

        # Year-end rollover -> 01..15 Jan 2027
        r_jan1 = resolve_date_config(now_override=_ist(2027, 1, 1))
        self.assertEqual(r_jan1.reporting_period_start, date(2027, 1, 1))
        self.assertEqual(r_jan1.reporting_period_end, date(2027, 1, 15))
        self.assertEqual(get_task3_output_filename(r_jan1.reporting_period_start, r_jan1.reporting_period_end), "TASK3_01_TO_15_JAN_2027.xlsx")

        # Non-leap Feb 2027 vs Leap Feb 2028
        self.assertEqual(resolve_reporting_period(date(2027, 2, 20)), (date(2027, 2, 16), date(2027, 2, 28)))
        self.assertEqual(resolve_reporting_period(date(2028, 2, 20)), (date(2028, 2, 16), date(2028, 2, 29)))

        # Day 1 -> Day 2 -> Day 3 historical comparison progression for 16-31 Dec 2026
        self.assertEqual(
            get_task3_visible_collection_dates(date(2026, 12, 16), date(2026, 12, 31), current_ist_date=date(2026, 12, 16)),
            [date(2026, 12, 16)],
        )
        self.assertEqual(
            get_task3_visible_collection_dates(date(2026, 12, 16), date(2026, 12, 31), current_ist_date=date(2026, 12, 18)),
            [date(2026, 12, 16), date(2026, 12, 17), date(2026, 12, 18)],
        )

        # Explicitly supplied historical rerun dates are preserved (never silently overridden)
        hist_dates = t2_get_required_dates(date(2026, 11, 17), date(2026, 11, 20))
        self.assertEqual(hist_dates, [date(2026, 11, 17), date(2026, 11, 18), date(2026, 11, 19), date(2026, 11, 20)])
        self.assertEqual(validate_date(date(2026, 11, 17)), date(2026, 11, 17))
        self.assertEqual(len(get_task3_dates(date(2026, 12, 16), date(2026, 12, 31))), 16)

    # 5. Non-Blocking 15-Minute Performance Policy
    def test_05_non_blocking_15_minute_acceptance_gate(self):
        self.assertEqual(DEFAULT_PERFORMANCE_TARGET_SEC, 900.0)
        self.assertEqual(evaluate_acceptance_gate(True, True, 450.0, "full_fresh"), "FULL_SUCCESS")
        self.assertEqual(evaluate_acceptance_gate(True, True, 900.0, "full_fresh"), "FULL_SUCCESS")
        # Exceeding 15 minutes (900s) emits non-blocking warning — does NOT fail valid complete data
        self.assertEqual(evaluate_acceptance_gate(True, True, 1200.5, "full_fresh"), "FULL_SUCCESS_PERFORMANCE_WARNING")
        # Data quality gates remain mandatory hard blocks
        self.assertEqual(evaluate_acceptance_gate(True, False, 100.0, "full_fresh"), "DATA_INCOMPLETE")
        self.assertEqual(evaluate_acceptance_gate(False, True, 100.0, "full_fresh"), "RATE_REGRESSION")

    # 6. CLI Argument Validation & Exit Codes
    def test_06_cli_argument_validation_and_exit_codes(self):
        self.assertEqual(cli.main(["--workers", "0"]), 2)
        self.assertEqual(cli.main(["--routes", "99"]), 2)
        self.assertEqual(cli.main(["--routes", "abc"]), 2)
        self.assertEqual(cli.main(["--task1", "--date", "not-a-date"]), 2)
        self.assertEqual(cli.main(["--task2", "--start-date", "2026-12-20", "--end-date", "2026-12-10"]), 2)

        # Verify non-zero exit when runner reports success=False, zero when success=True
        with mock.patch.object(cli, "Task1Runner") as mock_t1:
            inst = mock_t1.return_value
            async def _fail():
                return {"success": False}
            inst.run.side_effect = _fail
            self.assertEqual(cli.main(["--task1", "--date", "2026-12-11"]), 1)

            async def _ok():
                return {"success": True}
            inst.run.side_effect = _ok
            self.assertEqual(cli.main(["--task1", "--date", "2026-12-11"]), 0)

    # 7. Controlled SQLite Recovery Snapshot (WAL, gzip, SHA-256 dedup, retention, atomic restore)
    def test_07_controlled_sqlite_recovery_snapshot_dedup_and_restore(self):
        db_path = os.path.join(self.tmp_dir, "master.db")
        rec_dir = os.path.join(self.tmp_dir, "external_recovery")
        store = RedBusDataStore(db_path)
        store.seed_routes(ROUTES_40)

        s1 = create_recovery_snapshot(db_path, reason="pre_migration", recovery_dir=rec_dir, retention_count=2)
        self.assertTrue(s1["ok"])
        self.assertFalse(s1["deduplicated"])
        self.assertEqual(s1["integrity"], "ok")
        self.assertTrue(s1["snapshot_path"].endswith(".sqlite.gz"))

        # Identical DB state MUST deduplicate (zero duplicate backup files)
        s2 = create_recovery_snapshot(db_path, reason="second_check", recovery_dir=rec_dir, retention_count=2)
        self.assertTrue(s2["ok"])
        self.assertTrue(s2["deduplicated"])
        self.assertEqual(s2["snapshot_path"], s1["snapshot_path"])

        # Verify compressed snapshot integrity
        ver = verify_recovery_snapshot(s1["snapshot_path"], expected_sha256=s1["content_sha256"])
        self.assertTrue(ver["ok"])
        self.assertEqual(ver["integrity"], "ok")

        # Restore into a fresh path and confirm all 40 routes survived intact
        restored_db = os.path.join(self.tmp_dir, "restored.db")
        res_r = restore_recovery_snapshot(s1["snapshot_path"], restored_db)
        self.assertTrue(res_r["ok"])
        conn = sqlite3.connect(restored_db)
        try:
            cnt = conn.execute("SELECT COUNT(*) FROM routes").fetchone()[0]
            self.assertEqual(cnt, 40)
        finally:
            conn.close()

        listing = list_recovery_snapshots(rec_dir)
        self.assertEqual(len(listing["snapshots"]), 1)

    # 8. Dynamic Future-Period Excel Read-Back & Checkpoint Resume Metadata
    def test_08_dynamic_future_period_excel_readback_and_resume_metadata(self):
        wb_path = os.path.join(self.tmp_dir, "future_16_31_dec.xlsx")
        t2 = Task2ExcelEngine(wb_path, start_date=date(2026, 12, 16), end_date=date(2026, 12, 31))
        route = ROUTES_40[0]
        stats = t2.update_route_date_data(
            route,
            [{"Operator": "Future Express", "Dep Time": "20:00", "Dep Point": "Swargate", "serviceId": "fut_1", "Booked Seats": 8, "Actual Rate": 1450.0}],
            date(2026, 12, 20),
        )
        self.assertEqual(stats["buses_written"], 1)
        t2.wb.save(wb_path)

        # Read-back from disk + freeze pane verification + live website verification read-back
        wb_disk = openpyxl.load_workbook(wb_path, data_only=False)
        no_fp, offenders = verify_no_freeze_panes(wb_disk)
        self.assertTrue(no_fp, f"Freeze panes found: {offenders}")
        wb_disk.close()

        ev_map = {
            ("pune udaypur", "2026-12-20", "future express", "20:00"): {
                "website_displayed_rate": 1449.0,  # ₹1.00 minor timing diff
                "website_booked_seats": 8,
                "source_evidence_ref": "LIVE_REDBUS_DOM_LISTING_CARD",
                "website_verification_timestamp": "2026-12-20 10:00:00",
            }
        }
        wv = verify_task2_workbook_against_website(wb_path, [date(2026, 12, 20)], ev_map)
        self.assertEqual(wv["acceptable_rate_differences"], 1)
        self.assertEqual(wv["minor_timing_diffs_1_to_2_inr"], 1)
        self.assertEqual(wv["pricing_mismatches"], 0)

        # Checkpoint & manifest resolved-date persistence
        cp_db = os.path.join(self.tmp_dir, "cp2.db")
        cp_store = Task2CheckpointStore(cp_db)
        meta_payload = {"collection_date": "2026-12-16", "task2_start_date": "2026-12-16", "task2_end_date": "2026-12-31"}
        cp_store.set_meta("resolved_dates", meta_payload)
        self.assertEqual(cp_store.get_meta("resolved_dates"), meta_payload)

        man = RunManifest(os.path.join(self.tmp_dir, "run_manifest.json"))
        man.set_resolved_dates(meta_payload)
        loaded_man = RunManifest.load(man.manifest_path)
        self.assertEqual(loaded_man["resolved_dates"], meta_payload)

    # 9. Git .gitignore Secret & Database Exclusion Verification
    def test_09_gitignore_excludes_databases_secrets_and_generated_excels(self):
        gi = Path(REPO_ROOT) / ".gitignore"
        self.assertTrue(gi.is_file(), ".gitignore must exist at repository root")
        for ignored_path in (
            "RedBus_Automation/redbus_master_store.db",
            "RedBus_Automation/task2_checkpoint_20261210_to_20261215_c20261210.db",
            "RedBus_Automation/task1_rate_validation.log",
            "RedBus_Automation/.env",
            "RedBus_Automation/Master_Bus_Route_Analysis.xlsx",
            "Audit_Reports/RATE_VALIDATION_REPORT.xlsx",
        ):
            r = subprocess.run(
                ["git", "check-ignore", "-q", ignored_path],
                cwd=REPO_ROOT,
                capture_output=True,
            )
            self.assertEqual(r.returncode, 0, f"Expected .gitignore to ignore: {ignored_path}")

        # Permanent template NEW ROUTE.xlsx and core Python files MUST NOT be ignored
        for tracked_path in (
            "RedBus_Automation/NEW ROUTE.xlsx",
            "RedBus_Automation/rate_calculator.py",
            "RedBus_Automation/cli.py",
        ):
            r = subprocess.run(
                ["git", "check-ignore", "-q", tracked_path],
                cwd=REPO_ROOT,
                capture_output=True,
            )
            self.assertNotEqual(r.returncode, 0, f"Expected .gitignore NOT to ignore: {tracked_path}")

    # 10. Production Future-Date Operator Preservation & Missing Reference Handling
    def test_10_future_date_operator_preserved_even_with_missing_or_partial_task1_reference(self):
        from crawler_task2 import Task2RedBusCrawler
        import urllib.parse

        crawler = Task2RedBusCrawler(headless=True)
        crawler._current_route_id = 1
        crawler._from_city_id = 130
        crawler._to_city_id = 738
        crawler._parsed_api_url = urllib.parse.urlparse("https://www.redbus.in/rpw/api/searchResults?fromCity=130&toCity=738")
        crawler._api_qs = {"fromCity": ["130"], "toCity": ["738"]}
        crawler._base_post_body = {"doj": "12-Dec-2026"}

        sample_invs = [
            {
                "operatorId": 10, "routeId": 501, "serviceId": 501,
                "travelsName": "Existing Op", "busType": "AC Sleeper",
                "departureTime": "2026-12-12 20:00:00", "arrivalTime": "2026-12-13 06:00:00",
                "doj": "2026-12-12", "fareList": [1200.0],
            },
            {
                "operatorId": 20, "routeId": 502, "serviceId": 502,
                "travelsName": "Brand New Future Op", "busType": "Volvo 9600",
                "departureTime": "2026-12-12 21:30:00", "arrivalTime": "2026-12-13 07:30:00",
                "doj": "2026-12-12", "fareList": [1450.0],
            },
        ]

        class _FakePage:
            async def evaluate(self, js, params):
                return {
                    "ok": True,
                    "status": 200,
                    "data": {"data": {"totalCount": 2, "metaData": {"doj": "2026-12-12", "totalCount": 2}, "inventories": sample_invs}},
                }

        crawler.page = _FakePage()

        async def _fake_sl(valid_items, date_iso):
            return {
                it["routeId"]: {
                    "DateOfJourney": date_iso,
                    "seatlist": [
                        {"Id": "L1", "IsAvailable": False, "fares": {"DP": 1200, "OP": 1500}},
                        {"Id": "L2", "IsAvailable": True, "fares": {"DP": 1200, "OP": 1500}},
                    ],
                }
                for it in valid_items
            }, {}

        crawler._fetch_seat_layouts_with_retry = _fake_sl

        # Case A: Missing Task 1 reference (empty target_keys / target_operators sets) -> BOTH buses preserved!
        res_empty = asyncio.run(
            crawler.fetch_route_date(ROUTES_40[0], date(2026, 12, 12), target_keys=set(), target_operators=set())
        )
        ops_empty = {b["Operator"] for b in res_empty["listings"]}
        self.assertEqual(ops_empty, {"Existing Op", "Brand New Future Op"})

        # Case B: Partial Task 1 reference (only Existing Op known) -> Brand New Future Op STILL preserved!
        res_partial = asyncio.run(
            crawler.fetch_route_date(
                ROUTES_40[0],
                date(2026, 12, 12),
                target_keys={("existingop", "20:00")},
                target_operators={"existingop"},
            )
        )
        ops_partial = {b["Operator"] for b in res_partial["listings"]}
        self.assertEqual(ops_partial, {"Existing Op", "Brand New Future Op"})
        self.assertEqual(res_partial["verified_seat_layouts"], 2)

    # 11. Same-Minute Multi-Bus DOM Evidence Disambiguation (Real Production Edge Case)
    def test_11_same_minute_multi_bus_dom_disambiguation_by_dep_point(self):
        dom_cards = [
            {
                "service_id": "801", "operator": "BSR Tours And Travels", "dep_time": "20:00",
                "website_displayed_rate": 1420.0, "source_evidence_ref": "LIVE_REDBUS_DOM_LISTING_CARD",
            },
            {
                "service_id": "802", "operator": "BSR Tours And Travels", "dep_time": "20:00",
                "website_displayed_rate": 1289.0, "source_evidence_ref": "LIVE_REDBUS_DOM_LISTING_CARD",
            },
        ]
        listings = [
            {"service_id": "801", "Operator": "BSR Tours And Travels", "Dep Time": "20:00", "Dep Point": "Viman Nagar"},
            {"service_id": "802", "Operator": "BSR Tours And Travels", "Dep Time": "20:00", "Dep Point": "Hadapsar"},
        ]
        ev_map = build_dom_evidence_map("PUNE HYDRABAD ", dom_cards, listings=listings, travel_date_iso=None)
        # Disambiguated dep_point keys MUST both exist with their distinct fares
        self.assertEqual(ev_map[("pune hydrabad", "bsr tours and travels", "20:00", "viman nagar")]["website_displayed_rate"], 1420.0)
        self.assertEqual(ev_map[("pune hydrabad", "bsr tours and travels", "20:00", "hadapsar")]["website_displayed_rate"], 1289.0)
        # Ambiguous coarse 3-tuple key MUST NOT exist so Bus A never collides with Bus B
        self.assertNotIn(("pune hydrabad", "bsr tours and travels", "20:00"), ev_map)


if __name__ == "__main__":
    unittest.main(verbosity=2)
