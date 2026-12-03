"""
Targeted Offline Test Suite for Task 2 Browser Lifecycle, Disconnect Detection, and Safe Recovery.
Zero live network requests. Zero writes to production workbooks or checkpoints.
"""

import asyncio
import os
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import AsyncMock, MagicMock, patch

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from crawler_task2 import Task2RedBusCrawler, _is_connection_error
from runner_task2 import Task2Runner


class TestBrowserDisconnectAndLifecycle(unittest.IsolatedAsyncioTestCase):
    def test_connection_error_classifier(self):
        """Validates that _is_connection_error detects Playwright driver disconnect messages."""
        self.assertTrue(_is_connection_error(Exception("Page.evaluate: Connection closed while reading from the driver")))
        self.assertTrue(_is_connection_error(Exception("Target page, context or browser has been closed")))
        self.assertTrue(_is_connection_error(Exception("protocol error (net::err_connection_reset)")))
        self.assertTrue(_is_connection_error(Exception("Channel closed")))
        self.assertFalse(_is_connection_error(Exception("HTTP 404 Not Found")))
        self.assertFalse(_is_connection_error(ValueError("Invalid date format")))

    def test_crawler_is_healthy_detection(self):
        """Validates is_healthy detects uninitialized, disconnected, or closed browser resources."""
        crawler = Task2RedBusCrawler()
        # Uninitialized crawler must be unhealthy
        self.assertFalse(crawler.is_healthy())

        # Mock healthy browser
        crawler.playwright = MagicMock()
        mock_browser = MagicMock()
        mock_browser.is_connected.return_value = True
        crawler.browser = mock_browser

        mock_context = MagicMock()
        crawler.context = mock_context

        mock_page = MagicMock()
        mock_page.is_closed.return_value = False
        crawler.page = mock_page

        self.assertTrue(crawler.is_healthy(), "Fully initialized live browser should be healthy")

        # Disconnected browser
        mock_browser.is_connected.return_value = False
        self.assertFalse(crawler.is_healthy(), "Disconnected browser must be detected as unhealthy")
        mock_browser.is_connected.return_value = True

        # Closed page
        mock_page.is_closed.return_value = True
        self.assertFalse(crawler.is_healthy(), "Closed page must be detected as unhealthy")

    async def test_ensure_healthy_session_recreates_browser(self):
        """Validates that ensure_healthy_session closes dead handles and spawns a fresh session."""
        crawler = Task2RedBusCrawler()
        crawler.close = AsyncMock()
        crawler.start = AsyncMock()

        # Simulate currently unhealthy
        with patch.object(crawler, "is_healthy", side_effect=[False, True]):
            ok = await crawler.ensure_healthy_session()
            self.assertTrue(ok)
            crawler.close.assert_awaited_once()
            crawler.start.assert_awaited_once()

    async def test_evaluate_recovery_on_connection_closed(self):
        """Simulates Page.evaluate throwing Connection Closed and verifies auto-recovery retry."""
        crawler = Task2RedBusCrawler()
        crawler.playwright = MagicMock()
        crawler.browser = MagicMock()
        crawler.browser.is_connected.return_value = True
        crawler.context = MagicMock()
        mock_page = MagicMock()
        crawler.page = mock_page

        crawler.close = AsyncMock()
        crawler.start = AsyncMock()
        crawler.ensure_healthy_session = AsyncMock(return_value=True)

        items = [{"opId": 100, "routeId": 500}]

        # First evaluate throws Connection Closed, second call succeeds
        mock_page.evaluate = AsyncMock(side_effect=[
            Exception("Page.evaluate: Connection closed while reading from the driver"),
            [{"routeId": 500, "status": 200, "data": {"services": [{"seatlist": [1, 2]}]}}]
        ])

        res = await crawler._evaluate_sl_batch(items, "2026-11-01")
        self.assertEqual(len(res), 1)
        self.assertEqual(res[0]["routeId"], 500)
        crawler.close.assert_awaited_once()
        crawler.ensure_healthy_session.assert_awaited_once()

    async def test_prepare_route_resets_batch_pause(self):
        """Validates that prepare_route resets accumulated extra_batch_pause_sec and consecutive clean counters."""
        crawler = Task2RedBusCrawler()
        crawler.is_healthy = MagicMock(return_value=True)
        crawler.page = MagicMock()
        crawler.page.goto = AsyncMock()
        crawler.page.wait_for_load_state = AsyncMock()
        crawler.page.wait_for_timeout = AsyncMock()

        # Simulate dirty backoff state carried over from previous route
        crawler.extra_batch_pause_sec = 1.5
        crawler.consecutive_clean_batches = 3

        route_info = {
            "id": 1,
            "slug": "pune-to-udaipur",
            "from_city": "Pune",
            "to_city": "Udaipur",
        }
        await crawler.prepare_route(route_info, date(2026, 11, 17))

        self.assertEqual(crawler.extra_batch_pause_sec, 0.0)
        self.assertEqual(crawler.consecutive_clean_batches, 0)


class TestCheckpointResumeLogic(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.temp_path = Path(self.temp_dir.name)
        self.sandbox_output = self.temp_path / "sandbox_t2_output.xlsx"
        self.sandbox_checkpoint = self.temp_path / "sandbox_checkpoint.json"
        self.runner = None

    def tearDown(self):
        if self.runner and hasattr(self.runner, "excel_engine") and self.runner.excel_engine:
            if hasattr(self.runner.excel_engine, "wb") and self.runner.excel_engine.wb:
                try:
                    self.runner.excel_engine.wb.close()
                except Exception:
                    pass
        self.temp_dir.cleanup()

    def test_checkpoint_rerun_filtering(self):
        """Validates that _should_rerun_combo strictly skips completed combinations and targets pending ones."""
        with patch.object(Task2Runner, "_load_checkpoint", return_value={"completed_keys": [], "audit_records": []}):
            self.runner = Task2Runner(
                output_desktop_file=str(self.sandbox_output),
                start_date=date(2026, 11, 17),
                end_date=date(2026, 11, 30),
                batch_save_interval=5,
            )
        runner = self.runner
        runner.checkpoint_file = str(self.sandbox_checkpoint)

        # Output isolation verification: ensure all test targets remain strictly inside sandbox
        self.assertEqual(Path(runner.desktop_output).resolve(), self.sandbox_output.resolve())
        self.assertEqual(Path(runner.checkpoint_file).resolve(), self.sandbox_checkpoint.resolve())
        self.assertTrue(str(runner.desktop_output).startswith(str(self.temp_path)))
        self.assertTrue(str(runner.checkpoint_file).startswith(str(self.temp_path)))

        completed_set = {"1_2026-11-17", "1_2026-11-18", "2_2026-11-17"}
        route_1 = {"id": 1, "display_route": "Pune - Udaipur"}
        route_2 = {"id": 2, "display_route": "Pune - Indore"}

        # Completed combo must NOT rerun
        self.assertFalse(runner._should_rerun_combo(route_1, date(2026, 11, 17), completed_set))
        self.assertFalse(runner._should_rerun_combo(route_1, date(2026, 11, 18), completed_set))

        # Unreached date must rerun
        self.assertTrue(runner._should_rerun_combo(route_1, date(2026, 11, 19), completed_set))

        # Failed status in route_date_status must rerun even if accidentally in completed_set
        runner.route_date_status["2_2026-11-17"] = "FAILED"
        self.assertTrue(runner._should_rerun_combo(route_2, date(2026, 11, 17), completed_set))

    def test_reference_completeness_and_bounded_retries(self):
        """Validates reference completeness status handling and bounded 3-attempt retry ceiling."""
        with patch.object(Task2Runner, "_load_checkpoint", return_value={"completed_keys": [], "audit_records": []}):
            self.runner = Task2Runner(
                output_desktop_file=str(self.sandbox_output),
                start_date=date(2026, 11, 17),
                end_date=date(2026, 11, 30),
                batch_save_interval=5,
            )
        runner = self.runner
        runner.checkpoint_file = str(self.sandbox_checkpoint)
        completed_set = set()
        route = {"id": 10, "display_route": "Mumbai - Goa"}
        d = date(2026, 11, 17)
        combo_key = "10_2026-11-17"

        # 1. SUCCESS_REFERENCE_COMPLETE_WITH_EXTRA_INVENTORY_DISCREPANCY should NOT rerun
        runner.route_date_status[combo_key] = "SUCCESS_REFERENCE_COMPLETE_WITH_EXTRA_INVENTORY_DISCREPANCY"
        self.assertFalse(runner._should_rerun_combo(route, d, completed_set))

        # 2. Transient failures should rerun when attempts < 3
        runner.route_date_status[combo_key] = "INCOMPLETE_PAGINATION"
        runner.retry_metadata[combo_key] = {"attempts": 1}
        runner.checkpoint_data["retry_metadata"] = runner.retry_metadata
        self.assertTrue(runner._should_rerun_combo(route, d, completed_set))

        # 3. Once attempts reach 3, it must NOT rerun (bounded retry)
        runner.retry_metadata[combo_key]["attempts"] = 3
        self.assertFalse(runner._should_rerun_combo(route, d, completed_set))

        # 4. PERSISTENT_UPSTREAM_FAILURE must NOT rerun
        runner.route_date_status[combo_key] = "PERSISTENT_UPSTREAM_FAILURE"
        self.assertFalse(runner._should_rerun_combo(route, d, completed_set))


if __name__ == "__main__":
    unittest.main()

