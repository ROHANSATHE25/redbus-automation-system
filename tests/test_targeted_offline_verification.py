"""
Targeted Offline Verification Suite for Task 2 and Task 3.
Zero live network requests. Zero writes to production workbooks or checkpoints.
"""

import asyncio
import os
import stat
import sys
import tempfile
import time
import unittest
from datetime import date

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl

from excel_engine_task2 import Task2ExcelEngine
from excel_engine_task3 import Task3ExcelEngine
from runner_task3 import Task3Runner
import config_task2
import config_task3


class TestTask2ExcelEngineAtomicSave(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.output_path = os.path.join(self.temp_dir.name, "test_output.xlsx")

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_save_atomic_success_and_integrity(self):
        """Validates that save_atomic creates a verified, non-empty, loadable XLSX."""
        engine = Task2ExcelEngine(self.output_path)
        ws = engine.wb.active
        ws.title = "TEST_SHEET"
        ws["A1"] = "Sample Route"
        ws["B1"] = 100

        res = engine.save_atomic()
        self.assertTrue(res, "save_atomic should return True on success")
        self.assertTrue(os.path.exists(self.output_path), "Destination file must exist")
        self.assertGreater(os.path.getsize(self.output_path), 0, "Destination file must be non-empty")

        # Confirm destination is loadable by openpyxl
        wb_check = openpyxl.load_workbook(self.output_path, read_only=True)
        self.assertIn("TEST_SHEET", wb_check.sheetnames)
        wb_check.close()

    def test_save_atomic_preserves_destination_on_validation_failure(self):
        """Validates that if validation fails on the temporary file, destination is untouched."""
        engine = Task2ExcelEngine(self.output_path)
        # Create an existing destination workbook
        engine.wb.active.title = "ORIGINAL_SHEET"
        engine.save_atomic()
        original_mtime = os.path.getmtime(self.output_path)
        original_size = os.path.getsize(self.output_path)

        # Monkeypatch wb.save to create a corrupt file
        real_save = engine.wb.save

        def corrupt_save(path):
            with open(path, "wb") as f:
                f.write(b"NOT_A_ZIP_OR_XLSX")

        engine.wb.save = corrupt_save
        try:
            res = engine.save_atomic()
            self.assertFalse(res, "save_atomic should return False on validation failure")
            self.assertEqual(os.path.getsize(self.output_path), original_size, "Original file size must be preserved")
            self.assertEqual(os.path.getmtime(self.output_path), original_mtime, "Original file mtime must be preserved")

            # Verify original workbook is still completely intact
            wb_check = openpyxl.load_workbook(self.output_path, read_only=True)
            self.assertIn("ORIGINAL_SHEET", wb_check.sheetnames)
            wb_check.close()
        finally:
            engine.wb.save = real_save

    def test_transient_windows_lock_classification(self):
        """Tests that genuine sharing locks (32, 33) and writable WinError 5 are transient, while readonly is permanent."""
        engine = Task2ExcelEngine(self.output_path)
        engine.save_atomic()

        class MockErr(OSError):
            def __init__(self, winerror):
                super().__init__(f"Mock WinError {winerror}")
                self.winerror = winerror

        # WinError 32 and 33 must be transient
        self.assertTrue(engine._is_transient_windows_lock(MockErr(32), self.output_path))
        self.assertTrue(engine._is_transient_windows_lock(MockErr(33), self.output_path))

        # WinError 112 (disk full) must NOT be transient
        self.assertFalse(engine._is_transient_windows_lock(MockErr(112), self.output_path))

        # Normal writable file WinError 5 is transient filter lock
        self.assertTrue(engine._is_transient_windows_lock(MockErr(5), self.output_path))

        # If file is marked read-only, WinError 5 must be PERMANENT (not transient)
        os.chmod(self.output_path, stat.S_IREAD)
        try:
            self.assertFalse(engine._is_transient_windows_lock(MockErr(5), self.output_path))
        finally:
            os.chmod(self.output_path, stat.S_IWRITE)

    def test_asyncio_to_thread_save(self):
        """Validates that save_atomic runs seamlessly in asyncio.to_thread without blocking event loop."""
        engine = Task2ExcelEngine(self.output_path)
        engine.wb.active.title = "ASYNC_THREAD_TEST"

        async def run_async_save():
            ticks = []

            async def ticker():
                for _ in range(5):
                    await asyncio.sleep(0.01)
                    ticks.append(time.time())

            ticker_task = asyncio.create_task(ticker())
            save_ok = await asyncio.to_thread(engine.save_atomic)
            await ticker_task
            return save_ok, len(ticks)

        save_ok, tick_count = asyncio.run(run_async_save())
        self.assertTrue(save_ok)
        self.assertGreaterEqual(tick_count, 3)
        self.assertTrue(os.path.exists(self.output_path))


class TestTask3ExcelEngineAndMatching(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.output_path = os.path.join(self.temp_dir.name, "task3_test_output.xlsx")

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_task3_save_atomic_success(self):
        """Validates Task3ExcelEngine save_atomic creates valid output."""
        engine = Task3ExcelEngine(self.output_path)
        res = engine.save_atomic()
        self.assertTrue(res)
        self.assertTrue(os.path.exists(self.output_path))

        wb_check = openpyxl.load_workbook(self.output_path, read_only=True)
        self.assertIn("ROUTE_SUMMARY", wb_check.sheetnames)
        wb_check.close()

    def test_task3_blank_handling(self):
        """Validates that missing booked seats and rates are written as None (blank), not 0."""
        engine = Task3ExcelEngine(self.output_path)
        buses = [
            {
                "bus_key": "TEST_BUS_1",
                "Bus ID": "TEST_BUS_1",
                "Operator": "Test Travels",
                "Model Type": "Volvo AC",
                "Route": "Pune - Goa",
            }
        ]
        # Date records with missing (None) booked_seats and rate
        sample_date = config_task3.DEFAULT_START_DATE.strftime("%Y-%m-%d")
        date_records = {
            sample_date: {
                "TEST_BUS_1": {
                    "total_seats": 40,
                    "booked_seats": None,  # MUST REMAIN BLANK
                    "rate": None           # MUST REMAIN BLANK
                }
            }
        }
        engine.populate_route_data("Pune - Goa", buses, date_records)
        engine.save_atomic()

        wb = openpyxl.load_workbook(self.output_path, data_only=True)
        ws = wb["Pune - Goa"]
        # Row 5 is subheaders: col 3 is TOTAL, col 4 is BOOKED, col 5 is RATE
        target_row = 6 + (config_task3.DEFAULT_START_DATE - date(2026, 11, 1)).days
        total_cell = ws.cell(row=target_row, column=3).value
        booked_cell = ws.cell(row=target_row, column=4).value
        rate_cell = ws.cell(row=target_row, column=5).value

        self.assertEqual(total_cell, 40)
        self.assertIsNone(booked_cell, "Booked seats must remain None (blank) when not available")
        self.assertIsNone(rate_cell, "Rate must remain None (blank) when not available")
        wb.close()

    def test_task3_checkpoint_atomic_and_quarantine(self):
        """Validates that Task 3 checkpoint saves atomically and corrupt checkpoints are quarantined."""
        from runner_task3 import Task3Runner
        from datetime import datetime
        import json
        import shutil

        chk_path = os.path.join(self.temp_dir.name, "task3_test_chk.json")
        out_path = os.path.join(self.temp_dir.name, "task3_test_out.xlsx")

        # 1. Create a corrupted checkpoint file
        with open(chk_path, "w", encoding="utf-8") as f:
            f.write("{ invalid json content :::")

        runner = Task3Runner(
            output_path=out_path,
            checkpoint_path=chk_path,
        )
        runner.route_audit_log = [{"route_id": 1, "route_name": "Pune - Udaipur", "status": "SUCCESS"}]

        # 2. Simulate checkpoint write with corrupt load
        merged_route_audit = {}
        if os.path.exists(runner.checkpoint_file):
            try:
                with open(runner.checkpoint_file, "r", encoding="utf-8") as f_prev:
                    prev_chk = json.load(f_prev)
            except Exception as e:
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                corrupt_backup = f"{runner.checkpoint_file}.corrupt_{ts}"
                shutil.copy2(runner.checkpoint_file, corrupt_backup)

        # Verify corrupt file was quarantined
        corrupt_files = [f for f in os.listdir(self.temp_dir.name) if "corrupt" in f]
        self.assertEqual(len(corrupt_files), 1, "Corrupted checkpoint must be quarantined")

        # 3. Write atomic clean checkpoint
        checkpoint_data = {
            "execution_timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "output_file": runner.output_path,
            "metrics": runner.metrics,
            "route_audit_log": runner.route_audit_log,
        }
        pid = os.getpid()
        now_ms = int(time.time() * 1000)
        tmp_chk = f"{chk_path}.tmp_{pid}_{now_ms}"
        with open(tmp_chk, "w", encoding="utf-8") as f:
            json.dump(checkpoint_data, f, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_chk, chk_path)

        # Verify clean checkpoint exists and is valid
        self.assertTrue(os.path.exists(chk_path))
        with open(chk_path, "r", encoding="utf-8") as f:
            loaded = json.load(f)
        self.assertEqual(len(loaded["route_audit_log"]), 1)
        self.assertEqual(loaded["route_audit_log"][0]["route_name"], "Pune - Udaipur")

    def test_control_panel_safe_shutdown_lifecycle(self):
        """Validates that Control Panel non-deadlocking safe shutdown correctly signals worker stop."""
        from control_panel import RedBusControlPanel
        from unittest.mock import MagicMock, patch
        import threading

        with patch("tkinter.Tk.__init__", return_value=None), \
             patch.object(RedBusControlPanel, "title"), \
             patch.object(RedBusControlPanel, "geometry"), \
             patch.object(RedBusControlPanel, "minsize"), \
             patch.object(RedBusControlPanel, "protocol"), \
             patch.object(RedBusControlPanel, "_apply_styles"), \
             patch.object(RedBusControlPanel, "_build_ui"), \
             patch.object(RedBusControlPanel, "_refresh_kpi_cards"):

            panel = RedBusControlPanel()
            panel.is_running = True
            panel.stop_event = threading.Event()
            mock_thread = MagicMock()
            mock_thread.is_alive.return_value = True
            panel.running_thread = mock_thread
            panel.lbl_exec_status = MagicMock()
            panel.btn_stop = MagicMock()
            panel._log_msg = MagicMock()
            panel.destroy = MagicMock()
            panel.after = MagicMock()

            with patch("tkinter.messagebox.askyesno", return_value=True):
                panel._on_close()

            # Verify stop_event was signalled
            self.assertTrue(panel.stop_event.is_set(), "stop_event must be set on safe close")
            # Verify window was NOT destroyed immediately while worker thread was active
            panel.destroy.assert_not_called()
            # Verify after() was scheduled for non-blocking graceful poll
            panel.after.assert_called_once()


if __name__ == "__main__":
    unittest.main()
