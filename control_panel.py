import time
"""
RedBus Automation Control Panel — Master Controller GUI.
Windows-compatible Tkinter native Control Panel integrated with Task 1, Task 2,
Excel engine, checkpoints, backups, and live execution.
"""

import os
import sys
import json
import asyncio
import threading
import subprocess
from paths import PROJECT_DIR, DESKTOP_DIR, MASTER_WORKBOOK, BACKUP_DIR, get_final_workbook_path
from datetime import date, datetime, timedelta
from typing import Dict, Any, Optional, List

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext

# Ensure project directory is in python path
PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

from config import (
    ROUTES_40,
    START_DATE,
    END_DATE,
    resolve_date_config,
)
from runner_task1 import Task1Runner, TASK1_MIN_DATE, TASK1_MAX_DATE, TASK1_DEFAULT_DATE
from runner_task2 import Task2Runner, TASK2_DEFAULT_START, TASK2_HARD_END_DATE
from config_task3 import (
    TASK3_HARD_END_DATE,
    DEFAULT_START_DATE as TASK3_DEFAULT_START,
    get_task3_output_filename,
    validate_task3_date,
)
import cli

CONFIG_FILE = os.path.join(PROJECT_DIR, "control_panel_config.json")


def resolve_workbook_path(configured_path: Optional[str]) -> str:
    """Portably resolves the master workbook path.

    1. If configured_path is empty/None, returns str(MASTER_WORKBOOK).
    2. If configured_path is an absolute path and exists on disk, returns it (preserves explicit valid configuration).
    3. If configured_path is a relative path:
       - Returns os.path.join(PROJECT_DIR, configured_path) so it resolves relative to project directory.
    4. If an absolute path does not exist on disk:
       - If its filename exists in PROJECT_DIR (e.g. Master_Bus_Route_Analysis.xlsx cloned from another user/machine),
         resolves to that local project file.
       - Otherwise returns raw_path unchanged so callers can report a clear "File Not Found" error without unintended redirection.
    """
    if not configured_path or not str(configured_path).strip():
        return str(MASTER_WORKBOOK)

    raw_path = str(configured_path).strip()
    if os.path.isabs(raw_path):
        if os.path.exists(raw_path):
            return raw_path
        # Non-existent absolute path: if same filename exists in PROJECT_DIR (e.g. cloned config), use local project file
        local_candidate = os.path.join(str(PROJECT_DIR), os.path.basename(raw_path))
        if os.path.exists(local_candidate):
            return local_candidate
        # Otherwise return raw_path unchanged to allow explicit 'File Not Found' warning
        return raw_path
    else:
        return os.path.join(str(PROJECT_DIR), raw_path)


def load_panel_config() -> Dict[str, Any]:
    res = resolve_date_config()
    default_t1 = res.task1_default_date.strftime("%Y-%m-%d")
    default_t2_start = (
        res.task2_effective_start_date.strftime("%Y-%m-%d")
        if res.task2_effective_start_date
        else ""
    )
    default_t3_start = res.reporting_period_start.strftime("%Y-%m-%d")
    defaults = {
        "selected_task": "TASK1",
        "task1_date": default_t1,
        "task2_start_date": default_t2_start,
        "task2_end_date": res.task2_end_date.strftime("%Y-%m-%d"),
        "task3_start_date": default_t3_start,
        "task3_end_date": res.task3_end_date.strftime("%Y-%m-%d"),
        "headless": True,
        "master_workbook": str(MASTER_WORKBOOK),
        "selected_route_ids": [r["id"] for r in ROUTES_40],
    }
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                defaults.update(saved)
        except Exception:
            pass
    defaults["master_workbook"] = resolve_workbook_path(defaults.get("master_workbook"))
    defaults["task2_end_date"] = res.task2_end_date.strftime("%Y-%m-%d")
    defaults["task3_end_date"] = res.task3_end_date.strftime("%Y-%m-%d")

    # Clamp Task 1 date to active December window
    t1_avail_strs = [d.strftime("%Y-%m-%d") for d in res.task1_available_dates]
    if defaults.get("task1_date") not in t1_avail_strs:
        defaults["task1_date"] = default_t1

    # Clamp Task 2 start date to active December window (or empty if expired)
    t2_avail_strs = [d.strftime("%Y-%m-%d") for d in res.task2_active_dates]
    if res.task2_window_expired:
        defaults["task2_start_date"] = ""
    elif defaults.get("task2_start_date") not in t2_avail_strs:
        defaults["task2_start_date"] = default_t2_start

    # Align Task 3 start date with resolved reporting period start (preserves 01-Dec-2026 during 01-15 Dec,
    # automatically rolls to 16-Dec-2026 and future half-months thereafter)
    defaults["task3_start_date"] = res.reporting_period_start.strftime("%Y-%m-%d")

    return defaults


def save_panel_config(cfg: Dict[str, Any]):
    try:
        cfg_to_save = dict(cfg)
        wb_path = cfg_to_save.get("master_workbook")
        if wb_path:
            try:
                wb_resolved = os.path.abspath(wb_path)
                proj_resolved = os.path.abspath(str(PROJECT_DIR))
                if os.path.dirname(wb_resolved) == proj_resolved:
                    cfg_to_save["master_workbook"] = os.path.basename(wb_resolved)
            except Exception:
                pass
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg_to_save, f, indent=2)
    except Exception as e:
        print(f"[Warning] Could not save panel config: {e}")


class RedBusControlPanel(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("RedBus Automation Control Panel — Master Controller")
        self.geometry("1100x800")
        self.minsize(950, 700)

        self.config_data = load_panel_config()
        self.running_thread: Optional[threading.Thread] = None
        self.stop_event = threading.Event()
        self.is_running = False

        self._apply_styles()
        self._build_ui()
        self._on_task_changed()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _apply_styles(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass

        # Color palette
        self.bg_main = "#F8FAFC"
        self.bg_card = "#FFFFFF"
        self.accent_blue = "#1E3A8A"
        self.accent_green = "#16A34A"
        self.accent_red = "#DC2626"
        self.text_dark = "#0F172A"

        self.configure(bg=self.bg_main)
        style.configure("TFrame", background=self.bg_main)
        style.configure("Card.TFrame", background=self.bg_card, relief="ridge", borderwidth=1)
        style.configure("TLabel", background=self.bg_main, foreground=self.text_dark, font=("Segoe UI", 10))
        style.configure("Card.TLabel", background=self.bg_card, foreground=self.text_dark, font=("Segoe UI", 10))
        style.configure("Title.TLabel", background=self.bg_main, foreground=self.accent_blue, font=("Segoe UI", 16, "bold"))
        style.configure("Subtitle.TLabel", background=self.bg_main, foreground="#475569", font=("Segoe UI", 10))
        style.configure("KpiNum.TLabel", background=self.bg_card, foreground=self.accent_blue, font=("Segoe UI", 18, "bold"))
        style.configure("KpiText.TLabel", background=self.bg_card, foreground="#64748B", font=("Segoe UI", 9))
        
        style.configure("Run.TButton", font=("Segoe UI", 11, "bold"), foreground="white", background=self.accent_green)
        style.map("Run.TButton", background=[("active", "#15803D"), ("disabled", "#94A3B8")])
        
        style.configure("Stop.TButton", font=("Segoe UI", 10, "bold"), foreground="white", background=self.accent_red)
        style.map("Stop.TButton", background=[("active", "#B91C1C"), ("disabled", "#94A3B8")])

    def _build_ui(self):
        # Top Header
        hdr_frame = ttk.Frame(self, padding=(15, 10))
        hdr_frame.pack(fill=tk.X)
        ttk.Label(hdr_frame, text="REDBUS AUTOMATION MASTER CONTROL PANEL", style="Title.TLabel").pack(anchor=tk.W)
        ttk.Label(
            hdr_frame,
            text="Autonomous Multi-Route Pipeline | Task 1: Bus Listing | Task 2: Booking Seats & Rates",
            style="Subtitle.TLabel",
        ).pack(anchor=tk.W)

        # Notebook tabs
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        # Tab 1: Home Dashboard
        self.tab_dashboard = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_dashboard, text="  🏠 Home Dashboard  ")
        self._build_dashboard_tab()

        # Tab 2: Task 1 — Bus Listing
        self.tab_task1 = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_task1, text="  📋 Task 1 (Bus Listing)  ")
        self._build_task1_tab()

        # Tab 3: Task 2 — Booking & Rates
        self.tab_task2 = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_task2, text="  🎟️ Task 2 (Booking & Rates)  ")
        self._build_task2_tab()

        # Tab 4: Task 3 — Route Analysis
        self.tab_task3 = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_task3, text="  📈 Task 3 (Route Analysis)  ")
        self._build_task3_tab()

        # Tab 5: Execution Logs & Status
        self.tab_logs = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_logs, text="  📊 Reports & Tests  ")
        self._build_logs_tab()

        # Tab 6: Settings & Paths
        self.tab_settings = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_settings, text="  ⚙️ Settings & Paths  ")
        self._build_settings_tab()

        # Tab 7: Isolated Data Integrity Audit Module (Phase I)
        try:
            from audit_panel_tab import DataIntegrityTab
            self.tab_integrity = DataIntegrityTab(
                self.notebook,
                project_dir=os.path.dirname(os.path.abspath(__file__)),
                log_callback=self._log_msg,
            )
            self.notebook.add(self.tab_integrity, text="  🛡️ Data Integrity Audit  ")
        except Exception as _audit_tab_exc:
            print(f"[ControlPanel Warning] Data Integrity tab unavailable: {_audit_tab_exc}")

    def _build_dashboard_tab(self):
        # Controls Frame (Task Selection & Date Selectors)
        ctrl_card = ttk.Frame(self.tab_dashboard, style="Card.TFrame", padding=15)
        ctrl_card.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(ctrl_card, text="Automation Pipeline Configuration", font=("Segoe UI", 11, "bold"), background=self.bg_card).pack(anchor=tk.W, pady=(0, 10))

        # Row 1: Task Selection
        task_row = ttk.Frame(ctrl_card, style="Card.TFrame")
        task_row.pack(fill=tk.X, pady=5)
        ttk.Label(task_row, text="Active Task:", font=("Segoe UI", 10, "bold"), background=self.bg_card, width=15).pack(side=tk.LEFT)
        
        self.task_var = tk.StringVar(value=self.config_data.get("selected_task", "TASK1"))
        r1 = ttk.Radiobutton(task_row, text="Task 1 — Bus Listing (Single Travel Date)", variable=self.task_var, value="TASK1", command=self._on_task_changed)
        r2 = ttk.Radiobutton(task_row, text=f"Task 2 — Booking & Rates (Multi-Date to {TASK2_HARD_END_DATE.strftime('%d-%b')})", variable=self.task_var, value="TASK2", command=self._on_task_changed)
        r3 = ttk.Radiobutton(task_row, text="Task 3 — Route Analysis (Combined Horizontal)", variable=self.task_var, value="TASK3", command=self._on_task_changed)
        r_all = ttk.Radiobutton(task_row, text="Run All 3 Tasks (T1 -> T2 -> T3)", variable=self.task_var, value="ALL", command=self._on_task_changed)
        r1.pack(side=tk.LEFT, padx=5)
        r2.pack(side=tk.LEFT, padx=5)
        r3.pack(side=tk.LEFT, padx=5)
        r_all.pack(side=tk.LEFT, padx=5)

        # Row 2: Date Selector
        self.date_row = ttk.Frame(ctrl_card, style="Card.TFrame")
        self.date_row.pack(fill=tk.X, pady=8)

        # Task 1 Date Controls (dynamic IST December 2026 window)
        res = resolve_date_config()
        self._last_resolved_collection_date = res.collection_date
        self.lbl_t1_date = ttk.Label(self.date_row, text="Travel Date:", font=("Segoe UI", 10, "bold"), background=self.bg_card, width=15)
        t1_dates = [d.strftime("%Y-%m-%d") for d in res.task1_available_dates]
        self.cbo_t1_date = ttk.Combobox(self.date_row, values=t1_dates, state="readonly", width=14, font=("Segoe UI", 10))
        saved_t1 = self.config_data.get("task1_date", res.task1_default_date.strftime("%Y-%m-%d"))
        self.cbo_t1_date.set(saved_t1 if saved_t1 in t1_dates else (t1_dates[0] if t1_dates else res.task1_default_date.strftime("%Y-%m-%d")))

        # Task 2 Date Controls (dynamic IST max(today, 1 Dec) .. fixed 15 Dec 2026)
        self.lbl_t2_start = ttk.Label(self.date_row, text="Start Date:", font=("Segoe UI", 10, "bold"), background=self.bg_card, width=15)
        t2_dates = [d.strftime("%Y-%m-%d") for d in res.task2_active_dates]
        self.cbo_t2_start = ttk.Combobox(self.date_row, values=t2_dates if t2_dates else ["WINDOW EXPIRED"], state="readonly", width=16, font=("Segoe UI", 10))
        saved_t2_s = self.config_data.get("task2_start_date", "")
        if res.task2_window_expired:
            self.cbo_t2_start.set("WINDOW EXPIRED")
        else:
            self.cbo_t2_start.set(saved_t2_s if saved_t2_s in t2_dates else t2_dates[0])

        self.lbl_t2_end = ttk.Label(self.date_row, text="End Date (Inclusive):", font=("Segoe UI", 10, "bold"), background=self.bg_card)
        end_lbl_txt = (
            f"{res.task2_end_date.strftime('%d-%b-%Y')} (Window Expired)"
            if res.task2_window_expired
            else f"{res.task2_end_date.strftime('%d-%b-%Y')} (Fixed End Date)"
        )
        self.lbl_t2_end_val = ttk.Label(self.date_row, text=end_lbl_txt, font=("Segoe UI", 10), foreground="#DC2626" if res.task2_window_expired else "#0369A1", background=self.bg_card)

        # Task 3 Date Controls
        self.lbl_t3_start = ttk.Label(self.date_row, text="Start Date:", font=("Segoe UI", 10, "bold"), background=self.bg_card, width=15)
        t3_dates = [TASK3_DEFAULT_START.strftime("%Y-%m-%d")]
        self.cbo_t3_start = ttk.Combobox(self.date_row, values=t3_dates, state="readonly", width=14, font=("Segoe UI", 10))
        self.cbo_t3_start.set(t3_dates[0])

        self.lbl_t3_end = ttk.Label(self.date_row, text="End Date (Inclusive):", font=("Segoe UI", 10, "bold"), background=self.bg_card)
        self.lbl_t3_end_val = ttk.Label(self.date_row, text=f"{res.task3_end_date.strftime('%d-%b-%Y')} (Fixed End Date)", font=("Segoe UI", 10), foreground="#0369A1", background=self.bg_card)

        # Snapshot-load guard: record disk hashes of core production modules at Control Panel startup
        # so any on-disk code update blocks execution until Control Panel is restarted.
        self._startup_module_hashes = self._snapshot_production_module_hashes()

        # Schedule single periodic IST midnight-rollover check (prevent duplicate timers)
        self._midnight_timer_id = self.after(60000, self._check_midnight_rollover)

        # Headless option
        self.headless_var = tk.BooleanVar(value=self.config_data.get("headless", True))
        chk_headless = ttk.Checkbutton(ctrl_card, text="Headless Browser (Recommended: faster & silent)", variable=self.headless_var)
        chk_headless.pack(anchor=tk.W, pady=5)

        # Buttons Row
        btn_row = ttk.Frame(ctrl_card, style="Card.TFrame")
        btn_row.pack(fill=tk.X, pady=(10, 5))

        self.btn_run = ttk.Button(btn_row, text="▶  RUN AUTOMATION", style="Run.TButton", command=self._start_automation)
        self.btn_run.pack(side=tk.LEFT, padx=(0, 10), ipady=5, ipadx=10)

        self.btn_stop = ttk.Button(btn_row, text="⏸  SAFE STOP / PAUSE", style="Stop.TButton", command=self._stop_automation, state=tk.DISABLED)
        self.btn_stop.pack(side=tk.LEFT, padx=10, ipady=5, ipadx=10)

        self.btn_resume = ttk.Button(btn_row, text="🔄  RESUME FROM CHECKPOINT", command=self._resume_automation)
        self.btn_resume.pack(side=tk.LEFT, padx=10, ipady=5)

        # KPI Metrics Cards Row
        kpi_row = ttk.Frame(self.tab_dashboard)
        kpi_row.pack(fill=tk.X, pady=(0, 10))

        def create_kpi(parent, title, default_val="0"):
            frame = ttk.Frame(parent, style="Card.TFrame", padding=10)
            frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4)
            lbl_num = ttk.Label(frame, text=default_val, style="KpiNum.TLabel")
            lbl_num.pack(anchor=tk.W)
            lbl_tit = ttk.Label(frame, text=title, style="KpiText.TLabel")
            lbl_tit.pack(anchor=tk.W)
            return lbl_num

        self.kpi_completed = create_kpi(kpi_row, "Completed Combos")
        self.kpi_pending = create_kpi(kpi_row, "Pending Combos")
        self.kpi_buses = create_kpi(kpi_row, "Buses Collected")
        self.kpi_layouts = create_kpi(kpi_row, "Verified Seat Layouts")

        # Current Status & Progress Card
        status_card = ttk.Frame(self.tab_dashboard, style="Card.TFrame", padding=12)
        status_card.pack(fill=tk.X, pady=(0, 10))

        stat_hdr = ttk.Frame(status_card, style="Card.TFrame")
        stat_hdr.pack(fill=tk.X)
        self.lbl_exec_status = ttk.Label(stat_hdr, text="STATUS: READY / IDLE", font=("Segoe UI", 11, "bold"), foreground="#059669", background=self.bg_card)
        self.lbl_exec_status.pack(side=tk.LEFT)

        self.lbl_current_job = ttk.Label(stat_hdr, text="Route: Ready | Date: Ready", font=("Segoe UI", 10), foreground="#475569", background=self.bg_card)
        self.lbl_current_job.pack(side=tk.RIGHT)

        self.progress_bar = ttk.Progressbar(status_card, mode="determinate")
        self.progress_bar.pack(fill=tk.X, pady=(8, 4))
        
        info_row = ttk.Frame(status_card, style="Card.TFrame")
        info_row.pack(fill=tk.X)
        self.lbl_throughput = ttk.Label(info_row, text="Throughput: 0.0 PPM | ETA: --:--:--", font=("Segoe UI", 9), foreground="#0369A1", background=self.bg_card)
        self.lbl_throughput.pack(side=tk.LEFT)
        self.lbl_progress_pct = ttk.Label(info_row, text="0% Complete (0 / 0)", font=("Segoe UI", 9), foreground="#64748B", background=self.bg_card)
        self.lbl_progress_pct.pack(side=tk.RIGHT)

        self.lbl_output_target = ttk.Label(status_card, text="Dedicated Output: Ready", font=("Segoe UI", 8, "italic"), foreground="#475569", background=self.bg_card)
        self.lbl_output_target.pack(anchor=tk.W, pady=(4, 0))

        self.lbl_worker_monitor = ttk.Label(
            status_card,
            text="Workers: Idle | Configured: Auto | Active: 0 | Failed: 0 | Queued: 0 | Completed: 0 | Verified: 0 | Stage: IDLE",
            font=("Consolas", 8),
            foreground="#1E3A8A",
            background=self.bg_card,
        )
        self.lbl_worker_monitor.pack(anchor=tk.W, pady=(3, 0))

        # Real-time Console Log
        log_card = ttk.Frame(self.tab_dashboard, style="Card.TFrame", padding=10)
        log_card.pack(fill=tk.BOTH, expand=True)
        ttk.Label(log_card, text="Live Execution Log", font=("Segoe UI", 10, "bold"), background=self.bg_card).pack(anchor=tk.W, pady=(0, 5))

        self.txt_log = scrolledtext.ScrolledText(log_card, height=12, font=("Consolas", 9), bg="#0F172A", fg="#F8FAFC", insertbackground="white")
        self.txt_log.pack(fill=tk.BOTH, expand=True)

    @staticmethod
    def _snapshot_production_module_hashes() -> Dict[str, str]:
        import hashlib
        core_files = (
            "control_panel.py",
            "config.py",
            "config_task2.py",
            "config_task3.py",
            "paths.py",
            "service_identity.py",
            "rate_calculator.py",
            "crawler_task1.py",
            "crawler_task2.py",
            "excel_engine_task1.py",
            "excel_engine_task2.py",
            "excel_engine_task3.py",
            "runner_task1.py",
            "runner_task2.py",
            "runner_task3.py",
            "validation_pipeline.py",
            "website_verifier.py",
            "publication_gate.py",
            "redbus_store.py",
            "pipeline_orchestrator.py",
        )
        hashes: Dict[str, str] = {}
        for fname in core_files:
            fpath = os.path.join(PROJECT_DIR, fname)
            if os.path.isfile(fpath):
                with open(fpath, "rb") as fh:
                    hashes[fname] = hashlib.sha256(fh.read()).hexdigest()
            else:
                hashes[fname] = "MISSING_ON_DISK"
        # Also track top-level production .py files to detect newly introduced modules
        try:
            for entry in sorted(os.listdir(PROJECT_DIR)):
                if entry.endswith(".py") and entry not in hashes:
                    fpath = os.path.join(PROJECT_DIR, entry)
                    if os.path.isfile(fpath):
                        with open(fpath, "rb") as fh:
                            hashes[entry] = hashlib.sha256(fh.read()).hexdigest()
        except OSError:
            pass
        return hashes

    def _find_stale_loaded_modules(self) -> List[str]:
        current = self._snapshot_production_module_hashes()
        startup = getattr(self, "_startup_module_hashes", {})
        stale: List[str] = []
        for fname, start_hash in startup.items():
            if current.get(fname) != start_hash:
                stale.append(fname)
        for fname in current:
            if fname not in startup:
                stale.append(f"{fname} (new)")
        return stale

    def _build_task1_tab(self):
        ttk.Label(self.tab_task1, text="Task 1: Bus Listing Collection (Single Travel Date)", font=("Segoe UI", 12, "bold")).pack(anchor=tk.W, pady=(0, 5))
        ttk.Label(
            self.tab_task1,
            text=f"Retrieves complete RedBus bus listings across all 40 onward & return routes for one specific date.\n"
            f"Permitted dates: {START_DATE.strftime('%d %B %Y')} through {END_DATE.strftime('%d %B %Y')} (Default: 17 November 2026).",
            foreground="#475569"
        ).pack(anchor=tk.W, pady=(0, 10))

        info_card = ttk.Frame(self.tab_task1, style="Card.TFrame", padding=15)
        info_card.pack(fill=tk.X, pady=5)
        ttk.Label(info_card, text=f"• Date Range Cap: {START_DATE.strftime('%d-%b-%Y')} to {END_DATE.strftime('%d-%b-%Y')} (Strictly enforced)", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text="• Route Directions: 40 directions (20 Onward, 20 Return)", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text="• Date Integrity: Every extracted bus travel date is verified against requested date", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text="• Excel Output: Writes 21 columns to route sheets + updates ONWARD & RETURN summaries", background=self.bg_card).pack(anchor=tk.W, pady=2)

        btn_t1 = ttk.Button(self.tab_task1, text="▶ Run Task 1 for Selected Date", style="Run.TButton", command=lambda: self._trigger_task_run("TASK1"))
        btn_t1.pack(anchor=tk.W, pady=15)

    def _build_task2_tab(self):
        ttk.Label(self.tab_task2, text="Task 2: Booking Seats and Rates Collection (Multi-Date)", font=("Segoe UI", 12, "bold")).pack(anchor=tk.W, pady=(0, 5))
        ttk.Label(
            self.tab_task2,
            text=f"Iterates through travel dates from selected start date through {TASK2_HARD_END_DATE.strftime('%d %B %Y')} inclusive.\n"
            "Extracts verified seat layout, booked seats, and rates into TASK2_BOOKED_RATE.",
            foreground="#475569"
        ).pack(anchor=tk.W, pady=(0, 10))

        info_card = ttk.Frame(self.tab_task2, style="Card.TFrame", padding=15)
        info_card.pack(fill=tk.X, pady=5)
        ttk.Label(info_card, text="• Selectable Start Date: Dynamic picker in Dashboard", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text=f"• Fixed End Date: {TASK2_HARD_END_DATE.strftime('%d %B %Y')} (Inclusive hard cap)", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text="• Single Final Workbook: Master_Bus_Route_Analysis_<Date>.xlsx", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text="• Dedicated Sheet: TASK2_BOOKED_RATE with date-wise columns", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text="• Reference Population: Matches same buses from Task 1", background=self.bg_card).pack(anchor=tk.W, pady=2)

        btn_t2 = ttk.Button(self.tab_task2, text="▶ Run Task 2 Multi-Date Collection", style="Run.TButton", command=lambda: self._trigger_task_run("TASK2"))
        btn_t2.pack(anchor=tk.W, pady=15)

    def _build_task3_tab(self):
        ttk.Label(self.tab_task3, text="Task 3: Historical Comparison Engine (40 Route Worksheets)", font=("Segoe UI", 12, "bold")).pack(anchor=tk.W, pady=(0, 5))
        ttk.Label(
            self.tab_task3,
            text="Directly consumes verified Task 2 observations into persistent SQLite historical storage.\n"
            "Reporting Period: 01-Dec-2026 to 15-Dec-2026 (15 Collection Dates x 15 Journey Dates).\n"
            "Zero network traffic | Exact 40 alphabetical route sheets | Atomic publication.",
            foreground="#475569"
        ).pack(anchor=tk.W, pady=(0, 10))

        info_card = ttk.Frame(self.tab_task3, style="Card.TFrame", padding=15)
        info_card.pack(fill=tk.X, pady=5)
        ttk.Label(info_card, text="• Direct Task 2 Source: Consumes validated Booked Seats & Actual Rate directly", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text="• Historical Preservation: Preserves all prior December collection dates automatically", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text="• Strict Reference Formatting: Full-width Navy/Blue styling across all 15 journey dates", background=self.bg_card).pack(anchor=tk.W, pady=2)
        ttk.Label(info_card, text=f"• Output Workbook: {get_task3_output_filename()} (Desktop)", background=self.bg_card).pack(anchor=tk.W, pady=2)

        btn_t3 = ttk.Button(self.tab_task3, text="▶ Run Task 3 Historical Comparison", style="Run.TButton", command=lambda: self._trigger_task_run("TASK3"))
        btn_t3.pack(anchor=tk.W, pady=15)

    def _build_logs_tab(self):
        ttk.Label(self.tab_logs, text="Execution Reports, Master Workbooks & Tests", font=("Segoe UI", 12, "bold")).pack(anchor=tk.W, pady=(0, 10))

        actions_frame = ttk.Frame(self.tab_logs)
        actions_frame.pack(fill=tk.X, pady=5)

        ttk.Button(actions_frame, text="📖 Open Master Workbook", command=self._open_master_workbook).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(actions_frame, text="📊 Open Task 3 Workbook", command=self._open_task3_workbook).pack(side=tk.LEFT, padx=5)
        ttk.Button(actions_frame, text="📁 Open Backups Directory", command=self._open_backups_dir).pack(side=tk.LEFT, padx=5)
        ttk.Button(actions_frame, text="🧪 Run Unit & Regression Tests", command=self._run_unit_tests).pack(side=tk.LEFT, padx=5)

        # Audit Records Table
        table_card = ttk.Frame(self.tab_logs, style="Card.TFrame", padding=10)
        table_card.pack(fill=tk.BOTH, expand=True, pady=10)

        columns = ("route", "date", "status", "reported", "collected", "written", "sl_ok", "error")
        self.tree = ttk.Treeview(table_card, columns=columns, show="headings", height=15)
        self.tree.heading("route", text="Route Name")
        self.tree.heading("date", text="Travel Date")
        self.tree.heading("status", text="Status")
        self.tree.heading("reported", text="Reported")
        self.tree.heading("collected", text="Collected")
        self.tree.heading("written", text="Written")
        self.tree.heading("sl_ok", text="Verified SL")
        self.tree.heading("error", text="Error / Notes")

        self.tree.column("route", width=220)
        self.tree.column("date", width=100)
        self.tree.column("status", width=90)
        self.tree.column("reported", width=80)
        self.tree.column("collected", width=80)
        self.tree.column("written", width=80)
        self.tree.column("sl_ok", width=90)
        self.tree.column("error", width=250)

        scrollbar = ttk.Scrollbar(table_card, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree.pack(fill=tk.BOTH, expand=True)

        self._load_recent_audit_table()

    def _build_settings_tab(self):
        ttk.Label(self.tab_settings, text="Application Settings & Workbook Paths", font=("Segoe UI", 12, "bold")).pack(anchor=tk.W, pady=(0, 10))

        card = ttk.Frame(self.tab_settings, style="Card.TFrame", padding=15)
        card.pack(fill=tk.X, pady=5)

        ttk.Label(card, text="Master Workbook Path:", background=self.bg_card, font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=2)
        wb_row = ttk.Frame(card, style="Card.TFrame")
        wb_row.pack(fill=tk.X, pady=(0, 10))
        self.txt_wb_path = ttk.Entry(wb_row, font=("Segoe UI", 9))
        self.txt_wb_path.insert(0, self.config_data.get("master_workbook", ""))
        self.txt_wb_path.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        ttk.Button(wb_row, text="Browse...", command=self._browse_wb).pack(side=tk.LEFT)

        ttk.Label(card, text="Dedicated Backup Directory:", background=self.bg_card, font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=2)
        bak_row = ttk.Frame(card, style="Card.TFrame")
        bak_row.pack(fill=tk.X, pady=(0, 10))
        self.txt_bak_path = ttk.Entry(bak_row, font=("Segoe UI", 9))
        self.txt_bak_path.insert(0, self.config_data.get("backup_dir", os.path.join(PROJECT_DIR, "backups")))
        self.txt_bak_path.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        ttk.Button(bak_row, text="Browse...", command=self._browse_bak).pack(side=tk.LEFT)

        ttk.Button(card, text="💾 Save Settings", command=self._save_settings).pack(anchor=tk.W, pady=10)

    def _check_midnight_rollover(self):
        """Refreshes active December date selectors automatically after IST midnight rollover when idle."""
        try:
            if not self.is_running:
                res = resolve_date_config()
                if res.collection_date != getattr(self, "_last_resolved_collection_date", None):
                    self._last_resolved_collection_date = res.collection_date
                    t1_dates = [d.strftime("%Y-%m-%d") for d in res.task1_available_dates]
                    self.cbo_t1_date.configure(values=t1_dates)
                    if self.cbo_t1_date.get() not in t1_dates and t1_dates:
                        self.cbo_t1_date.set(t1_dates[0])
                    t2_dates = [d.strftime("%Y-%m-%d") for d in res.task2_active_dates]
                    if res.task2_window_expired:
                        self.cbo_t2_start.configure(values=["WINDOW EXPIRED"])
                        self.cbo_t2_start.set("WINDOW EXPIRED")
                        self.lbl_t2_end_val.configure(text=f"{res.task2_end_date.strftime('%d-%b-%Y')} (Window Expired)", foreground="#DC2626")
                    else:
                        self.cbo_t2_start.configure(values=t2_dates)
                        if self.cbo_t2_start.get() not in t2_dates and t2_dates:
                            self.cbo_t2_start.set(t2_dates[0])
                    self._log_msg(f"[Date Engine] IST midnight rollover detected ({res.collection_date}). Active December date selectors refreshed.")
        except Exception:
            pass
        finally:
            try:
                self.after(60000, self._check_midnight_rollover)
            except Exception:
                pass

    def _on_task_changed(self):
        t = self.task_var.get()
        for w in self.date_row.winfo_children():
            w.pack_forget()

        if t == "TASK1":
            self.lbl_t1_date.pack(side=tk.LEFT)
            self.cbo_t1_date.pack(side=tk.LEFT, padx=5)
            self.btn_run.configure(text="▶  RUN TASK 1 AUTOMATION")
            try:
                t1_d = datetime.strptime(self.cbo_t1_date.get(), "%Y-%m-%d").date()
                target_wb = get_final_workbook_path(t1_d)
            except Exception:
                target_wb = DESKTOP_DIR / "Master_Bus_Route_Analysis_27Oct2026.xlsx"
            if hasattr(self, 'lbl_output_target'):
                self.lbl_output_target.configure(text=f"Designated Final Workbook: {target_wb}")
        elif t == "TASK2":
            self.lbl_t2_start.pack(side=tk.LEFT)
            self.cbo_t2_start.pack(side=tk.LEFT, padx=5)
            self.lbl_t2_end.pack(side=tk.LEFT, padx=(20, 5))
            self.lbl_t2_end_val.pack(side=tk.LEFT)
            self.btn_run.configure(text="▶  RUN TASK 2 AUTOMATION")
            try:
                t2_s = datetime.strptime(self.cbo_t2_start.get(), "%Y-%m-%d").date()
                target_wb = get_final_workbook_path(t2_s)
            except Exception:
                target_wb = get_final_workbook_path(resolve_date_config().collection_date)
            if hasattr(self, 'lbl_output_target'):
                self.lbl_output_target.configure(text=f"Designated Final Workbook: {target_wb}")
        elif t == "ALL":
            self.lbl_t2_start.pack(side=tk.LEFT)
            self.cbo_t2_start.pack(side=tk.LEFT, padx=5)
            self.lbl_t2_end.pack(side=tk.LEFT, padx=(20, 5))
            self.lbl_t2_end_val.pack(side=tk.LEFT)
            self.btn_run.configure(text="▶  RUN ALL 3 TASKS (T1 -> T2 -> T3)")
            if hasattr(self, 'lbl_output_target'):
                self.lbl_output_target.configure(text=f"Unified Pipeline Output: Master Workbook + {DESKTOP_DIR / get_task3_output_filename()}")
        else:
            self.lbl_t3_start.pack(side=tk.LEFT)
            self.cbo_t3_start.pack(side=tk.LEFT, padx=5)
            self.lbl_t3_end.pack(side=tk.LEFT, padx=(20, 5))
            self.lbl_t3_end_val.pack(side=tk.LEFT)
            self.btn_run.configure(text="▶  RUN TASK 3 HISTORICAL COMPARISON")
            target_wb = DESKTOP_DIR / get_task3_output_filename()
            if hasattr(self, 'lbl_output_target'):
                self.lbl_output_target.configure(text=f"Designated Final Workbook: {target_wb}")

        self.config_data["selected_task"] = t
        save_panel_config(self.config_data)
        self._refresh_kpi_cards()

    def _log_msg(self, msg: str):
        self.txt_log.insert(tk.END, f"[{datetime.now().strftime('%H:%M:%S')}] {msg}\n")
        self.txt_log.see(tk.END)

    def _refresh_kpi_cards(self):
        t = self.task_var.get()
        if t == "TASK1":
            t1_d_str = self.cbo_t1_date.get() if hasattr(self, "cbo_t1_date") else resolve_date_config().task1_default_date.strftime("%Y-%m-%d")
            try:
                t1_d = datetime.strptime(t1_d_str, "%Y-%m-%d").date()
            except Exception:
                t1_d = resolve_date_config().task1_default_date
            c_tag = resolve_date_config().collection_date.strftime("%Y%m%d")
            db1 = os.path.join(PROJECT_DIR, f"task1_checkpoint_{t1_d.strftime('%Y%m%d')}_c{c_tag}.db")
            if os.path.exists(db1):
                try:
                    import sqlite3
                    c = sqlite3.connect(db1, timeout=5.0)
                    rows = c.execute("SELECT status, audit_json FROM task1_routes").fetchall()
                    c.close()
                    comp = sum(1 for st, _ in rows if st in ("SUCCESS", "NO_LISTINGS"))
                    buses = sum((json.loads(aj).get("buses_collected", 0) if aj else 0) for _, aj in rows)
                    layouts = sum((json.loads(aj).get("verified_seat_layouts", 0) if aj else 0) for _, aj in rows)
                    self.kpi_completed.configure(text=str(comp))
                    self.kpi_pending.configure(text=str(max(0, 40 - comp)))
                    self.kpi_buses.configure(text=str(buses))
                    self.kpi_layouts.configure(text=str(layouts))
                except Exception:
                    pass
        elif t == "TASK2":
            res_d = resolve_date_config()
            t2_s_str = self.cbo_t2_start.get() if hasattr(self, "cbo_t2_start") else res_d.collection_date.strftime("%Y-%m-%d")
            try:
                t2_s = datetime.strptime(t2_s_str, "%Y-%m-%d").date()
            except Exception:
                t2_s = res_d.task2_effective_start_date or TASK2_DEFAULT_START
            chk_name = f"task2_checkpoint_{t2_s.strftime('%Y%m%d')}_to_{TASK2_HARD_END_DATE.strftime('%Y%m%d')}.json"
            chk_path = os.path.join(PROJECT_DIR, chk_name)
            if os.path.exists(chk_path):
                try:
                    with open(chk_path, "r", encoding="utf-8") as f:
                        d = json.load(f)
                    combos = d.get("completed_keys", []) or d.get("completed_combos", [])
                    recs = d.get("audit_records", [])
                    n_dates = (TASK2_HARD_END_DATE - t2_s).days + 1
                    total_expected = 40 * max(1, n_dates)
                    self.kpi_completed.configure(text=str(len(combos)))
                    self.kpi_pending.configure(text=str(max(0, total_expected - len(combos))))
                    self.kpi_buses.configure(text=str(sum(r.get("buses_collected", 0) for r in recs)))
                    self.kpi_layouts.configure(text=str(sum(r.get("verified_seat_layouts", 0) for r in recs)))
                except Exception:
                    pass
        elif t == "TASK3":
            chk3 = os.path.join(PROJECT_DIR, "task3_checkpoint.json")
            if os.path.exists(chk3):
                try:
                    with open(chk3, "r", encoding="utf-8") as f:
                        d = json.load(f)
                    m = d.get("metrics", {})
                    self.kpi_completed.configure(text=str(m.get("processed_routes", 0)))
                    self.kpi_pending.configure(text=str(max(0, 40 - m.get("processed_routes", 0))))
                    self.kpi_buses.configure(text=str(m.get("total_buses_matched", 0)))
                    self.kpi_layouts.configure(text=str(m.get("tier1_strict_matches", 0)))
                except Exception:
                    pass

    def _load_recent_audit_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)

        t2_s_str = self.cbo_t2_start.get() if hasattr(self, "cbo_t2_start") else "2026-10-27"
        try:
            t2_s = datetime.strptime(t2_s_str, "%Y-%m-%d").date()
        except Exception:
            t2_s = TASK2_DEFAULT_START
        chk2_name = f"task2_checkpoint_{t2_s.strftime('%Y%m%d')}_to_{TASK2_HARD_END_DATE.strftime('%Y%m%d')}.json"
        records = []
        chk2 = os.path.join(PROJECT_DIR, chk2_name)
        chk1 = os.path.join(PROJECT_DIR, "checkpoint_20261023_to_20261030.json")

        if os.path.exists(chk2):
            try:
                with open(chk2, "r", encoding="utf-8") as f:
                    records.extend(json.load(f).get("audit_records", []))
            except Exception:
                pass
        if not records and os.path.exists(chk1):
            try:
                with open(chk1, "r", encoding="utf-8") as f:
                    records.extend(json.load(f).get("records", []))
            except Exception:
                pass

        for r in records[-50:]:  # Show recent 50
            req_d = str(r.get("requested_date", ""))[:10]
            self.tree.insert("", tk.END, values=(
                r.get("route_name", ""),
                req_d,
                r.get("status", ""),
                r.get("buses_reported", 0),
                r.get("buses_collected", 0),
                r.get("buses_written", 0),
                r.get("verified_seat_layouts", 0),
                r.get("error_details", ""),
            ))

    def _trigger_task_run(self, task_type: str):
        self.task_var.set(task_type)
        self._on_task_changed()
        self.notebook.select(self.tab_dashboard)
        self._start_automation()

    def _start_automation(self):
        if self.is_running:
            return

        # Pre-run stale-module guard: block execution if disk modules changed since Control Panel launch
        stale_mods = self._find_stale_loaded_modules()
        if stale_mods:
            msg = (
                "Loaded production modules differ from approved disk versions:\n"
                + ", ".join(stale_mods)
                + "\n\nPlease restart the Control Panel before running."
            )
            self._log_msg(f"[STALE MODULE BLOCKED] {', '.join(stale_mods)}")
            messagebox.showerror("Restart Required — Stale Modules Loaded", msg)
            return

        # Automatically refresh IST date selectors before every execution (handles midnight rollover / multi-day runs)
        self._check_midnight_rollover()

        task_type = self.task_var.get()
        headless = self.headless_var.get()

        # UI Thread Safety: capture all widget values on the UI thread before worker launch
        t1_d_str = self.cbo_t1_date.get()
        t2_s_str = self.cbo_t2_start.get()
        t3_s_str = self.cbo_t3_start.get()

        if task_type in ("TASK2", "ALL") and (not t2_s_str or t2_s_str == "WINDOW EXPIRED"):
            messagebox.showinfo(
                "Task 2 Window Expired",
                f"Task 2 December window (through {TASK2_HARD_END_DATE.strftime('%d-%b-%Y')}) has expired.\n"
                "Window is not automatically extended.",
            )
            return

        # Date validation for Task 3 prior to thread launch
        if task_type == "TASK3":
            try:
                t3_start_date = datetime.strptime(t3_s_str, "%Y-%m-%d").date()
                validate_task3_date(t3_start_date)
            except Exception as e:
                messagebox.showerror("Task 3 Date Validation Error", f"Invalid Task 3 Date Selection:\n{e}")
                return

        self.is_running = True
        self.stop_event.clear()
        self.btn_run.configure(state=tk.DISABLED)
        self.btn_stop.configure(state=tk.NORMAL)
        self.btn_resume.configure(state=tk.DISABLED)

        self.config_data["headless"] = headless
        self.config_data["selected_task"] = task_type
        if task_type == "TASK1":
            self.config_data["task1_date"] = t1_d_str
        elif task_type == "TASK2":
            self.config_data["task2_start_date"] = t2_s_str
        elif task_type == "TASK3":
            self.config_data["task3_start_date"] = t3_s_str
        save_panel_config(self.config_data)

        self.lbl_exec_status.configure(text=f"STATUS: VERIFYING & STARTING {task_type}", foreground="#0284C7")
        self._log_msg(f"Starting {task_type} pipeline (Headless={headless})...")

        self.running_thread = threading.Thread(
            target=self._run_thread_worker,
            args=(task_type, headless, t3_s_str, t1_d_str, t2_s_str),
            daemon=False
        )
        self.running_thread.start()

    def _stop_automation(self):
        if not self.is_running:
            return
        self._log_msg("Safe-Stop requested by user. Process will pause after current route...")
        self.stop_event.set()
        self.lbl_exec_status.configure(text="STATUS: PAUSING SAFELY...", foreground="#EA580C")
        self.btn_stop.configure(state=tk.DISABLED)

    def _resume_automation(self):
        self._log_msg("Resuming automation from existing checkpoint...")
        self._start_automation()

    def _run_thread_worker(self, task_type: str, headless: bool, task3_start_str: str = "", task1_date_str: str = "", task2_start_str: str = ""):
        if sys.platform == "win32":
            asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())

        res_dates = resolve_date_config()
        try:
            # Non-blocking Pre-Run Pricing & Booked-Seats Integrity Gate (runs in worker thread so UI stays responsive)
            if task_type in ("TASK1", "TASK2", "ALL"):
                self.after(0, self._log_msg, f"Running Pre-Run Integrity Gate (v2.0.0) for {task_type}...")
                from validation_pipeline import run_prerun_integrity_gate
                gate = run_prerun_integrity_gate(os.path.dirname(os.path.abspath(__file__)), task_type=task_type)
                if not gate["passed"]:
                    err_lines = "\n".join(gate["failures"][:8])
                    self.after(0, self._log_msg, f"[INTEGRITY GATE BLOCKED] {gate['status']}: {err_lines}")
                    self.after(0, self._on_automation_finished, False, f"Calculation Integrity Gate Failed ({gate['status']}):\n{err_lines}")
                    return
                self.after(
                    0,
                    self._log_msg,
                    f"[Integrity Gate OK] v{gate['checks']['calculation_version']} | "
                    f"SHA-256 intact | Regression tests passed ({gate['checks'].get('regression_tests_run', 0)} tests). Loading workbook & checkpoint...",
                )
                self.after(0, lambda: self.lbl_exec_status.configure(text=f"STATUS: RUNNING {task_type}", foreground="#0284C7"))

            if task_type == "TASK1":
                t1_d_str = task1_date_str or res_dates.task1_default_date.strftime("%Y-%m-%d")
                t1_date = datetime.strptime(t1_d_str, "%Y-%m-%d").date()
                runner = Task1Runner(
                    target_date=t1_date,
                    headless=headless,
                    output_desktop_file=str(get_final_workbook_path(t1_date)),
                    progress_callback=self._on_progress_update,
                    stop_event=self.stop_event,
                    date_config=res_dates,
                    skip_prerun_gate=True,
                )
                res = asyncio.run(runner.run())
            elif task_type == "TASK2":
                t2_s_str = task2_start_str or (res_dates.task2_effective_start_date or TASK2_DEFAULT_START).strftime("%Y-%m-%d")
                t2_s_date = datetime.strptime(t2_s_str, "%Y-%m-%d").date()
                runner = Task2Runner(
                    start_date=t2_s_date,
                    end_date=res_dates.task2_end_date,
                    task1_ref_date=t2_s_date,
                    headless=headless,
                    output_desktop_file=str(get_final_workbook_path(t2_s_date)),
                    progress_callback=self._on_progress_update,
                    stop_event=self.stop_event,
                    date_config=res_dates,
                    skip_prerun_gate=True,
                )
                res = asyncio.run(runner.run())
            elif task_type == "ALL":
                from pipeline_orchestrator import PipelineOrchestrator
                t1_d_str = task1_date_str or res_dates.task1_default_date.strftime("%Y-%m-%d")
                t2_s_str = task2_start_str or (res_dates.task2_effective_start_date or res_dates.reporting_period_start).strftime("%Y-%m-%d")
                t3_s_str = task3_start_str or res_dates.reporting_period_start.strftime("%Y-%m-%d")
                orch = PipelineOrchestrator(
                    task1_date=datetime.strptime(t1_d_str, "%Y-%m-%d").date(),
                    task2_start_date=datetime.strptime(t2_s_str, "%Y-%m-%d").date(),
                    task2_end_date=res_dates.task2_end_date,
                    task3_start_date=datetime.strptime(t3_s_str, "%Y-%m-%d").date(),
                    task3_end_date=res_dates.task3_end_date,
                    headless=headless,
                    progress_callback=self._on_progress_update,
                    stop_event=self.stop_event,
                )
                res = asyncio.run(orch.run())
            else:
                from runner_task3 import Task3Runner
                t3_s = datetime.strptime(task3_start_str, "%Y-%m-%d").date() if task3_start_str else res_dates.reporting_period_start
                runner = Task3Runner(
                    start_date=t3_s,
                    end_date=res_dates.task3_end_date,
                    progress_callback=self._on_progress_update,
                    stop_event=self.stop_event,
                )
                res = runner.run()

            self.after(0, self._on_automation_finished, True, res)
        except Exception as e:
            self.after(0, self._on_automation_finished, False, str(e))

    def _on_progress_update(self, data: Dict[str, Any]):
        def update():
            r_name = data.get("route_name", "")
            t_date = data.get("travel_date", "")
            comp = data.get("completed_count", 0)
            total = data.get("total_count", 1)
            msg = data.get("message", "")

            pct = int((comp / max(1, total)) * 100)
            self.progress_bar["value"] = pct
            self.lbl_progress_pct.configure(text=f"{pct}% Complete ({comp} / {total})")
            if r_name:
                self.lbl_current_job.configure(text=f"Route: {r_name} | Date: {t_date}")
            if msg:
                self._log_msg(msg)

            now = time.time()
            if not hasattr(self, '_completion_history'):
                self._completion_history = []
            if comp > 0:
                self._completion_history.append((now, comp))
                self._completion_history = [(t, c) for t, c in self._completion_history if now - t <= 180]
                if len(self._completion_history) >= 2:
                    dt = self._completion_history[-1][0] - self._completion_history[0][0]
                    dc = self._completion_history[-1][1] - self._completion_history[0][1]
                    if dt > 1.0 and dc > 0:
                        ppm = (dc / dt) * 60.0
                        rem = max(0, total - comp)
                        rem_sec = int((rem / dc) * dt)
                        eta_str = str(timedelta(seconds=rem_sec))
                        if hasattr(self, 'lbl_throughput'):
                            self.lbl_throughput.configure(text=f"Throughput: {ppm:.1f} PPM | ETA: {eta_str}")

            self._refresh_kpi_cards()

        self.after(0, update)

    def _on_automation_finished(self, success: bool, res_or_err: Any):
        self.is_running = False
        self.btn_run.configure(state=tk.NORMAL)
        self.btn_stop.configure(state=tk.DISABLED)
        self.btn_resume.configure(state=tk.NORMAL)

        if success:
            if self.stop_event.is_set():
                self.lbl_exec_status.configure(text="STATUS: PAUSED SAFELY", foreground="#EA580C")
                self._log_msg("Automation paused safely. Checkpoint preserved.")
                messagebox.showinfo("Automation Paused", "Process paused safely. You can resume anytime.")
            else:
                is_full_success = isinstance(res_or_err, dict) and res_or_err.get("success", False)
                pub_info = res_or_err.get("publication") if isinstance(res_or_err, dict) else None
                pub_ok = (
                    bool(pub_info.get("published"))
                    if isinstance(pub_info, dict)
                    else (bool(res_or_err.get("published")) if isinstance(res_or_err, dict) and "published" in res_or_err else is_full_success)
                )
                final_wb = (
                    (res_or_err.get("final_workbook") or res_or_err.get("output_desktop") or res_or_err.get("output_path") or "")
                    if isinstance(res_or_err, dict)
                    else ""
                )
                if is_full_success:
                    self.lbl_exec_status.configure(text="STATUS: COMPLETED SUCCESSFULLY", foreground="#16A34A")
                    self._log_msg(f"Automation finished successfully: {res_or_err}")
                    messagebox.showinfo("Automation Finished", f"Execution completed successfully!\nAll routes and records verified.\n\nFile: {final_wb}")
                else:
                    self.lbl_exec_status.configure(text="STATUS: INCOMPLETE / ATTENTION NEEDED", foreground="#EA580C")
                    self._log_msg(f"Automation finished with unverified/incomplete items: {res_or_err}")
                    comp = res_or_err.get("completed_combos") or res_or_err.get("completed_routes", 0) if isinstance(res_or_err, dict) else 0
                    tot = res_or_err.get("total_combos") or res_or_err.get("total_routes", 0) if isinstance(res_or_err, dict) else 0
                    pub_note = (
                        f"\nExcel file published:\n{final_wb}"
                        if pub_ok and final_wb
                        else f"\nExcel NOT published ({(pub_info or {}).get('status', 'VALIDATION_FAILED')}): {(pub_info or {}).get('error', 'Check PROCESSING_STATUS')}"
                    )
                    messagebox.showwarning("Execution Incomplete", f"Automation finished with incomplete or unverified items ({comp}/{tot} complete).{pub_note}")
        else:
            self.lbl_exec_status.configure(text="STATUS: FAILED / ERROR", foreground="#DC2626")
            self._log_msg(f"ERROR during execution: {res_or_err}")
            messagebox.showerror("Execution Error", f"An error occurred:\n{res_or_err}")

        self._refresh_kpi_cards()
        self._load_recent_audit_table()

    def _open_master_workbook(self):
        from config import get_india_today
        t1_str = self.config_data.get("task1_date", "")
        try:
            ref_d = datetime.strptime(t1_str, "%Y-%m-%d").date() if t1_str else get_india_today()
        except ValueError:
            ref_d = get_india_today()
        wb_path = str(get_final_workbook_path(ref_d))
        if not os.path.exists(wb_path):
            wb_path = resolve_workbook_path(self.config_data.get("master_workbook", ""))
        if os.path.exists(wb_path):
            try:
                os.startfile(wb_path)
            except Exception as e:
                messagebox.showerror("Error Opening File", f"Could not open file: {e}")
        else:
            messagebox.showwarning("File Not Found", f"Workbook does not exist:\n{wb_path}")

    def _open_task3_workbook(self):
        from config_task3 import get_task3_output_filename
        res_d = resolve_date_config()
        try:
            t3_s = datetime.strptime(self.config_data.get("task3_start_date", ""), "%Y-%m-%d").date()
        except ValueError:
            t3_s = res_d.reporting_period_start
        try:
            t3_e = datetime.strptime(self.config_data.get("task3_end_date", ""), "%Y-%m-%d").date()
        except ValueError:
            t3_e = res_d.reporting_period_end
        t3_path = str(DESKTOP_DIR / get_task3_output_filename(t3_s, t3_e))
        if os.path.exists(t3_path):
            try:
                os.startfile(t3_path)
            except Exception as e:
                messagebox.showerror("Error Opening File", f"Could not open file: {e}")
        else:
            messagebox.showwarning("File Not Found", f"Task 3 Workbook does not exist:\n{t3_path}")

    def _open_backups_dir(self):
        bak_dir = self.config_data.get("backup_dir", os.path.join(PROJECT_DIR, "backups"))
        if not os.path.isabs(bak_dir):
            bak_dir = os.path.join(str(PROJECT_DIR), bak_dir)
        os.makedirs(bak_dir, exist_ok=True)
        try:
            os.startfile(bak_dir)
        except Exception as e:
            messagebox.showerror("Error Opening Directory", f"Could not open directory: {e}")

    def _run_unit_tests(self):
        self._log_msg("Running test suite...")
        def test_worker():
            res = cli.run_unit_tests()
            msg = "All unit tests PASSED!" if res == 0 else "Tests completed with FAILURES."
            self.after(0, lambda: self._log_msg(f"Test Run Result: {msg}"))
            self.after(0, lambda: messagebox.showinfo("Test Results", msg))

        threading.Thread(target=test_worker, daemon=True).start()

    def _browse_wb(self):
        path = filedialog.askopenfilename(
            title="Select Master Workbook",
            filetypes=[("Excel Files", "*.xlsx *.xlsm")],
            initialdir=os.path.dirname(self.config_data.get("master_workbook", str(DESKTOP_DIR))),
        )
        if path:
            self.txt_wb_path.delete(0, tk.END)
            self.txt_wb_path.insert(0, path)

    def _browse_bak(self):
        d = filedialog.askdirectory(
            title="Select Backup Directory",
            initialdir=self.config_data.get("backup_dir", os.path.join(PROJECT_DIR, "backups")),
        )
        if d:
            self.txt_bak_path.delete(0, tk.END)
            self.txt_bak_path.insert(0, d)

    def _save_settings(self):
        self.config_data["master_workbook"] = self.txt_wb_path.get().strip()
        self.config_data["backup_dir"] = self.txt_bak_path.get().strip()
        save_panel_config(self.config_data)
        messagebox.showinfo("Settings Saved", "Application settings have been persisted successfully.")

    def _on_close(self):
        if self.is_running and self.running_thread and self.running_thread.is_alive():
            msg = (
                "Automation pipeline is currently actively running.\n\n"
                "Exiting now will request a safe-stop, allowing the current route and\n"
                "Excel save boundary to complete safely before closing.\n\n"
                "Do you want to initiate safe shutdown?"
            )
            if messagebox.askyesno("Confirm Safe Exit", msg):
                self._stop_automation()
                self.lbl_exec_status.configure(
                    text="STATUS: SHUTTING DOWN SAFELY... Finishing current boundary...",
                    foreground="#EA580C",
                )
                self._wait_for_worker_exit(time.time())
        else:
            self.destroy()

    def _wait_for_worker_exit(self, start_time: float):
        """Non-blocking poll loop to gracefully join worker thread before window destruction."""
        if not self.running_thread or not self.running_thread.is_alive() or not self.is_running:
            self.destroy()
            return

        elapsed = time.time() - start_time
        if elapsed > 25.0:
            if messagebox.askyesno(
                "Force Exit Confirmation",
                "The background worker is taking longer than expected to reach a safe checkpoint boundary.\n\n"
                "Force exit now? (Warning: in-flight Excel save may be interrupted)",
            ):
                self.destroy()
                return
            else:
                self.after(250, self._wait_for_worker_exit, time.time())
                return

        self.after(250, self._wait_for_worker_exit, start_time)


def main():
    app = RedBusControlPanel()
    app.mainloop()


if __name__ == "__main__":
    main()

