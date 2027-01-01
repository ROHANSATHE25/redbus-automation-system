"""
Isolated Data Integrity Audit Tab for the RedBus Automation Control Panel (Phase I).

Provides:
- Run Data Accuracy Audit, Run Offline Validation, Run Authorized Live Validation,
  Cancel Audit, View Errors, Export Audit Report.
- KPI cards for Actual/Average/Basic/Booked accuracy, Task 1/2/3 completeness &
  reconciliation, Live Route Coverage, Missing/Duplicate/Blocked counts,
  Last Verified Timestamp, Last Successful Run, and SHA-256 status.
- Filterable table (Route, Date, Operator, Bus ID, Status) completely isolated
  from production Task 1/2/3 runs with independent cancellation support.
"""

import asyncio
import sys
import threading
import tkinter as tk
from tkinter import messagebox, ttk
from typing import Any, Dict, List

from data_integrity_audit import ALL_AUDIT_STATUSES, DataIntegrityAuditor


class DataIntegrityTab(ttk.Frame):
    """Self-contained Control Panel tab for read-only Data Integrity & Accuracy Auditing."""

    def __init__(self, parent, project_dir: str, log_callback=None):
        super().__init__(parent, padding=10)
        self.project_dir = project_dir
        self.log_callback = log_callback
        self.audit_stop_event = threading.Event()
        self.audit_running = False
        self.last_result: Dict[str, Any] = {}
        self.all_records: List[Dict[str, Any]] = []
        self._build_widgets()

    def _build_widgets(self):
        # Action Bar
        bar = ttk.Frame(self)
        bar.pack(fill=tk.X, pady=(0, 8))

        self.btn_full = ttk.Button(bar, text="Run Data Accuracy Audit", command=lambda: self._start_audit("LIVE"))
        self.btn_full.pack(side=tk.LEFT, padx=3)

        self.btn_offline = ttk.Button(bar, text="Run Offline Validation", command=lambda: self._start_audit("OFFLINE"))
        self.btn_offline.pack(side=tk.LEFT, padx=3)

        self.btn_live = ttk.Button(bar, text="Run Authorized Live Validation", command=lambda: self._start_audit("LIVE"))
        self.btn_live.pack(side=tk.LEFT, padx=3)

        self.btn_cancel = ttk.Button(bar, text="Cancel Audit", command=self._cancel_audit, state=tk.DISABLED)
        self.btn_cancel.pack(side=tk.LEFT, padx=3)

        self.btn_errors = ttk.Button(bar, text="View Errors", command=self._filter_errors_only)
        self.btn_errors.pack(side=tk.LEFT, padx=3)

        self.btn_web_details = ttk.Button(bar, text="View Verification Details", command=self._show_website_verification_details)
        self.btn_web_details.pack(side=tk.LEFT, padx=3)

        self.btn_export = ttk.Button(bar, text="Export Audit Report", command=self._export_report)
        self.btn_export.pack(side=tk.RIGHT, padx=3)

        self.lbl_status = ttk.Label(self, text="Audit Status: IDLE | Protected Core v2.2.0", foreground="#0369A1")
        self.lbl_status.pack(anchor=tk.W, pady=(0, 6))

        # Website-to-Excel Verification Result Panel
        web_frame = ttk.LabelFrame(self, text="Live RedBus Website-to-Excel Verification Result", padding=8)
        web_frame.pack(fill=tk.X, pady=(0, 8))

        self.web_vars: Dict[str, tk.StringVar] = {}
        web_defs = [
            ("total_website_records_checked", "Website Records Checked"),
            ("exact_pricing_matches", "Exact Pricing Matches"),
            ("pricing_mismatches", "Pricing Mismatches"),
            ("booked_seat_mismatches", "Booked-Seat Mismatches"),
            ("unverified_records", "Unverified Records"),
            ("website_verification_coverage_pct", "Website Coverage"),
            ("final_status", "Website-to-Excel Status"),
        ]
        for idx, (key, label) in enumerate(web_defs):
            r_i, c_i = divmod(idx, 4)
            cell = ttk.Frame(web_frame, padding=(6, 2))
            cell.grid(row=r_i, column=c_i, sticky="w")
            ttk.Label(cell, text=f"{label}:", font=("Segoe UI", 8, "bold"), foreground="#475569").pack(anchor=tk.W)
            default_v = "WEBSITE VERIFICATION UNAVAILABLE" if key == "final_status" else "0"
            var = tk.StringVar(value=default_v)
            self.web_vars[key] = var
            ttk.Label(cell, textvariable=var, font=("Segoe UI", 9, "bold"), foreground="#0F172A").pack(anchor=tk.W)

        # KPI Grid (2 rows x 7 metrics = 14 transparent KPIs)
        kpi_frame = ttk.LabelFrame(self, text="Independent Data Integrity Metrics (Transparent Denominators)", padding=8)
        kpi_frame.pack(fill=tk.X, pady=(0, 8))

        self.kpi_vars: Dict[str, tk.StringVar] = {}
        kpi_defs = [
            ("actual_rate_accuracy", "Actual Rate Accuracy"),
            ("average_rate_accuracy", "Average Rate Accuracy"),
            ("basic_rate_accuracy", "Basic Rate Accuracy"),
            ("booked_seat_accuracy", "Booked Seat Validation"),
            ("task1_completeness", "Task 1 Completeness"),
            ("task2_completeness", "Task 2 Completeness"),
            ("task3_reconciliation", "Task 3 Reconciliation"),
            ("live_route_coverage", "Live Route Coverage"),
            ("missing_records", "Missing Records"),
            ("duplicate_records", "Duplicate Records"),
            ("source_access_blocked", "Source Access Blocked"),
            ("verified_at", "Last Verified Timestamp"),
            ("last_successful_run", "Last Successful Run"),
            ("sha256_label", "Protected Core SHA-256"),
        ]
        for idx, (key, label) in enumerate(kpi_defs):
            r_i, c_i = divmod(idx, 5)
            cell = ttk.Frame(kpi_frame, padding=(6, 3))
            cell.grid(row=r_i, column=c_i, sticky="w")
            ttk.Label(cell, text=f"{label}:", font=("Segoe UI", 8, "bold"), foreground="#475569").pack(anchor=tk.W)
            var = tk.StringVar(value="N/A")
            self.kpi_vars[key] = var
            ttk.Label(cell, textvariable=var, font=("Segoe UI", 9, "bold"), foreground="#0F172A").pack(anchor=tk.W)

        # Filter Bar
        flt = ttk.Frame(self)
        flt.pack(fill=tk.X, pady=(0, 6))
        ttk.Label(flt, text="Route:").pack(side=tk.LEFT, padx=(0, 2))
        self.ent_route = ttk.Entry(flt, width=16)
        self.ent_route.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(flt, text="Date:").pack(side=tk.LEFT, padx=(0, 2))
        self.ent_date = ttk.Entry(flt, width=12)
        self.ent_date.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(flt, text="Operator:").pack(side=tk.LEFT, padx=(0, 2))
        self.ent_op = ttk.Entry(flt, width=14)
        self.ent_op.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(flt, text="Bus ID:").pack(side=tk.LEFT, padx=(0, 2))
        self.ent_bus = ttk.Entry(flt, width=14)
        self.ent_bus.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Label(flt, text="Status:").pack(side=tk.LEFT, padx=(0, 2))
        self.cbo_status = ttk.Combobox(flt, values=("ALL",) + ALL_AUDIT_STATUSES, state="readonly", width=22)
        self.cbo_status.set("ALL")
        self.cbo_status.pack(side=tk.LEFT, padx=(0, 8))

        ttk.Button(flt, text="Apply Filter", command=self._refresh_table).pack(side=tk.LEFT, padx=3)

        # Results Treeview
        cols = ("Task", "Route", "Date", "Bus ID", "Operator", "Metric", "Expected", "Actual", "Status", "Timestamp")
        tree_wrap = ttk.Frame(self)
        tree_wrap.pack(fill=tk.BOTH, expand=True)
        self.tree = ttk.Treeview(tree_wrap, columns=cols, show="headings", height=12)
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=110 if c not in ("Route", "Status") else 160, anchor=tk.W)
        ysb = ttk.Scrollbar(tree_wrap, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=ysb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ysb.pack(side=tk.RIGHT, fill=tk.Y)

    def _start_audit(self, mode: str):
        if self.audit_running:
            return
        self.audit_running = True
        self.audit_stop_event.clear()
        for b in (self.btn_full, self.btn_offline, self.btn_live):
            b.configure(state=tk.DISABLED)
        self.btn_cancel.configure(state=tk.NORMAL)
        self.lbl_status.configure(text=f"Audit Status: RUNNING ({mode})...", foreground="#0284C7")

        def worker():
            if sys.platform == "win32":
                asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())
            auditor = DataIntegrityAuditor(
                project_dir=self.project_dir,
                stop_event=self.audit_stop_event,
                progress_callback=lambda m: self.after(0, lambda msg=m: self.lbl_status.configure(text=f"Audit Status: {msg}")),
            )
            try:
                if mode == "OFFLINE":
                    res = auditor.run_offline_audit()
                else:
                    res = asyncio.run(auditor.run_authorized_live_audit())
                self.after(0, self._on_audit_done, True, res)
            except Exception as exc:
                self.after(0, self._on_audit_done, False, str(exc))

        threading.Thread(target=worker, daemon=True).start()

    def _cancel_audit(self):
        if self.audit_running:
            self.audit_stop_event.set()
            self.lbl_status.configure(text="Audit Status: CANCELLING SAFELY...", foreground="#EA580C")

    def _on_audit_done(self, ok: bool, res_or_err: Any):
        self.audit_running = False
        for b in (self.btn_full, self.btn_offline, self.btn_live):
            b.configure(state=tk.NORMAL)
        self.btn_cancel.configure(state=tk.DISABLED)

        if not ok:
            self.lbl_status.configure(text=f"Audit Status: ERROR ({res_or_err})", foreground="#DC2626")
            messagebox.showerror("Data Integrity Audit Error", str(res_or_err))
            return

        self.last_result = res_or_err
        self.all_records = list(res_or_err.get("records") or [])
        for k, var in self.kpi_vars.items():
            if k == "sha256_label":
                var.set("INTACT (v2.1.0)" if res_or_err.get("sha256_intact") else "MISMATCH!")
            else:
                var.set(str(res_or_err.get(k, "N/A")))

        st_txt = "CANCELLED" if res_or_err.get("cancelled") else f"COMPLETED ({res_or_err.get('mode')}, {res_or_err.get('elapsed_sec')}s)"
        self.lbl_status.configure(text=f"Audit Status: {st_txt}", foreground="#16A34A" if not res_or_err.get("cancelled") else "#EA580C")
        self._refresh_table()
        if self.log_callback:
            self.log_callback(f"[Data Integrity Audit] {st_txt} | SHA256={res_or_err.get('sha256_intact')} | Records={len(self.all_records)}")

    def _filter_errors_only(self):
        self.cbo_status.set("ALL")
        for item in self.tree.get_children():
            self.tree.delete(item)
        for r in self.all_records:
            if r.get("status") != "PASS":
                self.tree.insert("", tk.END, values=(
                    r.get("task"), r.get("route"), r.get("date"), r.get("bus_id"), r.get("operator"),
                    r.get("metric"), r.get("expected"), r.get("actual"), r.get("status"), r.get("timestamp"),
                ))

    def _refresh_table(self):
        rt_f = self.ent_route.get().strip().lower()
        dt_f = self.ent_date.get().strip().lower()
        op_f = self.ent_op.get().strip().lower()
        bs_f = self.ent_bus.get().strip().lower()
        st_f = self.cbo_status.get().strip()

        for item in self.tree.get_children():
            self.tree.delete(item)
        for r in self.all_records:
            if rt_f and rt_f not in str(r.get("route", "")).lower():
                continue
            if dt_f and dt_f not in str(r.get("date", "")).lower():
                continue
            if op_f and op_f not in str(r.get("operator", "")).lower():
                continue
            if bs_f and bs_f not in str(r.get("bus_id", "")).lower():
                continue
            if st_f != "ALL" and str(r.get("status", "")) != st_f:
                continue
            self.tree.insert("", tk.END, values=(
                r.get("task"), r.get("route"), r.get("date"), r.get("bus_id"), r.get("operator"),
                r.get("metric"), r.get("expected"), r.get("actual"), r.get("status"), r.get("timestamp"),
            ))

    def _export_report(self):
        if not self.last_result:
            messagebox.showinfo("Export Audit Report", "Please run an offline or live audit first.")
            return
        auditor = DataIntegrityAuditor(project_dir=self.project_dir)
        out_fp = auditor.export_audit_report(self.last_result)
        messagebox.showinfo("Audit Report Exported", f"Audit report saved to:\n{out_fp}")

    def update_website_verification_summary(self, summary: Dict[str, Any]) -> None:
        """Updates the Control Panel Website-to-Excel Verification KPIs after every RUN."""
        if not isinstance(summary, dict) or not hasattr(self, "web_vars"):
            return
        self.last_website_summary = summary
        self.web_vars["total_website_records_checked"].set(str(summary.get("total_website_records_checked", 0)))
        self.web_vars["exact_pricing_matches"].set(str(summary.get("exact_pricing_matches", 0)))
        self.web_vars["pricing_mismatches"].set(str(summary.get("pricing_mismatches", 0)))
        self.web_vars["booked_seat_mismatches"].set(str(summary.get("booked_seat_mismatches", 0)))
        self.web_vars["unverified_records"].set(str(summary.get("unverified_records", 0)))
        cov = summary.get("website_verification_coverage_pct", 0.0)
        self.web_vars["website_verification_coverage_pct"].set(f"{cov:.2f}%")
        self.web_vars["final_status"].set(str(summary.get("final_status", "WEBSITE VERIFICATION UNAVAILABLE")))

    def _show_website_verification_details(self) -> None:
        """Opens a details window showing Website vs Excel values, differences, and source evidence."""
        summary = getattr(self, "last_website_summary", None)
        if not summary or not summary.get("records"):
            messagebox.showinfo(
                "Website Verification Details",
                "No website-to-Excel verification records available yet. Run Task 1, Task 2, or an authorized live verification first.",
            )
            return
        win = tk.Toplevel(self)
        win.title("Website-to-Excel Verification Details")
        win.geometry("1100x520")
        cols = ("Route", "Date", "Operator", "Bus Identity", "Website Rate", "Excel Rate", "Diff", "Status", "Source Evidence")
        tree = ttk.Treeview(win, columns=cols, show="headings")
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=115, anchor="w")
        tree.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)
        for rec in summary.get("records", []):
            tree.insert(
                "",
                tk.END,
                values=(
                    rec.get("route"),
                    rec.get("travel_date"),
                    rec.get("operator"),
                    rec.get("bus_identity"),
                    rec.get("website_displayed_rate"),
                    rec.get("excel_rate"),
                    rec.get("rate_difference"),
                    rec.get("verification_status"),
                    rec.get("source_evidence_ref"),
                ),
            )
