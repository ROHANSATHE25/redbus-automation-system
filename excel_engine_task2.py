"""
Excel Engine for Task 2: BOOKED and RATE Automation.
Writes date-wise BOOKED and RATE columns to the designated TASK2_BOOKED_RATE sheet
within the single final workbook, preserving all reference sheets, route layouts,
and strictly removing freeze panes.
"""

import os
import re
import shutil
import stat
import threading
import time
import uuid
import zipfile
from datetime import datetime, date
from typing import List, Dict, Any, Optional, Tuple, Set
from copy import copy

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from paths import PROJECT_DIR, DESKTOP_DIR, MASTER_WORKBOOK, TEMPLATE_WORKBOOK
from config_task2 import START_DATE, END_DATE, get_required_dates, validate_date
from config import ROUTES_40
from excel_utils import (
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    apply_new_route_template,
    clear_freeze_and_splits,
)


def _norm(val: Any) -> str:
    if val is None:
        return ""
    return " ".join(str(val).strip().split()).lower()


def _clean_op(s: Any) -> str:
    if s is None:
        return ""
    return re.sub(r'[^a-zA-Z0-9]', '', str(s)).lower()


def _norm_time(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%H:%M")
    s = str(val).strip()
    m = re.search(r"(\d{1,2}):(\d{2})", s)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}"
    if " " in s:
        s = s.split(" ")[-1]
    return s[:5]


def normalize_date_val(v: Any) -> Optional[str]:
    if v is None:
        return None
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    m1 = re.search(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m1:
        return f"{m1.group(1)}-{m1.group(2)}-{m1.group(3)}"
    m2 = re.search(r"(\d{2})-(\d{2})-(\d{4})", s)
    if m2:
        return f"{m2.group(3)}-{m2.group(2)}-{m2.group(1)}"
    for fmt in ["%d-%b-%Y", "%d-%b-%y"]:
        try:
            return datetime.strptime(s[:11].strip(), fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return None


class Task2ExcelEngine:
    def __init__(self, output_path: str, start_date: Optional[date] = None, end_date: Optional[date] = None):
        self.output_path = output_path
        self.start_date = validate_date(start_date or START_DATE)
        self.end_date = validate_date(end_date or END_DATE)
        self.dates = get_required_dates(self.start_date, self.end_date)

        self.header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        self.header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        self.sub_header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        self.data_font = Font(name="Calibri", size=11, bold=False, color="000000")
        self.thin_border = Border(
            left=Side(style="thin", color="D3D3D3"),
            right=Side(style="thin", color="D3D3D3"),
            top=Side(style="thin", color="D3D3D3"),
            bottom=Side(style="thin", color="D3D3D3"),
        )

        self.audit_records: List[Dict[str, Any]] = []
        self._task2_row_meta: Dict[int, Tuple[str, str, str]] = {}
        self._t2_route_index_cache: Dict[str, Tuple[Dict, Dict, Dict, Dict]] = {}
        self._route_sheet_index_cache: Dict[str, Tuple[Dict, Dict, Dict]] = {}
        self._save_lock = threading.Lock()
        self.save_count: int = 0

        os.makedirs(os.path.dirname(os.path.abspath(self.output_path)), exist_ok=True)
        if os.path.exists(self.output_path):
            print(f"[Task2ExcelEngine] Opening existing designated workbook: {self.output_path}")
            self.wb = openpyxl.load_workbook(self.output_path, data_only=False)
        else:
            print(f"[Task2ExcelEngine] Initializing December workbook from permanent NEW ROUTE.xlsx template -> {self.output_path}")
            self.wb = openpyxl.Workbook()
            self.wb.remove(self.wb.active)
            for r in ROUTES_40:
                ws_r = self.wb.create_sheet(title=r["sheet_name"])
                apply_new_route_template(ws_r, active_dates=self.dates, template_path=TEMPLATE_WORKBOOK)

        self._route_date_col_cache: Dict[Tuple[str, str], Tuple[int, int]] = {}
        clear_freeze_and_splits(self.wb)
        self._ensure_route_date_blocks()
        self._init_task2_sheet()
        self._init_processing_status_sheet()
        clear_freeze_and_splits(self.wb)

    def _ensure_route_date_blocks(self):
        """Ensures all route worksheets have active December date blocks following NEW ROUTE.xlsx."""
        ext_dates = [d for d in self.dates if d <= self.end_date]
        if not ext_dates:
            return
        for r in ROUTES_40:
            sname = r.get("sheet_name")
            if sname and sname in self.wb.sheetnames:
                ws = self.wb[sname]
                dmap = apply_new_route_template(ws, active_dates=ext_dates, template_path=TEMPLATE_WORKBOOK)
                for d_iso, cols in dmap.items():
                    self._route_date_col_cache[(sname, d_iso)] = cols

    def _init_task2_sheet(self):
        """Initializes or ensures TASK2_BOOKED_RATE worksheet structure."""
        sheet_name = "TASK2_BOOKED_RATE"
        if sheet_name not in self.wb.sheetnames:
            ws = self.wb.create_sheet(sheet_name)
        else:
            ws = self.wb[sheet_name]

        ws.row_dimensions[1].height = 26.0
        ws.row_dimensions[2].height = 22.0
        ws.freeze_panes = None

        # Fixed identification headers
        id_headers = [
            ("Operator", 26.0, "left"),
            ("Route", 22.0, "left"),
            ("Bus ID", 16.0, "center"),
        ]
        for c_idx, (h_name, width, align) in enumerate(id_headers, start=1):
            col_letter = get_column_letter(c_idx)
            ws.column_dimensions[col_letter].width = width
            cell = ws.cell(row=1, column=c_idx, value=h_name)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.border = self.thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")

            cell2 = ws.cell(row=2, column=c_idx, value=None)
            cell2.fill = self.header_fill
            cell2.border = self.thin_border

        # Fixed display date window (01-Dec-2026 to 15-Dec-2026) — columns never disappear or shift
        from excel_utils import get_fixed_display_dates
        fixed_display_dates = get_fixed_display_dates()
        self.date_col_map: Dict[str, Tuple[int, int]] = {}
        curr_col = 4
        for d in fixed_display_dates:
            d_iso = d.strftime("%Y-%m-%d")
            d_label = d.strftime("%d-%b")

            # Check if date already exists in header row 1
            found_col = None
            for c in range(4, ws.max_column + 1, 2):
                c_val = ws.cell(1, c).value
                if normalize_date_val(c_val) == d_iso or str(c_val) == d_label or str(c_val) == d.strftime("%d-%b-%Y"):
                    found_col = c
                    break

            if found_col is not None:
                b_col = found_col
                r_col = found_col + 1
            else:
                b_col = curr_col
                r_col = curr_col + 1

                # Row 1: Date header spanning 2 columns
                c1 = ws.cell(row=1, column=b_col, value=d.strftime("%d-%b-%Y"))
                c1.fill = self.header_fill
                c1.font = self.header_font
                c1.border = self.thin_border
                c1.alignment = Alignment(horizontal="center", vertical="center")

                c1_r = ws.cell(row=1, column=r_col, value=None)
                c1_r.fill = self.header_fill
                c1_r.border = self.thin_border

                # Row 2: BOOKED and RATE subheaders
                c2_b = ws.cell(row=2, column=b_col, value="BOOKED")
                c2_b.fill = self.sub_header_fill
                c2_b.font = self.header_font
                c2_b.border = self.thin_border
                c2_b.alignment = Alignment(horizontal="center", vertical="center")

                c2_r = ws.cell(row=2, column=r_col, value="RATE")
                c2_r.fill = self.sub_header_fill
                c2_r.font = self.header_font
                c2_r.border = self.thin_border
                c2_r.alignment = Alignment(horizontal="center", vertical="center")

                ws.column_dimensions[get_column_letter(b_col)].width = 12.0
                ws.column_dimensions[get_column_letter(r_col)].width = 12.0
                curr_col += 2

            self.date_col_map[d_iso] = (b_col, r_col)

    def _init_processing_status_sheet(self):
        """Ensures PROCESSING_STATUS sheet exists with standard columns."""
        sheet_name = "PROCESSING_STATUS"
        if sheet_name not in self.wb.sheetnames:
            ws = self.wb.create_sheet(sheet_name)
        else:
            ws = self.wb[sheet_name]

        ws.row_dimensions[1].height = 26.0
        ws.freeze_panes = None

        headers = [
            ("Task Name", 22.0),
            ("Route Name", 22.0),
            ("Origin", 14.0),
            ("Destination", 14.0),
            ("Requested Travel Date", 20.0),
            ("RedBus Return Date (doj)", 22.0),
            ("Status", 15.0),
            ("Buses Reported", 15.0),
            ("Buses Collected", 15.0),
            ("Buses Written", 15.0),
            ("New Rows Added", 15.0),
            ("Existing Rows Updated", 18.0),
            ("Verified Seat Layouts", 18.0),
            ("Blank Cells", 12.0),
            ("Error Details", 35.0),
            ("Timestamp", 20.0),
        ]
        for idx, (h, width) in enumerate(headers, start=1):
            col_letter = get_column_letter(idx)
            ws.column_dimensions[col_letter].width = width
            cell = ws.cell(row=1, column=idx, value=h)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.border = self.thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")

    def _seed_reference_from_route_sheet(self, route_info: Dict[str, Any]) -> int:
        """Seeds TASK2_BOOKED_RATE from the route worksheet if not yet registered."""
        sheet_name = route_info.get("sheet_name")
        if not sheet_name or sheet_name not in self.wb.sheetnames:
            return 0
        ws_route = self.wb[sheet_name]
        ref_buses = []
        for r in range(3, ws_route.max_row + 1):
            op = ws_route.cell(r, 1).value
            if op and str(op).strip():
                ref_buses.append({
                    "Operator": str(op).strip(),
                    "Dep Point": str(ws_route.cell(r, 15).value or "").strip(),
                    "Dep Time": _norm_time(ws_route.cell(r, 16).value),
                    "Bus ID": "",
                })
        if ref_buses:
            return self.register_reference_buses(route_info, ref_buses)
        return 0

    def register_reference_buses(self, route_info: Dict[str, Any], listings: List[Dict[str, Any]]) -> int:
        """
        Registers validated Task 1 reference buses in TASK2_BOOKED_RATE sheet.
        Creates exactly one logical row per unique bus identity.
        """
        ws = self.wb["TASK2_BOOKED_RATE"]
        r_name = route_info["display_route"]

        # Index existing rows
        existing_keys = set()
        for r in range(3, ws.max_row + 1):
            op = ws.cell(r, 1).value
            rt = ws.cell(r, 2).value
            bid = ws.cell(r, 3).value
            if op and bid:
                existing_keys.add((_norm(op), _norm(rt), str(bid).strip().lower()))

        added = 0
        for b in listings:
            op = b.get("Operator") or ""
            dp_tm = _norm_time(b.get("Dep Time"))
            dp_pt = _norm(b.get("Dep Point"))
            raw_bid = str(b.get("Bus ID") or b.get("serviceId") or b.get("routeId") or "").strip()
            if dp_tm:
                bid = f"{_norm(op)[:8]}_{dp_tm}_{dp_pt[:10]}".strip()
            elif raw_bid:
                bid = raw_bid
            else:
                bid = f"{_norm(op)[:8]}_{dp_tm}_{dp_pt[:10]}".strip()

            key = (_norm(op), _norm(r_name), bid.strip().lower())
            if key not in existing_keys:
                row_idx = ws.max_row + 1
                ws.row_dimensions[row_idx].height = 20.0
                ws.cell(row=row_idx, column=1, value=op).alignment = Alignment(horizontal="left", vertical="center")
                ws.cell(row=row_idx, column=2, value=r_name).alignment = Alignment(horizontal="left", vertical="center")
                ws.cell(row=row_idx, column=3, value=bid).alignment = Alignment(horizontal="center", vertical="center")

                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row_idx, column=c)
                    cell.font = self.data_font
                    cell.border = self.thin_border

                existing_keys.add(key)
                self._task2_row_meta[row_idx] = (_norm(op), dp_tm, dp_pt)
                added += 1

        if added > 0:
            self._t2_route_index_cache.pop(_norm(r_name), None)
        return added

    def _extract_row_meta(self, ws, row_idx: int) -> Tuple[str, str, str]:
        if row_idx in self._task2_row_meta:
            return self._task2_row_meta[row_idx]
        op = _norm(ws.cell(row_idx, 1).value)
        bid = str(ws.cell(row_idx, 3).value or "").strip()
        parts = bid.split("_")
        if len(parts) >= 3 and ":" in parts[1]:
            tm = _norm_time(parts[1])
            pt = _norm("_".join(parts[2:]))
            return (op, tm, pt)
        return (op, "", "")

    def get_route_reference_keys(self, route_info: Dict[str, Any]) -> Tuple[Set[Tuple[str, str]], Set[str]]:
        """
        Extracts verified Task 1 reference keys (clean_op, norm_time) and clean operator set
        for the given route from its route worksheet or TASK2_BOOKED_RATE.
        """
        ref_keys: Set[Tuple[str, str]] = set()
        ref_clean_ops: Set[str] = set()
        s_name = route_info.get("sheet_name")
        if s_name and s_name in self.wb.sheetnames:
            ws = self.wb[s_name]
            for r in range(3, ws.max_row + 1):
                op = ws.cell(r, 1).value
                if op:
                    c_op = _clean_op(op)
                    dp_tm = _norm_time(ws.cell(r, 16).value)
                    if c_op:
                        ref_clean_ops.add(c_op)
                        if dp_tm:
                            ref_keys.add((c_op, dp_tm))
        elif "TASK2_BOOKED_RATE" in self.wb.sheetnames:
            ws = self.wb["TASK2_BOOKED_RATE"]
            r_name = _norm(route_info.get("display_route") or "")
            for r in range(3, ws.max_row + 1):
                op = ws.cell(r, 1).value
                rt = ws.cell(r, 2).value
                if op and _norm(rt) == r_name:
                    c_op = _clean_op(op)
                    bid = str(ws.cell(r, 3).value or "").strip()
                    parts = bid.split("_")
                    tm = parts[1] if len(parts) >= 3 and ":" in parts[1] else ""
                    if c_op:
                        ref_clean_ops.add(c_op)
                        if tm:
                            ref_keys.add((c_op, _norm_time(tm)))
        return ref_keys, ref_clean_ops

    def get_route_reference_details(self, route_info: Dict[str, Any]) -> Dict[str, Any]:
        """
        Extracts structured reference rows and identifies unique physical services
        versus duplicate corridor rows without modifying the reference worksheet.
        """
        ref_rows = []
        s_name = route_info.get("sheet_name")
        if s_name and s_name in self.wb.sheetnames:
            ws = self.wb[s_name]
            for r in range(3, ws.max_row + 1):
                op = ws.cell(r, 1).value
                if op and str(op).strip():
                    ref_rows.append({
                        "row_idx": r,
                        "operator": str(op).strip(),
                        "clean_op": _clean_op(op),
                        "dep_point": str(ws.cell(r, 15).value or "").strip(),
                        "dep_time": _norm_time(ws.cell(r, 16).value),
                        "total_seats": ws.cell(r, 8).value,
                        "booked_seats": ws.cell(r, 7).value,
                        "average_rate": ws.cell(r, 10).value,
                        "basic_rate": ws.cell(r, 11).value,
                        "actual_rate": ws.cell(r, 13).value,
                        "model_type": ws.cell(r, 6).value,
                    })
        elif "TASK2_BOOKED_RATE" in self.wb.sheetnames:
            ws = self.wb["TASK2_BOOKED_RATE"]
            r_name = _norm(route_info.get("display_route") or "")
            for r in range(3, ws.max_row + 1):
                op = ws.cell(r, 1).value
                rt = ws.cell(r, 2).value
                if op and _norm(rt) == r_name:
                    op_norm, tm_norm, pt_norm = self._extract_row_meta(ws, r)
                    ref_rows.append({
                        "row_idx": r,
                        "operator": str(op).strip(),
                        "clean_op": op_norm,
                        "dep_point": pt_norm,
                        "dep_time": tm_norm,
                        "total_seats": None,
                        "booked_seats": None,
                        "average_rate": None,
                        "basic_rate": None,
                        "actual_rate": None,
                        "model_type": None,
                    })

        # Deduplicate logical matching population into unique physical services
        unique_services = []
        seen_signatures = {}
        target_keys = set()
        target_ops = set()
        duplicate_map = {}

        for r in ref_rows:
            c_op = r["clean_op"]
            dp_tm = r["dep_time"]
            dp_pt = _norm(r["dep_point"])
            ts = r["total_seats"]
            ar = r["actual_rate"]

            if c_op:
                target_ops.add(c_op)
            if c_op and dp_tm:
                target_keys.add((c_op, dp_tm))

            sig1 = (c_op, dp_tm, dp_pt)
            sig2 = (c_op, ts, ar) if ts and ar else None

            matched_svc = None
            if sig1 in seen_signatures:
                matched_svc = seen_signatures[sig1]
            elif sig2 and sig2 in seen_signatures:
                matched_svc = seen_signatures[sig2]

            if matched_svc is not None:
                matched_svc["duplicate_rows"].append(r)
                if dp_tm:
                    matched_svc["all_times"].add(dp_tm)
                    duplicate_map[(c_op, dp_tm)] = matched_svc["primary_key"]
                if dp_pt:
                    matched_svc["all_points"].add(dp_pt)
            else:
                svc = {
                    "primary_row": r,
                    "primary_key": (c_op, dp_tm),
                    "clean_op": c_op,
                    "operator": r["operator"],
                    "primary_time": dp_tm,
                    "primary_point": r["dep_point"],
                    "duplicate_rows": [],
                    "all_times": {dp_tm} if dp_tm else set(),
                    "all_points": {dp_pt} if dp_pt else set(),
                }
                unique_services.append(svc)
                seen_signatures[sig1] = svc
                if sig2:
                    seen_signatures[sig2] = svc

        return {
            "ref_rows": ref_rows,
            "unique_services": unique_services,
            "target_keys": target_keys,
            "target_operators": target_ops,
            "duplicate_map": duplicate_map,
        }

    def update_route_date_data(
        self,
        route_info: Dict[str, Any],
        listings: List[Dict[str, Any]],
        travel_date: date,
    ) -> Dict[str, Any]:
        """
        Updates BOOKED and RATE columns in TASK2_BOOKED_RATE for the specified route and travel date.
        Matches strictly by (operator, departure time, departure point), then (operator, departure time).
        Never overwrites an existing non-empty BOOKED or RATE cell with None/blank.
        Uses Actual Rate (post-discount listing price) as the single source for RATE.
        """
        ws = self.wb["TASK2_BOOKED_RATE"]
        d_iso = travel_date.strftime("%Y-%m-%d")

        if d_iso not in self.date_col_map:
            self._init_task2_sheet()
        if d_iso not in self.date_col_map:
            return {
                "buses_written": 0,
                "new_rows_added": 0,
                "existing_updated": 0,
                "booked_filled": 0,
                "rate_filled": 0,
                "blank_cells": 0,
                "blank_reasons": [],
                "unmatched_count": 0,
            }

        booked_col, rate_col = self.date_col_map[d_iso]
        r_name = route_info["display_route"]

        # Check if reference rows exist for this route; if not, seed from route worksheet if present
        has_route_rows = any(
            ws.cell(r, 1).value and _norm(ws.cell(r, 2).value) == _norm(r_name)
            for r in range(3, ws.max_row + 1)
        )
        if not has_route_rows:
            self._seed_reference_from_route_sheet(route_info)
            has_route_rows = any(
                ws.cell(r, 1).value and _norm(ws.cell(r, 2).value) == _norm(r_name)
                for r in range(3, ws.max_row + 1)
            )

        # Cached O(1) lookup indices for this route in TASK2_BOOKED_RATE
        r_norm = _norm(r_name)
        cached_t2 = self._t2_route_index_cache.get(r_norm)
        if cached_t2 is not None:
            exact_index, op_time_index, id_index, duplicate_linked_rows = cached_t2
        else:
            exact_index = {}
            op_time_index = {}
            id_index = {}
            route_rows = []
            for r in range(3, ws.max_row + 1):
                op = ws.cell(r, 1).value
                rt = ws.cell(r, 2).value
                if op and _norm(rt) == r_norm:
                    route_rows.append(r)
                    bid = ws.cell(r, 3).value
                    op_norm, tm_norm, pt_norm = self._extract_row_meta(ws, r)
                    if tm_norm:
                        exact_index.setdefault((op_norm, tm_norm, pt_norm), []).append(r)
                        exact_index.setdefault((op_norm, tm_norm, pt_norm[:10]), []).append(r)
                        op_time_index.setdefault((op_norm, tm_norm), []).append(r)
                    if bid:
                        id_index.setdefault((op_norm, str(bid).strip().lower()), []).append(r)

            duplicate_linked_rows = {}
            # Group by operator first so duplicate scan is O(k^2) per operator instead of O(N^2) across route
            rows_by_op: Dict[str, List[Tuple[int, str, str, str]]] = {}
            for r in route_rows:
                op_n, tm_n, pt_n = self._extract_row_meta(ws, r)
                bid_n = str(ws.cell(r, 3).value or "").strip().lower()
                if op_n:
                    rows_by_op.setdefault(op_n, []).append((r, tm_n, pt_n, bid_n))

            for op_group in rows_by_op.values():
                if len(op_group) < 2:
                    continue
                for i in range(len(op_group)):
                    r1, tm1, pt1, bid1 = op_group[i]
                    for j in range(i + 1, len(op_group)):
                        r2, tm2, pt2, bid2 = op_group[j]
                        is_dup = False
                        if (tm1 and tm1 == tm2 and pt1 and pt1 == pt2) or (bid1 and bid1 == bid2):
                            is_dup = True
                        elif tm1 and tm2:
                            try:
                                m1 = int(tm1.split(":")[0]) * 60 + int(tm1.split(":")[1])
                                m2 = int(tm2.split(":")[0]) * 60 + int(tm2.split(":")[1])
                                if abs(m1 - m2) <= 30:
                                    is_dup = True
                            except Exception:
                                pass
                        if is_dup:
                            duplicate_linked_rows.setdefault(r1, []).append(r2)
                            duplicate_linked_rows.setdefault(r2, []).append(r1)

            self._t2_route_index_cache[r_norm] = (exact_index, op_time_index, id_index, duplicate_linked_rows)

        buses_written = 0
        new_rows_added = 0
        existing_updated = 0
        booked_filled = 0
        rate_filled = 0
        blank_cells = 0
        blank_reasons: List[str] = []
        unmatched_count = 0
        used_rows = set()

        for bus in listings:
            op = bus.get("Operator") or ""
            op_norm = _norm(op)
            dp_tm = _norm_time(bus.get("Dep Time"))
            dp_pt = _norm(bus.get("Dep Point"))
            bid = str(bus.get("Bus ID") or bus.get("serviceId") or bus.get("routeId") or "").strip().lower()

            target_row = None
            if dp_tm:
                # 1. Match by (operator, departure time, departure point)
                for k_ex in ((op_norm, dp_tm, dp_pt), (op_norm, dp_tm, dp_pt[:10])):
                    for cand in exact_index.get(k_ex, []):
                        if cand not in used_rows:
                            target_row = cand
                            break
                    if target_row is not None:
                        break
                # 2. Match by (operator, departure time)
                if target_row is None:
                    for cand in op_time_index.get((op_norm, dp_tm), []):
                        if cand not in used_rows:
                            target_row = cand
                            break
            elif bid:
                for cand in id_index.get((op_norm, bid), []):
                    if cand not in used_rows:
                        target_row = cand
                        break

            # 3. Match by (operator, boarding point time / point) from seat layout
            if target_row is None and (bus.get("bp_times") or bus.get("bp_list")):
                bp_times = bus.get("bp_times") or set()
                bp_list = bus.get("bp_list") or []
                for pt, tm in bp_list:
                    pt_n = _norm(pt)
                    tm_n = _norm_time(tm)
                    if tm_n:
                        for k_ex in ((op_norm, tm_n, pt_n), (op_norm, tm_n, pt_n[:10])):
                            for cand in exact_index.get(k_ex, []):
                                if cand not in used_rows:
                                    target_row = cand
                                    break
                            if target_row is not None:
                                break
                    if target_row is not None:
                        break
                if target_row is None:
                    for tm in sorted(bp_times):
                        for cand in op_time_index.get((op_norm, tm), []):
                            if cand not in used_rows:
                                target_row = cand
                                break
                        if target_row is not None:
                            break

            if target_row is None:
                if has_route_rows:
                    # Do NOT fall back to any free row of the same operator; do not write; log as UNMATCHED
                    unmatched_count += 1
                    msg = f"UNMATCHED: {op} (dep_time={dp_tm or 'N/A'}, dep_point={bus.get('Dep Point') or 'N/A'})"
                    print(f"[Task2ExcelEngine] {r_name} [{d_iso}] {msg}")
                    continue
                else:
                    # Only if route had zero reference rows at all (synthetic test without reference registration)
                    target_row = ws.max_row + 1
                    new_rows_added += 1
                    ws.row_dimensions[target_row].height = 20.0
                    comp_id = f"{op_norm[:8]}_{dp_tm}_{dp_pt[:10]}" if dp_tm else (bid or f"{op_norm[:8]}")
                    ws.cell(row=target_row, column=1, value=op).alignment = Alignment(horizontal="left", vertical="center")
                    ws.cell(row=target_row, column=2, value=r_name).alignment = Alignment(horizontal="left", vertical="center")
                    ws.cell(row=target_row, column=3, value=comp_id).alignment = Alignment(horizontal="center", vertical="center")

                    for c in range(1, ws.max_column + 1):
                        cell = ws.cell(row=target_row, column=c)
                        cell.font = self.data_font
                        cell.border = self.thin_border

                    self._task2_row_meta[target_row] = (op_norm, dp_tm, dp_pt)
                    if dp_tm:
                        exact_index.setdefault((op_norm, dp_tm, dp_pt), []).append(target_row)
                        exact_index.setdefault((op_norm, dp_tm, dp_pt[:10]), []).append(target_row)
                        op_time_index.setdefault((op_norm, dp_tm), []).append(target_row)
                    if bid:
                        id_index.setdefault((op_norm, bid), []).append(target_row)
            else:
                existing_updated += 1

            used_rows.add(target_row)

            # Single source for RATE: Actual Rate (post-discount listing price) only
            booked_val = bus.get("Booked Seats")
            rate_val = bus.get("Actual Rate")

            cell_b = ws.cell(row=target_row, column=booked_col)
            cell_r = ws.cell(row=target_row, column=rate_col)

            # Never overwrite an existing non-empty BOOKED or RATE cell with None/blank
            if booked_val is not None:
                cell_b.value = booked_val
                cell_b.alignment = Alignment(horizontal="right", vertical="center")
                cell_b.number_format = "#,##0"
                booked_filled += 1
            elif cell_b.value is not None and str(cell_b.value).strip() != "":
                booked_filled += 1
            else:
                blank_cells += 1
                reason_b = bus.get("sl_error") or "Seat layout unavailable"
                blank_reasons.append(f"{op} ({dp_tm or bid}) BOOKED: {reason_b}")

            if rate_val is not None:
                cell_r.value = rate_val
                cell_r.alignment = Alignment(horizontal="right", vertical="center")
                cell_r.number_format = "#,##0"
                rate_filled += 1
            elif cell_r.value is not None and str(cell_r.value).strip() != "":
                rate_filled += 1
            else:
                blank_cells += 1
                reason_r = bus.get("rate_error") or "Missing verified listing rate field"
                blank_reasons.append(f"{op} ({dp_tm or bid}) RATE: {reason_r}")

            buses_written += 1

            # Populate linked duplicate reference rows if present
            if target_row is not None and target_row in duplicate_linked_rows:
                for d_row in duplicate_linked_rows[target_row]:
                    if d_row not in used_rows:
                        used_rows.add(d_row)
                        d_cell_b = ws.cell(row=d_row, column=booked_col)
                        d_cell_r = ws.cell(row=d_row, column=rate_col)
                        if booked_val is not None:
                            d_cell_b.value = booked_val
                            d_cell_b.alignment = Alignment(horizontal="right", vertical="center")
                            d_cell_b.number_format = "#,##0"
                            booked_filled += 1
                        if rate_val is not None:
                            d_cell_r.value = rate_val
                            d_cell_r.alignment = Alignment(horizontal="right", vertical="center")
                            d_cell_r.number_format = "#,##0"
                            rate_filled += 1
                        buses_written += 1

        # Also populate the route-specific worksheet date columns (e.g. HYDERABAD TO GOA)
        sheet_name = route_info.get("sheet_name")
        if sheet_name and sheet_name in self.wb.sheetnames:
            route_stats = self._update_route_sheet_data(sheet_name, listings, travel_date)
            # If TASK2_BOOKED_RATE was seeded from route sheet, counts align; otherwise reflect route sheet blanks if higher
            if route_stats:
                unmatched_count = max(unmatched_count, route_stats.get("unmatched_count", 0))

        total_ref_buses = len([r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value and _norm(ws.cell(r, 2).value) == _norm(r_name)])
        not_operating_count = max(0, total_ref_buses - len(used_rows))

        return {
            "buses_written": buses_written,
            "new_rows_added": new_rows_added,
            "existing_updated": existing_updated,
            "booked_filled": booked_filled,
            "rate_filled": rate_filled,
            "blank_cells": blank_cells,
            "blank_reasons": blank_reasons,
            "unmatched_count": unmatched_count,
            "total_ref_buses": total_ref_buses,
            "matched_ref_buses": len(used_rows),
            "not_operating_count": not_operating_count,
        }

    def _find_or_add_route_date_pair(self, ws, travel_date: date) -> Tuple[int, int]:
        """
        Finds or appends BOOKED and RATE columns for travel_date in route worksheet
        by cloning the last existing date block (including merged row-1 header,
        mm-dd-yy number_format, font, fill, alignment, borders, column widths,
        and row-2 BOOKED / RATE sub-headers).
        """
        target_iso = travel_date.strftime("%Y-%m-%d")
        src_b_col = None
        for c_idx in range(1, ws.max_column + 1):
            cell_val = ws.cell(1, c_idx).value
            norm_d = normalize_date_val(cell_val)
            if norm_d is not None:
                if norm_d == target_iso:
                    return c_idx, c_idx + 1
                src_b_col = c_idx

        if src_b_col is not None:
            src_r_col = src_b_col + 1
            new_col = src_r_col + 1
        else:
            src_r_col = None
            new_col = ws.max_column + 1

        r_col = new_col + 1
        col1_letter = get_column_letter(new_col)
        col2_letter = get_column_letter(r_col)

        rng_str = f"{col1_letter}1:{col2_letter}1"
        if rng_str in [str(m) for m in ws.merged_cells.ranges]:
            ws.unmerge_cells(rng_str)

        dt_val = datetime.combine(travel_date, datetime.min.time())
        c1_b = ws.cell(1, new_col, dt_val)
        c1_r = ws.cell(1, r_col, None)
        c2_b = ws.cell(2, new_col, "BOOKED")
        c2_r = ws.cell(2, r_col, "RATE")

        if src_b_col is not None and src_r_col is not None:
            src_c1_b = ws.cell(1, src_b_col)
            src_c1_r = ws.cell(1, src_r_col)
            src_c2_b = ws.cell(2, src_b_col)
            src_c2_r = ws.cell(2, src_r_col)

            c1_b.font = copy(src_c1_b.font)
            c1_b.fill = copy(src_c1_b.fill)
            c1_b.border = copy(src_c1_b.border)
            c1_b.alignment = copy(src_c1_b.alignment)
            c1_b.number_format = src_c1_b.number_format or "mm-dd-yy"

            c1_r.font = copy(src_c1_r.font)
            c1_r.fill = copy(src_c1_r.fill)
            c1_r.border = copy(src_c1_r.border)
            c1_r.alignment = copy(src_c1_r.alignment)
            c1_r.number_format = src_c1_r.number_format

            c2_b.value = src_c2_b.value or "BOOKED"
            c2_b.font = copy(src_c2_b.font)
            c2_b.fill = copy(src_c2_b.fill)
            c2_b.border = copy(src_c2_b.border)
            c2_b.alignment = copy(src_c2_b.alignment)
            c2_b.number_format = src_c2_b.number_format

            c2_r.value = src_c2_r.value or "RATE"
            c2_r.font = copy(src_c2_r.font)
            c2_r.fill = copy(src_c2_r.fill)
            c2_r.border = copy(src_c2_r.border)
            c2_r.alignment = copy(src_c2_r.alignment)
            c2_r.number_format = src_c2_r.number_format

            src_b_letter = get_column_letter(src_b_col)
            src_r_letter = get_column_letter(src_r_col)
            ws.column_dimensions[col1_letter].width = ws.column_dimensions[src_b_letter].width or 13.0
            ws.column_dimensions[col2_letter].width = ws.column_dimensions[src_r_letter].width or 13.0
        else:
            c1_b.number_format = "mm-dd-yy"
            c1_b.alignment = Alignment(horizontal="center", vertical="center")
            c1_b.font = self.header_font
            c1_b.fill = self.header_fill
            c1_b.border = self.thin_border

            c1_r.fill = self.header_fill
            c1_r.border = self.thin_border

            c2_b.alignment = Alignment(horizontal="center", vertical="center")
            c2_b.font = self.header_font
            c2_b.fill = self.sub_header_fill
            c2_b.border = self.thin_border

            c2_r.alignment = Alignment(horizontal="center", vertical="center")
            c2_r.font = self.header_font
            c2_r.fill = self.sub_header_fill
            c2_r.border = self.thin_border

            ws.column_dimensions[col1_letter].width = 13.0
            ws.column_dimensions[col2_letter].width = 13.0

        ws.merge_cells(start_row=1, start_column=new_col, end_row=1, end_column=r_col)
        return new_col, r_col

    def _update_route_sheet_data(
        self,
        sheet_name: str,
        listings: List[Dict[str, Any]],
        travel_date: date,
    ) -> Dict[str, int]:
        """
        Populates BOOKED and RATE values directly into route-specific worksheet date columns.
        Matches only by (operator, departure time, departure point), then (operator, departure time).
        Never overwrites an existing non-empty cell with None/blank.
        """
        if sheet_name not in self.wb.sheetnames:
            return {"matched": 0, "unmatched_count": 0}
        ws = self.wb[sheet_name]
        d_iso = travel_date.strftime("%Y-%m-%d")
        cached_cols = self._route_date_col_cache.get((sheet_name, d_iso))
        if cached_cols is not None:
            booked_col, rate_col = cached_cols
        else:
            booked_col, rate_col = self._find_or_add_route_date_pair(ws, travel_date)
            self._route_date_col_cache[(sheet_name, d_iso)] = (booked_col, rate_col)

        cached_rs = self._route_sheet_index_cache.get(sheet_name)
        if cached_rs is not None:
            exact_index, time_index, duplicate_linked_rows = cached_rs
        else:
            exact_index = {}
            time_index = {}
            duplicate_linked_rows = {}
            rows_by_op: Dict[str, List[Tuple[int, str, str]]] = {}
            for r in range(3, ws.max_row + 1):
                op = ws.cell(r, 1).value
                if op:
                    op_n = _norm(op)
                    dp_pt = _norm(ws.cell(r, 15).value)
                    dp_tm = _norm_time(ws.cell(r, 16).value)
                    exact_index.setdefault((op_n, dp_tm, dp_pt), []).append(r)
                    time_index.setdefault((op_n, dp_tm), []).append(r)
                    rows_by_op.setdefault(op_n, []).append((r, dp_tm, dp_pt))

            for op_group in rows_by_op.values():
                if len(op_group) < 2:
                    continue
                for i in range(len(op_group)):
                    r1, tm1, pt1 = op_group[i]
                    for j in range(i + 1, len(op_group)):
                        r2, tm2, pt2 = op_group[j]
                        is_dup = False
                        if tm1 and tm1 == tm2 and pt1 and pt1 == pt2:
                            is_dup = True
                        elif tm1 and tm2:
                            try:
                                m1 = int(tm1.split(":")[0]) * 60 + int(tm1.split(":")[1])
                                m2 = int(tm2.split(":")[0]) * 60 + int(tm2.split(":")[1])
                                if abs(m1 - m2) <= 30:
                                    is_dup = True
                            except Exception:
                                pass
                        if is_dup:
                            duplicate_linked_rows.setdefault(r1, []).append(r2)
                            duplicate_linked_rows.setdefault(r2, []).append(r1)

            self._route_sheet_index_cache[sheet_name] = (exact_index, time_index, duplicate_linked_rows)

        used_rows = set()
        matched_count = 0
        unmatched_count = 0
        for bus in listings:
            op_norm = _norm(bus.get("Operator"))
            tm_norm = _norm_time(bus.get("Dep Time"))
            pt_norm = _norm(bus.get("Dep Point"))

            target_row = None
            if op_norm and tm_norm:
                k_exact = (op_norm, tm_norm, pt_norm)
                k_time = (op_norm, tm_norm)

                for cand in exact_index.get(k_exact, []):
                    if cand not in used_rows:
                        target_row = cand
                        break
                if target_row is None:
                    for cand in time_index.get(k_time, []):
                        if cand not in used_rows:
                            target_row = cand
                            break

            # Boarding point match
            if target_row is None and (bus.get("bp_times") or bus.get("bp_list")):
                bp_times = bus.get("bp_times") or set()
                bp_list = bus.get("bp_list") or []
                for pt, tm in bp_list:
                    pt_n = _norm(pt)
                    tm_n = _norm_time(tm)
                    if tm_n:
                        for cand in exact_index.get((op_norm, tm_n, pt_n), []):
                            if cand not in used_rows:
                                target_row = cand
                                break
                    if target_row is not None:
                        break
                if target_row is None:
                    for tm in sorted(bp_times):
                        for cand in time_index.get((op_norm, tm), []):
                            if cand not in used_rows:
                                target_row = cand
                                break
                        if target_row is not None:
                            break

            if target_row is None:
                unmatched_count += 1
                continue

            used_rows.add(target_row)
            matched_count += 1

            booked_val = bus.get("Booked Seats")
            rate_val = bus.get("Actual Rate")

            cell_b = ws.cell(target_row, booked_col)
            cell_r = ws.cell(target_row, rate_col)
            if booked_val is not None and not (cell_b.data_type == "f" or (cell_b.value and str(cell_b.value).startswith("="))):
                cell_b.value = booked_val
                cell_b.alignment = ALIGN_RIGHT
                cell_b.number_format = "#,##0"
            if rate_val is not None and not (cell_r.data_type == "f" or (cell_r.value and str(cell_r.value).startswith("="))):
                cell_r.value = rate_val
                cell_r.alignment = ALIGN_RIGHT
                cell_r.number_format = "#,##0"

            # Populate duplicate linked rows in route sheet (BOOKED & RATE columns only; never overwrite Task 1 Cols J/K)
            if target_row in duplicate_linked_rows:
                for d_row in duplicate_linked_rows[target_row]:
                    if d_row not in used_rows:
                        used_rows.add(d_row)
                        d_b = ws.cell(d_row, booked_col)
                        d_r = ws.cell(d_row, rate_col)
                        if booked_val is not None and not (d_b.data_type == "f" or (d_b.value and str(d_b.value).startswith("="))):
                            d_b.value = booked_val
                            d_b.alignment = ALIGN_RIGHT
                            d_b.number_format = "#,##0"
                        if rate_val is not None and not (d_r.data_type == "f" or (d_r.value and str(d_r.value).startswith("="))):
                            d_r.value = rate_val
                            d_r.alignment = ALIGN_RIGHT
                            d_r.number_format = "#,##0"
                        matched_count += 1

        return {"matched": matched_count, "unmatched_count": unmatched_count}

    def has_blank_cells_for_route_date(self, route_info: Dict[str, Any], travel_date: date) -> bool:
        """Returns True if the route-date has no data or any blank BOOKED/RATE cells in TASK2_BOOKED_RATE."""
        if "TASK2_BOOKED_RATE" not in self.wb.sheetnames:
            return True
        ws = self.wb["TASK2_BOOKED_RATE"]
        d_iso = travel_date.strftime("%Y-%m-%d")
        if d_iso not in self.date_col_map:
            return True
        b_col, r_col = self.date_col_map[d_iso]
        r_name = _norm(route_info["display_route"])
        found_any = False
        for r in range(3, ws.max_row + 1):
            op = ws.cell(r, 1).value
            rt = ws.cell(r, 2).value
            if op and _norm(rt) == r_name:
                found_any = True
                v_b = ws.cell(r, b_col).value
                v_r = ws.cell(r, r_col).value
                if v_b is None or str(v_b).strip() == "" or v_r is None or str(v_r).strip() == "":
                    return True
        return not found_any

    def record_audit_entry(self, record: Dict[str, Any]):
        """Records an execution entry into PROCESSING_STATUS (deduplicated by route+date)."""
        task_name = record.get("task_name") or "Task 2 - Booked/Rate"
        req_d = record.get("requested_date")
        req_str = req_d.strftime("%Y-%m-%d") if isinstance(req_d, (date, datetime)) else str(req_d or "")
        r_name = str(record.get("route_name") or "")

        # Update or append in memory
        updated_mem = False
        for i, existing in enumerate(self.audit_records):
            ex_d = existing.get("requested_date")
            ex_str = ex_d.strftime("%Y-%m-%d") if isinstance(ex_d, (date, datetime)) else str(ex_d or "")
            if _norm(existing.get("route_name")) == _norm(r_name) and ex_str == req_str:
                self.audit_records[i] = record
                updated_mem = True
                break
        if not updated_mem:
            self.audit_records.append(record)

        ws = self.wb["PROCESSING_STATUS"]
        target_r = None
        for r in range(2, ws.max_row + 1):
            if (
                _norm(ws.cell(r, 1).value) == _norm(task_name)
                and _norm(ws.cell(r, 2).value) == _norm(r_name)
                and str(ws.cell(r, 5).value or "").strip() == req_str
            ):
                target_r = r
                break

        r_idx = target_r if target_r is not None else (ws.max_row + 1)
        ws.row_dimensions[r_idx].height = 18.0

        row_vals = [
            task_name,
            record.get("route_name"),
            record.get("origin"),
            record.get("destination"),
            req_str,
            str(record.get("redbus_doj") or ""),
            record.get("status"),
            record.get("buses_reported", 0),
            record.get("buses_collected", 0),
            record.get("buses_written", 0),
            record.get("new_rows_added", 0),
            record.get("existing_rows_updated", 0),
            record.get("verified_seat_layouts", 0),
            record.get("blank_cells", 0),
            str(record.get("error_details") or ""),
            record.get("timestamp") or datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ]

        for c_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = self.data_font
            cell.border = self.thin_border
            cell.alignment = Alignment(
                horizontal="left" if c_idx in (1, 2, 15, 16) else "center",
                vertical="center",
            )

    @staticmethod
    def _is_transient_windows_lock(err: Exception, dest_path: str) -> bool:
        """
        Distinguishes genuine transient Windows file-lock contention from permanent permission denials.
        """
        winerror = getattr(err, "winerror", None)

        # 1. Unambiguous sharing and byte-range lock violations
        if winerror in (32, 33):
            return True

        # 2. WinError 5: Discriminate permanent ACL/attribute denial from transient filter locks
        if winerror == 5:
            if os.path.exists(dest_path):
                try:
                    st = os.stat(dest_path)
                    if hasattr(st, "st_file_attributes") and (st.st_file_attributes & stat.FILE_ATTRIBUTE_READONLY):
                        return False  # Permanent: File has DOS readonly flag (+R)
                except OSError:
                    return False

                if not os.access(dest_path, os.W_OK):
                    return False  # Permanent: User DACL lacks write permissions

            parent_dir = os.path.dirname(os.path.abspath(dest_path))
            if not os.access(parent_dir, os.W_OK):
                return False  # Permanent: Directory cannot accept modifications

            return True

        return False

    @staticmethod
    def _safe_remove_tmp(path: str) -> None:
        """Safely removes a temporary file ignoring transient access errors."""
        try:
            if os.path.exists(path):
                os.remove(path)
        except Exception:
            pass

    def save_atomic(self) -> bool:
        """
        Coordinated single-writer atomic save for the designated final workbook.
        Serializes access through self._save_lock so only one writer can serialize
        and atomically replace the workbook at a time.
        """
        with self._save_lock:
            ok = self._save_atomic_unlocked()
            if ok:
                self.save_count += 1
            return ok

    def _save_atomic_unlocked(self) -> bool:
        """
        Saves designated final workbook atomically with freeze panes removed.

        Integrity Guarantees:
        1. No arbitrary file-size thresholds (strictly non-empty + structural checks).
        2. Dual-stage validation: ZIP package integrity check followed by openpyxl read-only load.
        3. Collision-resistant temp/rescue naming (UUID4 + PID + nanosecond timestamp).
        4. Retries exclusively genuine transient Windows file-lock errors (WinError 32, 33, and verified writable WinError 5).
           Fails immediately on permanent errors (disk full, invalid path, bad permissions).
        5. Strict Fail-Closed fsync: commits buffers to physical media before replacement.
        6. Meaningful post-commit integrity check (destination presence, size parity, temp unlinked).
        7. Preserves previous workbook bit-for-bit on any save or replace failure.
        8. Returns True only upon verified commit; returns False on any failure.
        """
        clear_freeze_and_splits(self.wb)

        dest_abs = os.path.abspath(self.output_path)
        dest_dir = os.path.dirname(dest_abs)
        os.makedirs(dest_dir, exist_ok=True)

        pid = os.getpid()
        ns_ts = time.time_ns()
        rand_token = uuid.uuid4().hex[:12]
        tmp_path = os.path.join(dest_dir, f".tmp_task2_{pid}_{ns_ts}_{rand_token}.xlsx")

        try:
            # 1. Serialize in-memory workbook to temporary file on disk
            self.wb.save(tmp_path)

            # 2. Stage 1 Validation: Non-empty file check
            if not os.path.exists(tmp_path):
                print(f"[Task2ExcelEngine] Save failed: Temporary file not created: {tmp_path}")
                return False

            tmp_size = os.path.getsize(tmp_path)
            if tmp_size <= 0:
                print(f"[Task2ExcelEngine] Save rejected: Temporary file is 0 bytes: {tmp_path}")
                self._safe_remove_tmp(tmp_path)
                return False

            # Stage 2 Validation: ZIP archive package integrity
            if not zipfile.is_zipfile(tmp_path):
                print("[Task2ExcelEngine] Save rejected: Temporary file is not a valid ZIP archive")
                self._safe_remove_tmp(tmp_path)
                return False

            with zipfile.ZipFile(tmp_path, "r") as zf:
                bad_entry = zf.testzip()
                if bad_entry is not None:
                    print(f"[Task2ExcelEngine] Save rejected: Corrupt ZIP entry in temporary file: {bad_entry}")
                    self._safe_remove_tmp(tmp_path)
                    return False

                names = set(zf.namelist())
                if "[Content_Types].xml" not in names or "xl/workbook.xml" not in names:
                    print("[Task2ExcelEngine] Save rejected: Archive missing core workbook XML structures")
                    self._safe_remove_tmp(tmp_path)
                    return False

            # Stage 3 Validation: openpyxl read-only structural validation
            try:
                val_wb = openpyxl.load_workbook(tmp_path, read_only=True, data_only=False)
                parsed_sheets = val_wb.sheetnames
                val_wb.close()
                if not parsed_sheets:
                    print("[Task2ExcelEngine] Save rejected: Workbook contains zero worksheets")
                    self._safe_remove_tmp(tmp_path)
                    return False
            except Exception as parse_err:
                print(f"[Task2ExcelEngine] Save rejected: openpyxl failed to load generated workbook: {parse_err}")
                self._safe_remove_tmp(tmp_path)
                return False

            # 3. Physical Storage Durability Barrier: Strict Fail-Closed
            try:
                with open(tmp_path, "rb+") as f:
                    f.flush()
                    os.fsync(f.fileno())
            except Exception as fsync_err:
                print(f"[Task2ExcelEngine] Save aborted: Physical storage flush (fsync) failed: {fsync_err}")
                self._safe_remove_tmp(tmp_path)
                return False

            # 4. Atomic replacement with classified transient lock retry
            backoff_intervals = [0.2, 0.4, 0.6, 0.8, 1.0, 1.5, 2.0, 2.5]
            committed = False

            for attempt, delay in enumerate(backoff_intervals, 1):
                try:
                    os.replace(tmp_path, dest_abs)
                    committed = True
                    break
                except (PermissionError, OSError) as lock_err:
                    if self._is_transient_windows_lock(lock_err, dest_abs):
                        winerror = getattr(lock_err, "winerror", None)
                        print(f"[Task2ExcelEngine] Transient lock (attempt {attempt}/{len(backoff_intervals)}) [WinError {winerror}]. Retrying in {delay}s...")
                        time.sleep(delay)
                    else:
                        print(f"[Task2ExcelEngine] Permanent OS error detected during replacement [WinError {getattr(lock_err, 'winerror', None)}]: {lock_err}. Aborting immediately.")
                        break

            # 5. Post-replacement destination integrity check
            if committed:
                if not os.path.exists(dest_abs):
                    print(f"[Task2ExcelEngine] Post-save verification failed: Destination does not exist: {dest_abs}")
                    return False

                dest_size = os.path.getsize(dest_abs)
                if dest_size != tmp_size:
                    print(f"[Task2ExcelEngine] Post-save verification failed: Size mismatch (expected {tmp_size}, found {dest_size})")
                    return False

                if os.path.exists(tmp_path):
                    self._safe_remove_tmp(tmp_path)

                print(f"[Task2ExcelEngine] Designated final workbook verified and committed: {dest_abs} ({dest_size} bytes)")
                return True
            else:
                # Replacement failed: Preserve temporary file as collision-resistant rescue backup
                rescue_path = os.path.join(dest_dir, f"RESCUE_TASK2_{pid}_{ns_ts}_{rand_token}.xlsx")
                try:
                    os.replace(tmp_path, rescue_path)
                    print(f"[Task2ExcelEngine] CRITICAL: Destination locked. Rescue copy preserved at: {rescue_path}")
                except Exception:
                    pass
                print(f"[Task2ExcelEngine] Save failed: Previous workbook at {dest_abs} preserved intact.")
                return False

        except Exception as e:
            print(f"[Task2ExcelEngine] Unexpected exception during atomic save: {e}")
            self._safe_remove_tmp(tmp_path)
            return False
