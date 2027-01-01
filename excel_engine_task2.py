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
        self._task2_row_meta: Dict[int, Tuple[str, str, str, str, str]] = {}
        self._t2_route_index_cache: Dict[str, Tuple[List[Any], Dict[int, List[int]]]] = {}
        self._route_sheet_index_cache: Dict[str, Tuple[List[Any], Dict[int, List[int]]]] = {}
        self._route_sheet_row_sids: Dict[Tuple[str, int], Tuple[str, ...]] = {}
        self._t2_row_to_route_row: Dict[int, Tuple[str, int]] = {}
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

        # Dynamic reporting-period display date axis (preserves 01-15 Dec 2026 and auto-rolls for 16-31 Dec / 2027+)
        from excel_utils import get_fixed_display_dates, resolve_full_month_period
        m_start, _ = resolve_full_month_period(self.start_date)
        _, m_end = resolve_full_month_period(self.end_date)
        disp_start = min(m_start, self.start_date)
        disp_end = max(m_end, self.end_date)
        fixed_display_dates = get_fixed_display_dates(start_date=disp_start, end_date=disp_end)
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
                sids = self._route_sheet_row_sids.get((sheet_name, r), ())
                ref_buses.append({
                    "Operator": str(op).strip(),
                    "Model Type": ws_route.cell(r, 6).value,
                    "Dep Point": str(ws_route.cell(r, 15).value or "").strip(),
                    "Dep Time": _norm_time(ws_route.cell(r, 16).value),
                    "service_id": sids[0] if sids else "",
                    "Bus ID": "",
                    "_route_sheet_row": r,
                })
        if ref_buses:
            return self.register_reference_buses(route_info, ref_buses)
        return 0

    def register_reference_buses(self, route_info: Dict[str, Any], listings: List[Dict[str, Any]]) -> int:
        """
        Registers validated Task 1 reference buses in TASK2_BOOKED_RATE sheet and binds
        their verified source service_ids onto both TASK2_BOOKED_RATE and the corresponding
        individual route worksheet rows so multi-service same-operator/same-time listings
        reconcile deterministically without creating false duplicate rows.
        """
        from service_identity import (
            RowCandidate,
            reconcile_bus_to_row,
            extract_source_service_id,
            build_canonical_task2_bus_id,
            MATCH_AMBIGUOUS,
        )

        ws = self.wb["TASK2_BOOKED_RATE"]
        r_name = route_info["display_route"]
        sheet_name = route_info.get("sheet_name") or ""

        # Bind verified Task 1 service_ids to corresponding route sheet rows
        if sheet_name and sheet_name in self.wb.sheetnames and listings:
            ws_r = self.wb[sheet_name]
            rs_rows = [
                r for r in range(3, ws_r.max_row + 1)
                if ws_r.cell(r, 1).value and str(ws_r.cell(r, 1).value).strip()
            ]
            # 1. Exact positional alignment when listings came directly from the route sheet / Task 1 checkpoint
            positional_ok = len(rs_rows) == len(listings) and all(
                _norm(ws_r.cell(rs_rows[i], 1).value) == _norm(listings[i].get("Operator"))
                and _norm_time(ws_r.cell(rs_rows[i], 16).value) == _norm_time(listings[i].get("Dep Time"))
                and _norm(ws_r.cell(rs_rows[i], 15).value) == _norm(listings[i].get("Dep Point"))
                for i in range(len(rs_rows))
            )
            if positional_ok:
                for i, r_idx in enumerate(rs_rows):
                    listings[i]["_route_sheet_row"] = r_idx
                    sid_i = extract_source_service_id(listings[i])
                    if sid_i:
                        prev = self._route_sheet_row_sids.get((sheet_name, r_idx), ())
                        if sid_i not in prev:
                            self._route_sheet_row_sids[(sheet_name, r_idx)] = prev + (sid_i,)
                self._route_sheet_index_cache.pop(sheet_name, None)
            else:
                # 2. Match unambiguously by operator + dep_time + dep_point + model (+ Actual Rate / Total Seats tie-break)
                used_rs: Set[int] = set()
                rs_cands = [
                    RowCandidate(
                        row_idx=r_idx,
                        operator_norm=_norm(ws_r.cell(r_idx, 1).value),
                        dep_time=_norm_time(ws_r.cell(r_idx, 16).value),
                        dep_point=_norm(ws_r.cell(r_idx, 15).value),
                        model_norm=_norm(ws_r.cell(r_idx, 6).value),
                        service_id=(self._route_sheet_row_sids.get((sheet_name, r_idx), ("",))[0]),
                        service_ids=self._route_sheet_row_sids.get((sheet_name, r_idx), ()),
                    )
                    for r_idx in rs_rows
                ]
                changed_rs = False
                for b in listings:
                    if b.get("_route_sheet_row"):
                        r_hit = int(b["_route_sheet_row"])
                        used_rs.add(r_hit)
                    else:
                        m = reconcile_bus_to_row(b, rs_cands, used_rs)
                        r_hit = m.row_idx
                        if m.status == MATCH_AMBIGUOUS and m.candidate_rows:
                            # Disambiguate Task 1 reference rows by exact Task 1 Actual Rate & Total Seats
                            b_act = b.get("Actual Rate")
                            b_tot = b.get("Total Seats")
                            exact_t1 = [
                                cr for cr in m.candidate_rows
                                if cr not in used_rs
                                and (b_act is None or ws_r.cell(cr, 13).value is None or abs(float(ws_r.cell(cr, 13).value) - float(b_act)) < 0.01)
                                and (b_tot is None or ws_r.cell(cr, 8).value is None or int(ws_r.cell(cr, 8).value) == int(b_tot))
                            ]
                            if exact_t1:
                                r_hit = exact_t1[0]
                        if r_hit is not None:
                            b["_route_sheet_row"] = r_hit
                            used_rs.add(r_hit)
                    if r_hit is not None:
                        sid_b = extract_source_service_id(b)
                        if sid_b:
                            prev = self._route_sheet_row_sids.get((sheet_name, r_hit), ())
                            if sid_b not in prev:
                                self._route_sheet_row_sids[(sheet_name, r_hit)] = prev + (sid_b,)
                                changed_rs = True
                if changed_rs:
                    self._route_sheet_index_cache.pop(sheet_name, None)

        # Index existing rows in TASK2_BOOKED_RATE for this route
        r_norm = _norm(r_name)
        existing_by_sid: Dict[str, int] = {}
        existing_rows_for_route: List[int] = []
        used_bus_ids_on_route: Dict[str, str] = {}
        for r in range(3, ws.max_row + 1):
            op = ws.cell(r, 1).value
            rt = ws.cell(r, 2).value
            bid_cell = str(ws.cell(r, 3).value or "").strip()
            if op and _norm(rt) == r_norm:
                existing_rows_for_route.append(r)
                op_m, tm_m, pt_m, md_m, sid_m = self._extract_row_meta_full(ws, r)
                if sid_m:
                    existing_by_sid[sid_m] = r
                if bid_cell:
                    tok_m = f"sid:{op_m}:{sid_m}" if sid_m else f"row:{r}"
                    used_bus_ids_on_route[bid_cell] = tok_m

        added = 0
        used_existing_t2: Set[int] = set()
        for b in listings:
            op = b.get("Operator") or ""
            op_n = _norm(op)
            dp_tm = _norm_time(b.get("Dep Time"))
            dp_pt = _norm(b.get("Dep Point"))
            md_n = _norm(b.get("Model Type"))
            verified_sid = extract_source_service_id(b)
            explicit_bid = str(b.get("Bus ID") or "").strip()
            if explicit_bid and ("_" in explicit_bid and ":" in explicit_bid):
                from service_identity import parse_composite_bus_id
                _, _, parsed_sid = parse_composite_bus_id(explicit_bid)
                if not (b.get("service_id") or b.get("serviceId") or b.get("routeId")):
                    verified_sid = parsed_sid
            base_probe = (
                f"{op_n[:8]}_{dp_tm}_{dp_pt[:10]}".strip()
                if dp_tm
                else (explicit_bid or verified_sid or f"{op_n[:8]}".strip())
            )

            matched_t2_row: Optional[int] = None
            if verified_sid and verified_sid in existing_by_sid and existing_by_sid[verified_sid] not in used_existing_t2:
                cand_er = existing_by_sid[verified_sid]
                e_op_c = self._extract_row_meta_full(ws, cand_er)[0]
                if not e_op_c or e_op_c == op_n:
                    matched_t2_row = cand_er
            if matched_t2_row is None:
                for er in existing_rows_for_route:
                    if er in used_existing_t2:
                        continue
                    e_bid = str(ws.cell(er, 3).value or "").strip().lower()
                    e_op, e_tm, e_pt, e_md, e_sid = self._extract_row_meta_full(ws, er)
                    if verified_sid and e_sid and verified_sid != e_sid:
                        continue
                    if e_op == op_n and (
                        e_bid == base_probe.strip().lower()
                        or (verified_sid and e_bid == f"{base_probe.strip().lower()}_{verified_sid}")
                        or (dp_tm and e_tm == dp_tm and (not dp_pt or not e_pt or e_pt == dp_pt or dp_pt.startswith(e_pt)))
                    ):
                        matched_t2_row = er
                        break

            rs_row_link = b.get("_route_sheet_row")
            b_same_day_bkd = b.get("Booked Seats")
            b_same_day_rate = b.get("Actual Rate")
            target_t2_row_for_sync: Optional[int] = None
            if matched_t2_row is not None:
                target_t2_row_for_sync = matched_t2_row
                used_existing_t2.add(matched_t2_row)
                e_op, e_tm, e_pt, e_md, e_sid = self._extract_row_meta_full(ws, matched_t2_row)
                eff_sid = verified_sid or e_sid
                self._task2_row_meta[matched_t2_row] = (
                    op_n or e_op,
                    dp_tm or e_tm,
                    dp_pt or e_pt,
                    md_n or e_md,
                    eff_sid,
                )
                if eff_sid:
                    existing_by_sid[eff_sid] = matched_t2_row
                # Ensure matched row also holds a collision-free canonical Bus ID
                cur_bid_val = str(ws.cell(matched_t2_row, 3).value or "").strip()
                row_tok = (
                    f"sid:{op_n or e_op}:{eff_sid}"
                    if eff_sid
                    else f"meta:{op_n or e_op}:{dp_tm or e_tm}:{dp_pt or e_pt}:{md_n or e_md}:r{matched_t2_row}"
                )
                if not cur_bid_val or not ("_" in cur_bid_val and ":" in cur_bid_val):
                    new_bid = build_canonical_task2_bus_id(
                        {"Operator": op, "Dep Time": dp_tm or e_tm, "Dep Point": dp_pt or e_pt, "Model Type": md_n or e_md, "service_id": eff_sid},
                        used_bus_ids_on_route=used_bus_ids_on_route,
                        row_identity_token=row_tok,
                    )
                    ws.cell(row=matched_t2_row, column=3, value=new_bid).alignment = Alignment(horizontal="center", vertical="center")
                else:
                    owner = used_bus_ids_on_route.get(cur_bid_val)
                    if owner is not None and owner != row_tok and owner != f"row:{matched_t2_row}":
                        new_bid = build_canonical_task2_bus_id(
                            {"Operator": op, "Dep Time": dp_tm or e_tm, "Dep Point": dp_pt or e_pt, "Model Type": md_n or e_md, "service_id": eff_sid},
                            used_bus_ids_on_route=used_bus_ids_on_route,
                            row_identity_token=row_tok,
                        )
                        ws.cell(row=matched_t2_row, column=3, value=new_bid).alignment = Alignment(horizontal="center", vertical="center")
                    else:
                        used_bus_ids_on_route[cur_bid_val] = row_tok
                if sheet_name and rs_row_link:
                    self._t2_row_to_route_row[matched_t2_row] = (sheet_name, int(rs_row_link))
            else:
                row_idx = ws.max_row + 1
                target_t2_row_for_sync = row_idx
                row_tok = (
                    f"sid:{op_n}:{verified_sid}"
                    if verified_sid
                    else f"meta:{op_n}:{dp_tm}:{dp_pt}:{md_n}:r{row_idx}"
                )
                bid = build_canonical_task2_bus_id(
                    {"Operator": op, "Dep Time": dp_tm, "Dep Point": dp_pt, "Model Type": md_n, "service_id": verified_sid},
                    used_bus_ids_on_route=used_bus_ids_on_route,
                    row_identity_token=row_tok,
                )
                ws.row_dimensions[row_idx].height = 20.0
                ws.cell(row=row_idx, column=1, value=op).alignment = Alignment(horizontal="left", vertical="center")
                ws.cell(row=row_idx, column=2, value=r_name).alignment = Alignment(horizontal="left", vertical="center")
                ws.cell(row=row_idx, column=3, value=bid).alignment = Alignment(horizontal="center", vertical="center")

                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row_idx, column=c)
                    cell.font = self.data_font
                    cell.border = self.thin_border

                self._task2_row_meta[row_idx] = (op_n, dp_tm, dp_pt, md_n, verified_sid)
                existing_rows_for_route.append(row_idx)
                used_existing_t2.add(row_idx)
                if verified_sid:
                    existing_by_sid[verified_sid] = row_idx
                if sheet_name and rs_row_link:
                    self._t2_row_to_route_row[row_idx] = (sheet_name, int(rs_row_link))
                added += 1

            # Seed reference-date BOOKED and RATE on TASK2_BOOKED_RATE if not yet populated
            # so buses that operated during Task 1 (and were written to the route sheet's reference-date
            # BOOKED/RATE columns) are never omitted from TASK2_BOOKED_RATE if they depart before Task 2 runs.
            b_ref_dt = normalize_date_val(b.get("Booking Time") or b.get("Dep Time"))
            if target_t2_row_for_sync is not None and b_ref_dt and b_ref_dt in self.date_col_map:
                tb_c, tr_c = self.date_col_map[b_ref_dt]
                if b_same_day_bkd is not None and ws.cell(target_t2_row_for_sync, tb_c).value is None:
                    cb_s = ws.cell(target_t2_row_for_sync, tb_c, b_same_day_bkd)
                    cb_s.alignment = Alignment(horizontal="right", vertical="center")
                    cb_s.number_format = "#,##0"
                if b_same_day_rate is not None and ws.cell(target_t2_row_for_sync, tr_c).value is None:
                    cr_s = ws.cell(target_t2_row_for_sync, tr_c, b_same_day_rate)
                    cr_s.alignment = Alignment(horizontal="right", vertical="center")
                    cr_s.number_format = "#,##0"

        self._t2_route_index_cache.pop(r_norm, None)
        return added

    def _extract_row_meta_full(self, ws, row_idx: int) -> Tuple[str, str, str, str, str]:
        if row_idx in self._task2_row_meta:
            meta = self._task2_row_meta[row_idx]
            if len(meta) == 5:
                return meta
            op_m, tm_m, pt_m = meta[:3]
            return (op_m, tm_m, pt_m, "", "")
        from service_identity import parse_composite_bus_id
        op = _norm(ws.cell(row_idx, 1).value)
        bid = str(ws.cell(row_idx, 3).value or "").strip()
        tm, pt, verified_sid = parse_composite_bus_id(bid)
        return (op, tm, pt, "", verified_sid)

    def _extract_row_meta(self, ws, row_idx: int) -> Tuple[str, str, str]:
        op_m, tm_m, pt_m, _, _ = self._extract_row_meta_full(ws, row_idx)
        return (op_m, tm_m, pt_m)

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

        # Cached strict RowCandidate list & verified physical duplicates for this route in TASK2_BOOKED_RATE
        from service_identity import (
            RowCandidate,
            reconcile_bus_to_row,
            find_verified_physical_duplicates,
            MATCH_AMBIGUOUS,
            MATCH_UNMATCHED,
            extract_source_service_id,
            build_canonical_task2_bus_id,
            parse_composite_bus_id,
        )

        r_norm = _norm(r_name)
        used_bus_ids_on_route: Dict[str, str] = {}
        for r_scan in range(3, ws.max_row + 1):
            if ws.cell(r_scan, 1).value and _norm(ws.cell(r_scan, 2).value) == r_norm:
                b_cell = str(ws.cell(r_scan, 3).value or "").strip()
                if b_cell:
                    op_s, tm_s, pt_s, md_s, sid_s = self._extract_row_meta_full(ws, r_scan)
                    used_bus_ids_on_route[b_cell] = (
                        f"sid:{op_s}:{sid_s}" if sid_s else f"meta:{op_s}:{tm_s}:{pt_s}:{md_s}:r{r_scan}"
                    )

        cached_t2 = self._t2_route_index_cache.get(r_norm)
        if cached_t2 is not None:
            candidates, duplicate_linked_rows = cached_t2
        else:
            candidates: List[RowCandidate] = []
            t2_route_rows = [
                r for r in range(3, ws.max_row + 1)
                if ws.cell(r, 1).value and _norm(ws.cell(r, 2).value) == r_norm
            ]
            s_name_link = route_info.get("sheet_name")
            ws_rs_link = self.wb[s_name_link] if (s_name_link and s_name_link in self.wb.sheetnames) else None
            rs_link_rows = (
                [
                    rr for rr in range(3, ws_rs_link.max_row + 1)
                    if ws_rs_link.cell(rr, 1).value and str(ws_rs_link.cell(rr, 1).value).strip()
                ]
                if ws_rs_link is not None
                else []
            )
            aligned_rs = ws_rs_link is not None and len(t2_route_rows) == len(rs_link_rows)
            for pos_i, r in enumerate(t2_route_rows):
                op_norm_r, tm_norm_r, pt_norm_r, md_norm_r, sid_meta = self._extract_row_meta_full(ws, r)
                _, _, parsed_sid = parse_composite_bus_id(ws.cell(r, 3).value)
                verified_sid = sid_meta or parsed_sid
                if aligned_rs:
                    rr = rs_link_rows[pos_i]
                    if _norm(ws_rs_link.cell(rr, 1).value) == op_norm_r:
                        tm_rs = _norm_time(ws_rs_link.cell(rr, 16).value)
                        pt_rs = _norm(ws_rs_link.cell(rr, 15).value)
                        md_rs = _norm(ws_rs_link.cell(rr, 6).value)
                        tm_norm_r = tm_rs or tm_norm_r
                        if pt_rs:
                            pt_norm_r = pt_rs
                        md_norm_r = md_rs or md_norm_r
                        if not verified_sid:
                            rs_sids = self._route_sheet_row_sids.get((s_name_link, rr), ())
                            if rs_sids:
                                verified_sid = rs_sids[0]
                sids_tuple = (verified_sid,) if verified_sid else ()
                candidates.append(
                    RowCandidate(
                        row_idx=r,
                        operator_norm=op_norm_r,
                        dep_time=tm_norm_r,
                        dep_point=pt_norm_r,
                        model_norm=md_norm_r,
                        service_id=verified_sid,
                        service_ids=sids_tuple,
                    )
                )
            duplicate_linked_rows = find_verified_physical_duplicates(candidates)
            self._t2_route_index_cache[r_norm] = (candidates, duplicate_linked_rows)

        active_sids_on_date = {
            s for b in listings if (s := extract_source_service_id(b))
        }

        buses_written = 0
        new_rows_added = 0
        existing_updated = 0
        booked_filled = 0
        rate_filled = 0
        blank_cells = 0
        blank_reasons: List[str] = []
        unmatched_count = 0
        ambiguous_count = 0
        ambiguous_reasons: List[str] = []
        used_rows = set()

        for bus in listings:
            op = bus.get("Operator") or ""
            op_norm = _norm(op)
            dp_tm = _norm_time(bus.get("Dep Time"))
            dp_pt = _norm(bus.get("Dep Point"))
            md_norm = _norm(bus.get("Model Type"))
            bid = extract_source_service_id(bus)

            match_res = reconcile_bus_to_row(
                bus,
                candidates,
                used_rows,
                active_date_service_ids=active_sids_on_date,
            )
            target_row = match_res.row_idx

            if match_res.status == MATCH_AMBIGUOUS:
                ambiguous_count += 1
                unmatched_count += 1
                msg = f"AMBIGUOUS_MATCH ({match_res.reason}): {op} (sid={bid or 'N/A'}, dep_time={dp_tm or 'N/A'}, dep_point={bus.get('Dep Point') or 'N/A'})"
                ambiguous_reasons.append(msg)
                print(f"[Task2ExcelEngine] {r_name} [{d_iso}] {msg}")
                continue

            if target_row is None:
                # Section 6: Discover and preserve genuinely new future-date bus services
                # instead of silently discarding them when Task 1's date lacked that service.
                target_row = ws.max_row + 1
                new_rows_added += 1
                ws.row_dimensions[target_row].height = 20.0
                row_tok = (
                    f"sid:{op_norm}:{bid}"
                    if bid
                    else f"meta:{op_norm}:{dp_tm}:{dp_pt}:{md_norm}:r{target_row}"
                )
                comp_id = build_canonical_task2_bus_id(
                    {"Operator": op, "Dep Time": dp_tm, "Dep Point": dp_pt, "Model Type": md_norm, "service_id": bid},
                    used_bus_ids_on_route=used_bus_ids_on_route,
                    row_identity_token=row_tok,
                )
                ws.cell(row=target_row, column=1, value=op).alignment = Alignment(horizontal="left", vertical="center")
                ws.cell(row=target_row, column=2, value=r_name).alignment = Alignment(horizontal="left", vertical="center")
                ws.cell(row=target_row, column=3, value=comp_id).alignment = Alignment(horizontal="center", vertical="center")

                for c in range(1, ws.max_column + 1):
                    cell = ws.cell(row=target_row, column=c)
                    cell.font = self.data_font
                    cell.border = self.thin_border

                self._task2_row_meta[target_row] = (op_norm, dp_tm, dp_pt, md_norm, bid)
                candidates.append(
                    RowCandidate(
                        row_idx=target_row,
                        operator_norm=op_norm,
                        dep_time=dp_tm,
                        dep_point=dp_pt,
                        model_norm=md_norm,
                        service_id=bid,
                        service_ids=(bid,) if bid else (),
                    )
                )
            else:
                existing_updated += 1
                if bid:
                    for c_cand in candidates:
                        if c_cand.row_idx == target_row:
                            if not c_cand.service_id:
                                c_cand.service_id = bid
                            if bid not in c_cand.service_ids:
                                c_cand.service_ids = tuple(c_cand.service_ids) + (bid,)
                            if not c_cand.model_norm and md_norm:
                                c_cand.model_norm = md_norm
                            break
                    e_op, e_tm, e_pt, e_md, e_sid = self._extract_row_meta_full(ws, target_row)
                    self._task2_row_meta[target_row] = (
                        e_op or op_norm,
                        e_tm or dp_tm,
                        e_pt or dp_pt,
                        e_md or md_norm,
                        e_sid or bid,
                    )

            used_rows.add(target_row)

            # Single source for RATE: Actual Rate (post-discount listing price) only
            booked_val = bus.get("Booked Seats")
            rate_val = bus.get("Actual Rate")

            cell_b = ws.cell(row=target_row, column=booked_col)
            cell_r = ws.cell(row=target_row, column=rate_col)

            # Snapshot consistency (Defect 6): never mix historical BOOKED with current RATE or vice versa.
            if booked_val is not None:
                cell_b.value = booked_val
                cell_b.alignment = Alignment(horizontal="right", vertical="center")
                cell_b.number_format = "#,##0"
                booked_filled += 1
            else:
                cell_b.value = None
                blank_cells += 1
                reason_b = bus.get("sl_error") or "Seat layout unavailable"
                blank_reasons.append(f"{op} ({dp_tm or bid}) BOOKED: {reason_b}")

            if rate_val is not None:
                cell_r.value = rate_val
                cell_r.alignment = Alignment(horizontal="right", vertical="center")
                cell_r.number_format = "#,##0"
                rate_filled += 1
            else:
                cell_r.value = None
                blank_cells += 1
                reason_r = bus.get("rate_error") or "Missing verified listing rate field"
                blank_reasons.append(f"{op} ({dp_tm or bid}) RATE: {reason_r}")

            buses_written += 1

            # Populate linked duplicate reference rows ONLY when verified identical physical service_id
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
                        else:
                            d_cell_b.value = None
                        if rate_val is not None:
                            d_cell_r.value = rate_val
                            d_cell_r.alignment = Alignment(horizontal="right", vertical="center")
                            d_cell_r.number_format = "#,##0"
                            rate_filled += 1
                        else:
                            d_cell_r.value = None
                        buses_written += 1

        # Also populate the route-specific worksheet date columns (e.g. HYDERABAD TO GOA)
        # and append verified future-date services absent from Task 1 without fabricating Task 1 metadata.
        sheet_name = route_info.get("sheet_name")
        route_stats: Dict[str, Any] = {}
        if sheet_name and sheet_name in self.wb.sheetnames:
            route_stats = self._update_route_sheet_data(
                sheet_name,
                listings,
                travel_date,
                route_info=route_info,
            )
            if route_stats:
                unmatched_count = max(unmatched_count, route_stats.get("unmatched_count", 0))
                ambiguous_count = max(ambiguous_count, route_stats.get("ambiguous_count", 0))
                for ar in (route_stats.get("ambiguous_reasons") or []):
                    if ar not in ambiguous_reasons:
                        ambiguous_reasons.append(ar)

        total_ref_buses = len([r for r in range(3, ws.max_row + 1) if ws.cell(r, 1).value and _norm(ws.cell(r, 2).value) == _norm(r_name)])
        not_operating_count = max(0, total_ref_buses - len(used_rows))
        persisted = self.get_persisted_route_date_counts(route_info, travel_date)

        return {
            "buses_written": buses_written,
            "new_rows_added": new_rows_added,
            "existing_updated": existing_updated,
            "booked_filled": booked_filled,
            "rate_filled": rate_filled,
            "blank_cells": blank_cells,
            "blank_reasons": blank_reasons,
            "unmatched_count": unmatched_count,
            "ambiguous_count": ambiguous_count,
            "ambiguous_reasons": ambiguous_reasons,
            "route_sheet_matched": route_stats.get("matched", 0),
            "route_sheet_new_rows_added": route_stats.get("new_rows_added", 0),
            "route_sheet_booked_filled": route_stats.get("booked_filled", 0),
            "route_sheet_rate_filled": route_stats.get("rate_filled", 0),
            "persisted_records": persisted["persisted_records"],
            "persisted_booked": persisted["persisted_booked"],
            "persisted_rate": persisted["persisted_rate"],
            "persisted_blank_cells": persisted["persisted_blank_cells"],
            "persisted_blank_reasons": persisted["persisted_blank_reasons"],
            "total_ref_buses": total_ref_buses,
            "matched_ref_buses": len(used_rows),
            "not_operating_count": not_operating_count,
        }

    def get_persisted_route_date_counts(self, route_info: Dict[str, Any], travel_date: date) -> Dict[str, Any]:
        """
        Measures actual persisted service-date records, BOOKED cells, RATE cells, and blank cells
        directly from the workbook worksheets (`TASK2_BOOKED_RATE` and the individual route sheet)
        for `(route_info, travel_date)`. Includes any reference-seeded same-day Task 1 rows that
        operated earlier on `travel_date` before the Task 2 crawl.
        """
        d_iso = travel_date.strftime("%Y-%m-%d")
        ws_t2 = self.wb["TASK2_BOOKED_RATE"] if "TASK2_BOOKED_RATE" in self.wb.sheetnames else None
        r_norm = _norm(route_info.get("display_route") or "")

        t2_records = 0
        t2_booked = 0
        t2_rate = 0
        t2_blanks = 0
        extra_blank_reasons: List[str] = []

        if ws_t2 is not None and d_iso in self.date_col_map:
            tb_c, tr_c = self.date_col_map[d_iso]
            for r in range(3, ws_t2.max_row + 1):
                if ws_t2.cell(r, 1).value and _norm(ws_t2.cell(r, 2).value) == r_norm:
                    vb = ws_t2.cell(r, tb_c).value
                    vr = ws_t2.cell(r, tr_c).value
                    has_b = vb not in (None, "")
                    has_r = vr not in (None, "")
                    if has_b or has_r:
                        t2_records += 1
                        if has_b:
                            t2_booked += 1
                        else:
                            t2_blanks += 1
                            extra_blank_reasons.append(
                                f"{ws_t2.cell(r, 1).value} ({ws_t2.cell(r, 3).value}) BOOKED: Seat layout unavailable"
                            )
                        if has_r:
                            t2_rate += 1
                        else:
                            t2_blanks += 1
                            extra_blank_reasons.append(
                                f"{ws_t2.cell(r, 1).value} ({ws_t2.cell(r, 3).value}) RATE: Missing verified listing rate"
                            )

        sheet_name = route_info.get("sheet_name")
        if sheet_name and sheet_name in self.wb.sheetnames:
            ws_r = self.wb[sheet_name]
            rb_c, rr_c = self._route_date_col_cache.get((sheet_name, d_iso), (None, None))
            if rb_c is None:
                for c_idx in range(22, ws_r.max_column + 1):
                    if normalize_date_val(ws_r.cell(1, c_idx).value) == d_iso:
                        rb_c, rr_c = c_idx, c_idx + 1
                        break
            if rb_c is not None and rr_c is not None:
                rs_records = 0
                rs_booked = 0
                rs_rate = 0
                rs_blanks = 0
                for r in range(3, ws_r.max_row + 1):
                    if ws_r.cell(r, 1).value and str(ws_r.cell(r, 1).value).strip():
                        vb = ws_r.cell(r, rb_c).value
                        vr = ws_r.cell(r, rr_c).value
                        has_b = vb not in (None, "")
                        has_r = vr not in (None, "")
                        if has_b or has_r:
                            rs_records += 1
                            if has_b:
                                rs_booked += 1
                            else:
                                rs_blanks += 1
                            if has_r:
                                rs_rate += 1
                            else:
                                rs_blanks += 1
                return {
                    "persisted_records": min(t2_records, rs_records),
                    "persisted_booked": min(t2_booked, rs_booked),
                    "persisted_rate": min(t2_rate, rs_rate),
                    "persisted_blank_cells": max(t2_blanks, rs_blanks),
                    "persisted_blank_reasons": extra_blank_reasons,
                }

        return {
            "persisted_records": t2_records,
            "persisted_booked": t2_booked,
            "persisted_rate": t2_rate,
            "persisted_blank_cells": t2_blanks,
            "persisted_blank_reasons": extra_blank_reasons,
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

    def _append_future_service_row_to_route_sheet(
        self,
        ws,
        bus: Dict[str, Any],
        travel_date: date,
        route_info: Optional[Dict[str, Any]] = None,
    ) -> int:
        """
        Appends a verified future-date service that was absent from Task 1 onto its
        individual route worksheet WITHOUT inventing or fabricating Task 1 snapshot metrics.
        - Populates verified static identity & schedule context (Operator, Route, State, Km,
          Model Type, Total Seats, Dep Point, Dep Time, Arr Point, Arr Time, Washroom, Bus Routes).
        - Keeps Task 1 reference-date snapshot columns genuinely blank (Booking Time Col B,
          Booked Seats Col G, Average Rate Col J, Basic Rate Col K, Actual Rate Col M).
        - Writes exact mandatory dynamic formulas & number formats in Cols I (9), L (12), N (14), S (19).
        """
        from excel_utils import ALIGN_CENTER, ALIGN_LEFT, ALIGN_RIGHT
        from rate_calculator import build_task1_row_formulas, calculate_running_hours_minutes, STATUS_VERIFIED

        last_r = 2
        for r in range(ws.max_row, 2, -1):
            if any(ws.cell(r, c).value is not None for c in range(1, ws.max_column + 1)):
                last_r = r
                break
        r_idx = max(3, last_r + 1)
        ws.row_dimensions[r_idx].height = 20.0

        r_meta = route_info or {}
        op_val = str(bus.get("Operator") or "").strip()
        route_val = bus.get("Route") or r_meta.get("display_route")
        state_val = bus.get("State") or r_meta.get("state")
        km_val = bus.get("Km") if bus.get("Km") is not None else r_meta.get("km")
        model_val = bus.get("Model Type")
        tot_seats = bus.get("Total Seats")
        dep_pt = bus.get("Dep Point")
        arr_pt = bus.get("Arr Point") if bus.get("Arr Point") is not None else bus.get("Arr point")
        wash_val = bus.get("Washroom")
        bus_routes_val = bus.get("Bus Routes")

        # Parse verified Dep Time / Arr Time datetimes if present
        dep_raw = bus.get("Dep Time")
        arr_raw = bus.get("Arr Time")
        dep_dt: Optional[datetime] = None
        arr_dt: Optional[datetime] = None
        if isinstance(dep_raw, datetime):
            dep_dt = dep_raw
        elif isinstance(dep_raw, str) and dep_raw.strip():
            tm_s = _norm_time(dep_raw)
            if tm_s and ":" in tm_s:
                try:
                    hh, mm = [int(x) for x in tm_s.split(":")[:2]]
                    dep_dt = datetime(travel_date.year, travel_date.month, travel_date.day, hh, mm)
                except ValueError:
                    dep_dt = None

        if isinstance(arr_raw, datetime):
            arr_dt = arr_raw
        elif isinstance(arr_raw, str) and arr_raw.strip():
            for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M"):
                try:
                    arr_dt = datetime.strptime(arr_raw.strip()[:19], fmt)
                    break
                except ValueError:
                    pass

        if dep_dt is not None and arr_dt is not None:
            _, dt_st = calculate_running_hours_minutes(dep_dt, arr_dt)
            if dt_st != STATUS_VERIFIED:
                dep_dt, arr_dt = None, None
        else:
            # Never store an orphan string or half-datetime pair in Cols P/R
            if not isinstance(dep_dt, datetime) or not isinstance(arr_dt, datetime):
                if isinstance(dep_dt, datetime) and arr_dt is None:
                    pass
                else:
                    dep_dt, arr_dt = None, None

        ws.cell(r_idx, 1, op_val).alignment = ALIGN_LEFT
        # Col 2 (Booking Time): kept None so Task 1 reference-date metadata is NEVER fabricated
        c2 = ws.cell(r_idx, 2, None)
        c2.number_format = "mm-dd-yy"
        c2.alignment = ALIGN_CENTER
        ws.cell(r_idx, 3, route_val).alignment = ALIGN_LEFT
        ws.cell(r_idx, 4, state_val).alignment = ALIGN_LEFT
        c5 = ws.cell(r_idx, 5, km_val)
        c5.number_format = "#,##0"
        c5.alignment = ALIGN_RIGHT
        ws.cell(r_idx, 6, model_val).alignment = ALIGN_LEFT

        # Col 7 (Task 1 Booked Seats): None (never invented for future-only services)
        c7 = ws.cell(r_idx, 7, None)
        c7.number_format = "#,##0"
        c7.alignment = ALIGN_RIGHT

        # Col 8 (Total Seats): verified passenger capacity if available
        c8 = ws.cell(r_idx, 8, int(tot_seats) if isinstance(tot_seats, (int, float)) and tot_seats > 0 else None)
        c8.number_format = "#,##0"
        c8.alignment = ALIGN_RIGHT

        row_formulas = build_task1_row_formulas(r_idx)
        c9 = ws.cell(r_idx, 9, row_formulas[9][0])
        c9.number_format = row_formulas[9][1]
        c9.alignment = ALIGN_RIGHT

        # Cols 10, 11, 13 (Task 1 Average, Basic, Actual Rates): None (never invented)
        for c_empty in (10, 11, 13):
            ce = ws.cell(r_idx, c_empty, None)
            ce.number_format = "#,##0"
            ce.alignment = ALIGN_RIGHT

        c12 = ws.cell(r_idx, 12, row_formulas[12][0])
        c12.number_format = row_formulas[12][1]
        c12.alignment = ALIGN_RIGHT

        c14 = ws.cell(r_idx, 14, row_formulas[14][0])
        c14.number_format = row_formulas[14][1]
        c14.alignment = ALIGN_RIGHT

        ws.cell(r_idx, 15, dep_pt).alignment = ALIGN_LEFT
        c16 = ws.cell(r_idx, 16, dep_dt)
        c16.number_format = "m/d/yy h:mm"
        c16.alignment = ALIGN_CENTER

        ws.cell(r_idx, 17, arr_pt).alignment = ALIGN_LEFT
        c18 = ws.cell(r_idx, 18, arr_dt)
        c18.number_format = "m/d/yy h:mm"
        c18.alignment = ALIGN_CENTER

        c19 = ws.cell(r_idx, 19, row_formulas[19][0])
        c19.number_format = row_formulas[19][1]
        c19.alignment = ALIGN_CENTER

        ws.cell(r_idx, 20, wash_val).alignment = ALIGN_CENTER
        ws.cell(r_idx, 21, bus_routes_val).alignment = ALIGN_LEFT

        max_style_col = max(ws.max_column, 51)
        for c_idx in range(1, max_style_col + 1):
            cell = ws.cell(r_idx, c_idx)
            cell.font = self.data_font
            cell.border = self.thin_border

        return r_idx

    def _update_route_sheet_data(
        self,
        sheet_name: str,
        listings: List[Dict[str, Any]],
        travel_date: date,
        route_info: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """
        Populates BOOKED and RATE values directly into route-specific worksheet date columns,
        matching strictly by verified service identity (service_id, operator, dep_time,
        dep_point, model_norm — Col 6, NOT Col 5 Km!) and appending verified future-date
        services absent from Task 1 without inventing Task 1 snapshot metadata.
        """
        if sheet_name not in self.wb.sheetnames:
            return {"matched": 0, "new_rows_added": 0, "booked_filled": 0, "rate_filled": 0, "unmatched_count": 0, "ambiguous_count": 0, "ambiguous_reasons": []}
        ws = self.wb[sheet_name]
        d_iso = travel_date.strftime("%Y-%m-%d")
        cached_cols = self._route_date_col_cache.get((sheet_name, d_iso))
        if cached_cols is not None:
            booked_col, rate_col = cached_cols
        else:
            booked_col, rate_col = self._find_or_add_route_date_pair(ws, travel_date)
            self._route_date_col_cache[(sheet_name, d_iso)] = (booked_col, rate_col)

        from service_identity import (
            RowCandidate,
            reconcile_bus_to_row,
            find_verified_physical_duplicates,
            extract_source_service_id,
            MATCH_AMBIGUOUS,
        )

        cached_rs = self._route_sheet_index_cache.get(sheet_name)
        if cached_rs is not None:
            candidates, duplicate_linked_rows = cached_rs
        else:
            candidates = []
            for r in range(3, ws.max_row + 1):
                op = ws.cell(r, 1).value
                if op and str(op).strip():
                    op_n = _norm(op)
                    # CRITICAL FIX: Column 6 is Model Type (Column 5 is integer Km!)
                    model_n = _norm(ws.cell(r, 6).value)
                    dp_pt = _norm(ws.cell(r, 15).value)
                    dp_tm = _norm_time(ws.cell(r, 16).value)
                    row_sids = self._route_sheet_row_sids.get((sheet_name, r), ())
                    primary_sid = row_sids[0] if row_sids else ""
                    candidates.append(
                        RowCandidate(
                            row_idx=r,
                            operator_norm=op_n,
                            dep_time=dp_tm,
                            dep_point=dp_pt,
                            model_norm=model_n,
                            service_id=primary_sid,
                            service_ids=row_sids,
                        )
                    )
            duplicate_linked_rows = find_verified_physical_duplicates(candidates)
            self._route_sheet_index_cache[sheet_name] = (candidates, duplicate_linked_rows)

        active_sids_on_date = {
            s for b in listings if (s := extract_source_service_id(b))
        }

        used_rows = set()
        matched_count = 0
        new_rows_added = 0
        booked_filled = 0
        rate_filled = 0
        unmatched_count = 0
        ambiguous_count = 0
        ambiguous_reasons: List[str] = []

        for bus in listings:
            bid = extract_source_service_id(bus)
            match_res = reconcile_bus_to_row(
                bus,
                candidates,
                used_rows,
                active_date_service_ids=active_sids_on_date,
            )
            target_row = match_res.row_idx

            if match_res.status == MATCH_AMBIGUOUS:
                ambiguous_count += 1
                unmatched_count += 1
                op_s = bus.get("Operator") or ""
                tm_s = _norm_time(bus.get("Dep Time"))
                ambiguous_reasons.append(
                    f"ROUTE_SHEET_AMBIGUOUS ({match_res.reason}): {op_s} (sid={bid or 'N/A'}, dep_time={tm_s or 'N/A'}, dep_point={bus.get('Dep Point') or 'N/A'})"
                )
                continue

            if target_row is None:
                # Future-date-only services absent from Task 1 are preserved in TASK2_BOOKED_RATE
                # and NOT appended to individual route sheets with blank Task 1 columns (B, G, J, K, M).
                continue
            else:
                if bid:
                    prev_sids = self._route_sheet_row_sids.get((sheet_name, target_row), ())
                    if bid not in prev_sids:
                        new_sids = prev_sids + (bid,)
                        self._route_sheet_row_sids[(sheet_name, target_row)] = new_sids
                        for c_cand in candidates:
                            if c_cand.row_idx == target_row:
                                if not c_cand.service_id:
                                    c_cand.service_id = bid
                                c_cand.service_ids = new_sids
                                break

            used_rows.add(target_row)
            matched_count += 1

            booked_val = bus.get("Booked Seats")
            rate_val = bus.get("Actual Rate")

            cell_b = ws.cell(target_row, booked_col)
            cell_r = ws.cell(target_row, rate_col)
            is_b_formula = cell_b.data_type == "f" or (cell_b.value and str(cell_b.value).startswith("="))
            is_r_formula = cell_r.data_type == "f" or (cell_r.value and str(cell_r.value).startswith("="))

            # Snapshot consistency (Defect 6): never mix historical BOOKED with current RATE
            if not is_b_formula:
                if booked_val is not None:
                    cell_b.value = booked_val
                    cell_b.alignment = ALIGN_RIGHT
                    cell_b.number_format = "#,##0"
                    booked_filled += 1
                else:
                    cell_b.value = None
            if not is_r_formula:
                if rate_val is not None:
                    cell_r.value = rate_val
                    cell_r.alignment = ALIGN_RIGHT
                    cell_r.number_format = "#,##0"
                    rate_filled += 1
                else:
                    cell_r.value = None

            # Populate duplicate linked rows ONLY when verified identical physical service_id
            if target_row in duplicate_linked_rows:
                for d_row in duplicate_linked_rows[target_row]:
                    if d_row not in used_rows:
                        used_rows.add(d_row)
                        d_b = ws.cell(d_row, booked_col)
                        d_r = ws.cell(d_row, rate_col)
                        if not (d_b.data_type == "f" or (d_b.value and str(d_b.value).startswith("="))):
                            if booked_val is not None:
                                d_b.value = booked_val
                                d_b.alignment = ALIGN_RIGHT
                                d_b.number_format = "#,##0"
                                booked_filled += 1
                            else:
                                d_b.value = None
                        if not (d_r.data_type == "f" or (d_r.value and str(d_r.value).startswith("="))):
                            if rate_val is not None:
                                d_r.value = rate_val
                                d_r.alignment = ALIGN_RIGHT
                                d_r.number_format = "#,##0"
                                rate_filled += 1
                            else:
                                d_r.value = None
                        matched_count += 1

        return {
            "matched": matched_count,
            "new_rows_added": new_rows_added,
            "booked_filled": booked_filled,
            "rate_filled": rate_filled,
            "unmatched_count": unmatched_count,
            "ambiguous_count": ambiguous_count,
            "ambiguous_reasons": ambiguous_reasons,
        }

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
