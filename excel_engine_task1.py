"""
Excel Engine for Task 1: Complete Bus Data Extraction for 24 October 2026.
Preserves existing workbook styles, headers, formulas, and historical rows.
Manages updates, new route sheet creation, summary count formulas, and audit sheet.
"""

import os
import re
import shutil
import time
from paths import PROJECT_DIR, DESKTOP_DIR, MASTER_WORKBOOK, BACKUP_DIR
from datetime import datetime, date
from typing import List, Dict, Any, Optional, Tuple
from copy import copy

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config import resolve_date_config
from config_task1 import ROUTES_40
from classifier import partition_buses_for_route_block
from excel_utils import (
    ALIGN_CENTER,
    ALIGN_CENTER_WRAP,
    ALIGN_LEFT,
    ALIGN_LEFT_WRAP,
    ALIGN_RIGHT,
    apply_new_route_template,
    clear_freeze_and_splits,
)
from paths import TEMPLATE_WORKBOOK


def _norm(val: Any) -> str:
    if val is None:
        return ""
    return str(val).strip().lower()


def _norm_time(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%H:%M")
    s = str(val).strip()
    # Try finding time part
    if " " in s:
        s = s.split(" ")[-1]
    return s[:5]


class Task1ExcelEngine:
    """Handles Excel updates, sheet cloning, summary updates, and auditing."""

    def __init__(
        self,
        master_path: str,
        output_path: str,
        project_master_path: Optional[str] = None,
        active_task2_dates: Optional[List[date]] = None,
    ):
        self.master_path = master_path
        self.output_path = output_path
        self.project_master_path = project_master_path
        self.active_task2_dates: List[date] = (
            list(active_task2_dates)
            if active_task2_dates is not None
            else list(resolve_date_config().task2_active_dates)
        )
        self.route_date_col_maps: Dict[str, Dict[str, Tuple[int, int]]] = {}

        # Standard styles
        self.header_fill = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
        self.header_font = Font(name="Calibri", size=11, bold=True, color="000000")
        self.data_font = Font(name="Calibri", size=11, bold=False, color="000000")
        self.thin_border = Border(
            left=Side(style="thin", color="D3D3D3"),
            right=Side(style="thin", color="D3D3D3"),
            top=Side(style="thin", color="D3D3D3"),
            bottom=Side(style="thin", color="D3D3D3"),
        )

        # Initialize workbook using permanent NEW ROUTE.xlsx template when creating a fresh December workbook
        os.makedirs(os.path.dirname(os.path.abspath(self.output_path)), exist_ok=True)
        if not os.path.exists(self.output_path):
            print(f"Initializing December workbook using permanent NEW ROUTE.xlsx template -> {self.output_path}")
            self.wb = openpyxl.Workbook()
            self.wb.remove(self.wb.active)
            # Optionally copy ONWARD/RETURN summary shells from master_path if present
            if self.master_path and os.path.exists(self.master_path):
                try:
                    mwb = openpyxl.load_workbook(self.master_path, data_only=False)
                    for sum_name in ("ONWARD", "RETURN"):
                        if sum_name in mwb.sheetnames:
                            src_ws = mwb[sum_name]
                            dst_ws = self.wb.create_sheet(title=sum_name)
                            for col_letter, cdim in src_ws.column_dimensions.items():
                                dst_ws.column_dimensions[col_letter].width = cdim.width
                            for row in src_ws.iter_rows():
                                r_h = src_ws.row_dimensions[row[0].row].height
                                if r_h:
                                    dst_ws.row_dimensions[row[0].row].height = r_h
                                for cell in row:
                                    nc = dst_ws.cell(row=cell.row, column=cell.column, value=cell.value)
                                    if cell.has_style:
                                        nc.font = copy(cell.font)
                                        nc.border = copy(cell.border)
                                        nc.fill = copy(cell.fill)
                                        nc.number_format = cell.number_format
                                        nc.alignment = copy(cell.alignment)
                    mwb.close()
                except Exception:
                    pass
        else:
            print(f"Resuming from existing working copy: {self.output_path}")
            self.wb = openpyxl.load_workbook(self.output_path, data_only=False)

        clear_freeze_and_splits(self.wb)
        self._ensure_all_route_sheets()
        clear_freeze_and_splits(self.wb)
        self.all_collected_listings: List[Dict[str, Any]] = []
        self.audit_records: List[Dict[str, Any]] = []

    def _ensure_return_sheets(self):
        """Copies any missing return sheets from RETURN BUS ROUTE ANALYSIS.xlsx."""
        ret_candidates = [
            str(DESKTOP_DIR / 'RETURN BUS ROUTE ANALYSIS.xlsx'),
            str(DESKTOP_DIR / 'DUPLICATE  RETURN.xlsx'),
        ]
        ret_path = next((p for p in ret_candidates if os.path.exists(p)), None)
        if not ret_path:
            return

        try:
            wb_ret = openpyxl.load_workbook(ret_path, data_only=False)
            for sname in wb_ret.sheetnames:
                if sname != "RETURN" and sname not in self.wb.sheetnames:
                    src_ws = wb_ret[sname]
                    dst_ws = self.wb.create_sheet(title=sname)
                    # Copy column dimensions
                    for col_letter, cdim in src_ws.column_dimensions.items():
                        dst_ws.column_dimensions[col_letter].width = cdim.width
                    # Copy cells and styles
                    for row in src_ws.iter_rows():
                        dst_ws.row_dimensions[row[0].row].height = src_ws.row_dimensions[row[0].row].height
                        for cell in row:
                            new_cell = dst_ws.cell(row=cell.row, column=cell.column, value=cell.value)
                            if cell.has_style:
                                new_cell.font = copy(cell.font)
                                new_cell.border = copy(cell.border)
                                new_cell.fill = copy(cell.fill)
                                new_cell.number_format = cell.number_format
                                new_cell.alignment = copy(cell.alignment)
                    dst_ws.freeze_panes = None
                    print(f"  [Preservation] Transferred return sheet [{sname}] with historical records.")
            wb_ret.close()
        except Exception as e:
            print(f"  [Warning] Failed copying return sheets: {e}")

    def _ensure_all_route_sheets(self):
        """
        Ensures all 40 approved route sheets exist and strictly conform to the
        permanent NEW ROUTE.xlsx template (exact 21 headers A..U + active December
        BOOKED/RATE merged date pairs from Column V onward).
        """
        for route in ROUTES_40:
            sname = route["sheet_name"]
            if sname not in self.wb.sheetnames:
                ws = self.wb.create_sheet(title=sname)
            else:
                ws = self.wb[sname]
            dmap = apply_new_route_template(
                ws,
                active_dates=self.active_task2_dates,
                template_path=TEMPLATE_WORKBOOK,
            )
            self.route_date_col_maps[sname] = dmap

    def _parse_row_date(self, val: Any) -> Optional[date]:
        """Parses a date from cell value, string, or datetime object."""
        if val is None:
            return None
        if isinstance(val, datetime):
            return val.date()
        if isinstance(val, date):
            return val
        s = str(val).strip()
        for fmt in ["%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y", "%d-%m-%Y", "%m/%d/%Y", "%Y/%m/%d"]:
            try:
                return datetime.strptime(s[:11].strip(), fmt).date()
            except ValueError:
                pass
        return None

    def _find_date_blocks(self, ws) -> List[Dict[str, Any]]:
        """
        Discovers all contiguous date blocks on a worksheet.
        Returns a list of dicts:
        [{'date': date, 'start_row': int, 'end_row': int, 'rows': [int]}]
        ordered by start_row.
        """
        blocks = []
        current_date = None
        current_rows = []

        for r in range(3, ws.max_row + 1):
            op = ws.cell(r, 1).value
            b_time = ws.cell(r, 2).value
            if not op and not b_time:
                continue

            r_date = self._parse_row_date(b_time)
            if not r_date:
                r_date = self._parse_row_date(ws.cell(r, 16).value)

            if r_date:
                if r_date == current_date:
                    current_rows.append(r)
                else:
                    if current_date and current_rows:
                        blocks.append({
                            "date": current_date,
                            "start_row": min(current_rows),
                            "end_row": max(current_rows),
                            "rows": list(current_rows),
                        })
                    current_date = r_date
                    current_rows = [r]

        if current_date and current_rows:
            blocks.append({
                "date": current_date,
                "start_row": min(current_rows),
                "end_row": max(current_rows),
                "rows": list(current_rows),
            })
        return blocks

    def _write_bus_row(self, ws, r_idx: int, bus: Dict[str, Any], travel_date: date):
        """Writes all 21 columns + matching active date BOOKED/RATE pair with pre-cached styles & approved formulas."""
        ws.row_dimensions[r_idx].height = 20.0

        # Col 1: Operator
        ws.cell(r_idx, 1, bus.get("Operator")).alignment = ALIGN_LEFT
        # Col 2: Booking Time (strictly travel_date)
        c2 = ws.cell(r_idx, 2, datetime(travel_date.year, travel_date.month, travel_date.day))
        c2.number_format = "mm-dd-yy"
        c2.alignment = ALIGN_CENTER
        # Col 3: Route
        ws.cell(r_idx, 3, bus.get("Route")).alignment = ALIGN_LEFT
        # Col 4: State
        ws.cell(r_idx, 4, bus.get("State")).alignment = ALIGN_LEFT
        # Col 5: Km
        c5 = ws.cell(r_idx, 5, bus.get("Km"))
        c5.number_format = "#,##0"
        c5.alignment = ALIGN_RIGHT
        # Col 6: Model Type
        ws.cell(r_idx, 6, bus.get("Model Type")).alignment = ALIGN_LEFT
        # Col 7: Booked Seats
        c7 = ws.cell(r_idx, 7, bus.get("Booked Seats"))
        c7.number_format = "#,##0"
        c7.alignment = ALIGN_RIGHT
        # Col 8: Total Seats
        c8 = ws.cell(r_idx, 8, bus.get("Total Seats"))
        c8.number_format = "#,##0"
        c8.alignment = ALIGN_RIGHT
        # Col 9, 12, 14, 19: Mandatory exact dynamic formulas & number formats from Protected Core
        from rate_calculator import build_task1_row_formulas
        row_formulas = build_task1_row_formulas(r_idx)

        # Col 9: Book Percent (=G{r}/H{r}*100, format 0.00"%")
        c9 = ws.cell(r_idx, 9, row_formulas[9][0])
        c9.number_format = row_formulas[9][1]
        c9.alignment = ALIGN_RIGHT
        # Col 10: Average Rate (MODE)
        c10 = ws.cell(r_idx, 10, bus.get("Average Rate"))
        c10.number_format = "#,##0"
        c10.alignment = ALIGN_RIGHT
        # Col 11: Basic Rate (Original/Base MAX)
        c11 = ws.cell(r_idx, 11, bus.get("Basic Rate"))
        c11.number_format = "#,##0"
        c11.alignment = ALIGN_RIGHT
        # Col 12: Basic per Rate high (=(K{r}-J{r})/K{r}*100, format 0.00"%")
        c12 = ws.cell(r_idx, 12, row_formulas[12][0])
        c12.number_format = row_formulas[12][1]
        c12.alignment = ALIGN_RIGHT
        # Col 13: Actual Rate
        c13 = ws.cell(r_idx, 13, bus.get("Actual Rate"))
        c13.number_format = "#,##0"
        c13.alignment = ALIGN_RIGHT
        # Col 14: Discount (=(K{r}-M{r})/K{r}*100, format 0.00"%")
        c14 = ws.cell(r_idx, 14, row_formulas[14][0])
        c14.number_format = row_formulas[14][1]
        c14.alignment = ALIGN_RIGHT
        # Col 15: Dep Point
        ws.cell(r_idx, 15, bus.get("Dep Point")).alignment = ALIGN_LEFT

        # Col 16: Dep Time - ensure it is attached to travel_date
        dep_val = bus.get("Dep Time")
        if isinstance(dep_val, datetime):
            c16_dt = datetime(travel_date.year, travel_date.month, travel_date.day, dep_val.hour, dep_val.minute)
        elif dep_val:
            c16_dt = dep_val
        else:
            c16_dt = None
        c16 = ws.cell(r_idx, 16, c16_dt)
        c16.number_format = "m/d/yy h:mm"
        c16.alignment = ALIGN_CENTER

        # Col 17: Arr Point
        ws.cell(r_idx, 17, bus.get("Arr Point")).alignment = ALIGN_LEFT

        # Col 18: Arr Time
        arr_val = bus.get("Arr Time")
        c18 = ws.cell(r_idx, 18, arr_val)
        c18.number_format = "m/d/yy h:mm"
        c18.alignment = ALIGN_CENTER

        # Col 19: Total Runing Hrs (=MOD(R{r}-P{r},1*24), format [h]:mm)
        c19 = ws.cell(r_idx, 19, row_formulas[19][0])
        c19.number_format = row_formulas[19][1]
        c19.alignment = ALIGN_CENTER
        # Col 20: Washroom
        ws.cell(r_idx, 20, bus.get("Washroom")).alignment = ALIGN_CENTER
        # Col 21: Bus Routes
        ws.cell(r_idx, 21, bus.get("Bus Routes")).alignment = ALIGN_LEFT

        # Apply fonts and borders to cells 1..21
        for c_idx in range(1, 22):
            cell = ws.cell(r_idx, c_idx)
            cell.font = self.data_font
            cell.border = self.thin_border

        # Also populate the matching active December date pair (BOOKED, RATE) in Cols V+ if present
        d_iso = travel_date.strftime("%Y-%m-%d")
        dmap = self.route_date_col_maps.get(ws.title)
        if dmap and d_iso in dmap:
            b_col, r_col = dmap[d_iso]
            cb = ws.cell(r_idx, b_col, bus.get("Booked Seats"))
            cb.number_format = "#,##0"
            cb.alignment = ALIGN_RIGHT
            cb.font = self.data_font
            cb.border = self.thin_border
            cr = ws.cell(r_idx, r_col, bus.get("Actual Rate"))
            cr.number_format = "#,##0"
            cr.alignment = ALIGN_RIGHT
            cr.font = self.data_font
            cr.border = self.thin_border

    def update_route_listings(
        self, sheet_name: str, listings: List[Dict[str, Any]], travel_date: date
    ) -> Dict[str, int]:
        """
        Stores listings strictly in the matching route worksheet and verified travel-date block.
        - Validates actual travel date of every listing; rejects mismatches.
        - If matching date block exists: updates/deduplicates within that block only.
        - If date block does not exist: creates a correctly labelled date block following layout.
        - Keeps each listing's 21 fields together in the same row.
        - Prevents cross-date writes and appending to unrelated date blocks.
        """
        if sheet_name not in self.wb.sheetnames:
            print(f"Sheet {sheet_name} not found!")
            return {"written": 0, "new_rows": 0, "existing_updated": 0, "rejected_mismatches": 0}

        ws = self.wb[sheet_name]

        # 1. Independent Date Verification on Listings
        verified_listings = []
        rejected_count = 0
        for bus in listings:
            bus_d = None
            raw_bt = (
                bus.get("actual_doj")
                or bus.get("doj")
                or bus.get("DateOfJourney")
                or bus.get("travelDate")
                or bus.get("Booking Time")
            )
            if raw_bt:
                bus_d = self._parse_row_date(raw_bt)
            if not bus_d and bus.get("Dep Time"):
                bus_d = self._parse_row_date(bus.get("Dep Time"))

            if bus.get("doj_mismatch") or (bus_d and bus_d != travel_date):
                print(
                    f"    [Date Mismatch Rejected] Operator '{bus.get('Operator')}' has date {bus_d} != requested {travel_date}"
                )
                rejected_count += 1
                continue
            verified_listings.append(bus)

        if not verified_listings:
            return {
                "written": 0,
                "new_rows": 0,
                "existing_updated": 0,
                "rejected_mismatches": rejected_count,
            }

        # 2. Locate Date Block on Worksheet
        blocks = self._find_date_blocks(ws)
        target_block = next((b for b in blocks if b["date"] == travel_date), None)

        existing_updated = 0
        new_rows = 0

        if target_block:
            # Date block already exists: update in place or insert inside this block
            block_rows = target_block["rows"]
            block_start = target_block["start_row"]
            block_end = target_block["end_row"]

            exact_index: Dict[Tuple[str, str, str, str], int] = {}
            time_index: Dict[Tuple[str, str, str], int] = {}
            op_time_index: Dict[Tuple[str, str], int] = {}

            for r in block_rows:
                op = ws.cell(r, 1).value
                rt = ws.cell(r, 3).value
                dp_pt = ws.cell(r, 15).value
                dp_tm = ws.cell(r, 16).value
                if op:
                    k_exact = (_norm(op), _norm(rt), _norm_time(dp_tm), _norm(dp_pt))
                    exact_index.setdefault(k_exact, r)
                    k_time = (_norm(op), _norm(rt), _norm_time(dp_tm))
                    time_index.setdefault(k_time, r)
                    k_op = (_norm(op), _norm_time(dp_tm))
                    op_time_index.setdefault(k_op, r)

            used_rows = set()
            new_buses = []

            for bus in verified_listings:
                self.all_collected_listings.append(bus)
                k_exact = (
                    _norm(bus.get("Operator")),
                    _norm(bus.get("Route")),
                    _norm_time(bus.get("Dep Time")),
                    _norm(bus.get("Dep Point")),
                )
                k_time = (
                    _norm(bus.get("Operator")),
                    _norm(bus.get("Route")),
                    _norm_time(bus.get("Dep Time")),
                )
                k_op = (
                    _norm(bus.get("Operator")),
                    _norm_time(bus.get("Dep Time")),
                )

                target_row = None
                if k_exact in exact_index and exact_index[k_exact] not in used_rows:
                    target_row = exact_index[k_exact]
                elif k_time in time_index and time_index[k_time] not in used_rows:
                    target_row = time_index[k_time]
                elif k_op in op_time_index and op_time_index[k_op] not in used_rows:
                    target_row = op_time_index[k_op]

                if target_row is not None:
                    used_rows.add(target_row)
                    self._write_bus_row(ws, target_row, bus, travel_date)
                    existing_updated += 1
                else:
                    new_buses.append(bus)

            # Insert any newly discovered buses strictly inside this date block
            curr_insert_row = block_end + 1
            if new_buses:
                # If there are rows below this date block, shift them down
                has_rows_below = any(
                    any(ws.cell(r, c).value is not None for c in range(1, 22))
                    for r in range(curr_insert_row, ws.max_row + 1)
                )
                if has_rows_below:
                    ws.insert_rows(curr_insert_row, amount=len(new_buses))

                for bus in new_buses:
                    self._write_bus_row(ws, curr_insert_row, bus, travel_date)
                    curr_insert_row += 1
                    new_rows += 1

            # Reconcile stale orphan rows in this same travel_date block from earlier interrupted runs
            # (prevents 301 reported vs 306 actual row drift)
            stale_rows = sorted((r for r in block_rows if r not in used_rows), reverse=True)
            for sr in stale_rows:
                ws.delete_rows(sr, 1)

        else:
            # Date block does NOT exist yet: create correctly placed and formatted date block
            later_blocks = [b for b in blocks if b["date"] > travel_date]
            if later_blocks:
                insert_r = min(b["start_row"] for b in later_blocks)
                ws.insert_rows(insert_r, amount=len(verified_listings) + 1)
                write_r = insert_r
                for bus in verified_listings:
                    self.all_collected_listings.append(bus)
                    self._write_bus_row(ws, write_r, bus, travel_date)
                    write_r += 1
                    new_rows += 1
                # The extra row at write_r acts as the blank block separator
            else:
                last_r = 1
                for r in range(ws.max_row, 1, -1):
                    if any(ws.cell(r, c).value is not None for c in range(1, 22)):
                        last_r = r
                        break
                start_r = 3 if last_r <= 1 else last_r + 2
                write_r = start_r
                for bus in verified_listings:
                    self.all_collected_listings.append(bus)
                    self._write_bus_row(ws, write_r, bus, travel_date)
                    write_r += 1
                    new_rows += 1

        # Mandatory post-shift formula reconciliation: openpyxl insert_rows/delete_rows
        # does NOT shift formula row references, so re-bind every bus row's formulas to its exact row.
        self.reconcile_sheet_formulas(ws)

        if ws.max_row > 1:
            ws.auto_filter.ref = f"A1:U{ws.max_row}"

        return {
            "written": existing_updated + new_rows,
            "new_rows": new_rows,
            "existing_updated": existing_updated,
            "rejected_mismatches": rejected_count,
        }

    def update_summaries_for_date(self, target_date: Optional[date] = None):
        """
        Updates ONWARD and RETURN summary sheets with exact Volvo, Tata/Benz, Normal, and Other counts
        for each route block for the specified travel date. Resolves any #VALUE! errors safely.
        """
        t_date = target_date or resolve_date_config().task1_default_date
        target_iso = t_date.strftime("%Y-%m-%d")
        print(f"  Updating ONWARD and RETURN summaries for {t_date.strftime('%d-%b-%Y')}...")

        def _norm_c(c: str) -> str:
            s = re.sub(r"[^a-z]", "", str(c).strip().lower())
            if "hyd" in s: return "hyderabad"
            if "ahm" in s: return "ahmedabad"
            if "beng" in s or "bang" in s: return "bengaluru"
            if "uday" in s or "udai" in s: return "udaipur"
            if "vijay" in s: return "vijayawada"
            return s

        def _find_route(from_c: str, to_c: str, direction: str) -> Optional[Dict[str, Any]]:
            fn = _norm_c(from_c)
            tn = _norm_c(to_c)
            for r in ROUTES_40:
                if r["direction"].upper() == direction.upper():
                    rf = _norm_c(r["from_city"])
                    rt = _norm_c(r["to_city"])
                    if (fn == rf or fn in rf or rf in fn) and (tn == rt or tn in rt or rt in tn):
                        return r
            return None

        # Build index of target date buses per route sheet
        buses_by_route_sheet: Dict[str, List[Dict[str, Any]]] = {}
        for sname in self.wb.sheetnames:
            if sname not in ["ONWARD", "RETURN", "PROCESSING_STATUS"]:
                ws = self.wb[sname]
                buses = []
                for r in range(3, ws.max_row + 1):
                    b_time = ws.cell(r, 2).value
                    if b_time and (
                        (isinstance(b_time, (datetime, date)) and str(b_time)[:10] == target_iso)
                        or str(b_time)[:10] == target_iso
                    ):
                        op = str(ws.cell(r, 1).value or "").strip()
                        model = str(ws.cell(r, 6).value or "").strip()
                        buses.append({"Operator": op, "Model Type": model})
                buses_by_route_sheet[sname] = buses

        for direction, sheet_name in [("ONWARD", "ONWARD"), ("RETURN", "RETURN")]:
            if sheet_name not in self.wb.sheetnames:
                continue
            ws_sum = self.wb[sheet_name]

            # Find date column
            date_col = None
            for c in range(1, ws_sum.max_column + 1):
                v = ws_sum.cell(1, c).value
                if v and str(v)[:10] == target_iso:
                    date_col = c
                    break
            if date_col is None:
                # fallback: col 20 for ONWARD, col 16 for RETURN if 24-Oct
                if target_iso == "2026-10-24":
                    date_col = 20 if sheet_name == "ONWARD" else 16
                else:
                    date_col = ws_sum.max_column + 1
                    c_d = ws_sum.cell(1, date_col, t_date)
                    c_d.number_format = "yyyy-mm-dd"
                    ws_sum.cell(2, date_col, t_date.strftime("%a").upper())

            # Group into blocks
            blocks = []
            curr_pair = None
            curr_rows = []
            for r in range(3, ws_sum.max_row + 1):
                op = ws_sum.cell(r, 1).value
                f = str(ws_sum.cell(r, 2).value or "").strip().upper()
                t = str(ws_sum.cell(r, 3).value or "").strip().upper()
                if not op or not f or not t:
                    continue
                pair = (f, t)
                if pair != curr_pair:
                    if curr_rows and curr_pair:
                        blocks.append((curr_pair[0], curr_pair[1], curr_rows))
                        curr_rows = []
                    curr_pair = pair
                curr_rows.append((r, str(op).strip()))
            if curr_rows and curr_pair:
                blocks.append((curr_pair[0], curr_pair[1], curr_rows))

            for from_c, to_c, r_rows in blocks:
                r_info = _find_route(from_c, to_c, direction)
                if not r_info or r_info["sheet_name"] not in buses_by_route_sheet:
                    continue
                sheet_buses = buses_by_route_sheet[r_info["sheet_name"]]
                counts = partition_buses_for_route_block(sheet_buses, r_rows)
                for r_idx, label in r_rows:
                    cnt = counts.get(r_idx, 0)
                    ws_sum.cell(r_idx, date_col, value=cnt if cnt > 0 else None)

    def update_summaries_for_24oct(self):
        """Backwards compatible alias for update_summaries_for_date(date(2026, 10, 24))."""
        self.update_summaries_for_date(date(2026, 10, 24))

    def write_audit_records(self, audit_records: List[Dict[str, Any]]):
        """Creates/updates the PROCESSING_STATUS sheet with 15 required columns."""
        status_cols = [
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
            ("Verified Actual Fares", 18.0),
            ("Verified Seat Layouts", 18.0),
            ("Error Details", 35.0),
            ("Timestamp", 20.0),
        ]

        if "PROCESSING_STATUS" not in self.wb.sheetnames:
            ws = self.wb.create_sheet(title="PROCESSING_STATUS")
        else:
            ws = self.wb["PROCESSING_STATUS"]

        ws.row_dimensions[1].height = 26.0
        ws.freeze_panes = None

        # Headers
        for idx, (h_name, width) in enumerate(status_cols, start=1):
            col_letter = get_column_letter(idx)
            ws.column_dimensions[col_letter].width = width
            cell = ws.cell(row=1, column=idx, value=h_name)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.border = self.thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        status_fills = {
            "SUCCESS": PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid"),
            "PARTIAL": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
            "PARTIAL_SEAT_LAYOUT_MISSING": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
            "PARTIAL_RATE_UNVERIFIED": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
            "PARTIAL_REFERENCE_MISSING": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
            "NO_LISTINGS": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
            "BLOCKED": PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid"),
            "SOURCE_ACCESS_BLOCKED": PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid"),
            "FAILED": PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid"),
            "DATA_INTEGRITY_FAILURE": PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid"),
            "RETRYABLE_FAILURE": PatternFill(start_color="FCE5CD", end_color="FCE5CD", fill_type="solid"),
            "DATE_NOT_VERIFIED": PatternFill(start_color="FCE5CD", end_color="FCE5CD", fill_type="solid"),
        }

        for r_offset, rec in enumerate(audit_records):
            r_idx = r_offset + 2
            ws.row_dimensions[r_idx].height = 20.0

            req_date = rec.get("requested_date")
            req_str = req_date.strftime("%d-%m-%Y") if isinstance(req_date, (date, datetime)) else str(req_date or "")

            row_values = [
                rec.get("route_name"),
                rec.get("origin"),
                rec.get("destination"),
                req_str,
                rec.get("redbus_doj"),
                rec.get("status"),
                rec.get("buses_reported", 0),
                rec.get("buses_collected", 0),
                rec.get("buses_written", 0),
                rec.get("new_rows_added", 0),
                rec.get("existing_rows_updated", 0),
                rec.get("verified_actual_fares", 0),
                rec.get("verified_seat_layouts", 0),
                rec.get("error_details", ""),
                rec.get("timestamp"),
            ]

            st_val = rec.get("status")
            st_fill = status_fills.get(st_val)

            for c_idx, val in enumerate(row_values, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = self.data_font
                cell.border = self.thin_border
                cell.alignment = Alignment(
                    horizontal="left" if c_idx in (1, 14, 15) else "center",
                    vertical="center",
                    wrap_text=(c_idx == 14),
                )
                if c_idx == 6 and st_fill:
                    cell.fill = st_fill

        if ws.max_row > 1:
            ws.auto_filter.ref = f"A1:O{ws.max_row}"

    def _safe_save_wb(self, target_path: str):
        """Safely saves openpyxl workbook handling Windows file locks with retry."""
        clear_freeze_and_splits(self.wb)
        tmp_path = target_path + ".tmp"
        for attempt in range(6):
            try:
                self.wb.save(tmp_path)
                if os.path.exists(target_path):
                    os.replace(tmp_path, target_path)
                else:
                    os.rename(tmp_path, target_path)
                return
            except PermissionError:
                if attempt == 5:
                    # Final fallback: direct save
                    self.wb.save(target_path)
                    return
                time.sleep(1.0)
            except Exception:
                if attempt == 5:
                    raise
                time.sleep(1.0)

    def reconcile_sheet_formulas(self, ws) -> int:
        """
        Ensures every active bus row (r >= 3 with non-empty Operator in Col 1) on a route sheet
        has exact dynamic row-matched formulas and mandatory number formats for Cols I, L, N, S.
        Eliminates openpyxl insert_rows/delete_rows formula-reference drift permanently.
        """
        from rate_calculator import build_task1_row_formulas
        fixed = 0
        for r in range(3, ws.max_row + 1):
            op_val = ws.cell(r, 1).value
            if op_val is None or not str(op_val).strip():
                continue
            formulas = build_task1_row_formulas(r)
            for col_idx, (f_str, num_fmt) in formulas.items():
                cell = ws.cell(r, col_idx)
                if cell.value != f_str or cell.number_format != num_fmt:
                    cell.value = f_str
                    cell.number_format = num_fmt
                    cell.alignment = ALIGN_CENTER if col_idx == 19 else ALIGN_RIGHT
                    fixed += 1
        return fixed

    def save_checkpoint(self):
        """Saves current state to output workbook safely."""
        self.wb.calculation.fullCalcOnLoad = True
        self._safe_save_wb(self.output_path)
        print(f"  [Checkpoint Saved] -> {self.output_path}")

    def finalize(self, audit_records: List[Dict[str, Any]], target_date: Optional[date] = None):
        """Final save of designated final workbook without creating secondary workbooks."""
        t_d = target_date or resolve_date_config().task1_default_date
        for r_info in ROUTES_40:
            sn = r_info["sheet_name"]
            if sn in self.wb.sheetnames:
                self.reconcile_sheet_formulas(self.wb[sn])
        self.update_summaries_for_date(t_d)
        self.write_audit_records(audit_records)
        clear_freeze_and_splits(self.wb)
        self.wb.calculation.fullCalcOnLoad = True
        self._safe_save_wb(self.output_path)
        print(f"\n[FINAL WORKBOOK SAVED] -> {self.output_path}")

        # Only create secondary project master if explicitly requested and different from output_path
        if self.project_master_path and self.project_master_path != self.output_path:
            self._create_project_master_workbook(audit_records)

    def _create_project_master_workbook(self, audit_records: List[Dict[str, Any]]):
        """Generates the master workbook containing Bus Data, Processing Status, Collection Log, Schema."""
        print(f"Creating Project Master Workbook: {self.project_master_path}...")
        mwb = openpyxl.Workbook()
        mwb.remove(mwb.active)  # remove default sheet

        # 1. Bus Data Sheet
        ws_data = mwb.create_sheet(title="Bus Data")
        headers = [
            "Operator", "Booking Time", "Route", "State", "Km", "Model Type",
            "Booked Seats", "Total Seats", "Book Percent", "Average Rate",
            "Basic Rate", "Basic per Rate high", "Actual Rate", "Discount",
            "Dep Point", "Dep Time", "Arr Point", "Arr Time", "Total Runing Hrs",
            "Washroom", "Bus Routes"
        ]
        ws_data.row_dimensions[1].height = 26.0
        ws_data.freeze_panes = "A2"
        for c_idx, h in enumerate(headers, 1):
            cell = ws_data.cell(1, c_idx, h)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.border = self.thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            ws_data.column_dimensions[get_column_letter(c_idx)].width = 16.0
        ws_data.column_dimensions["A"].width = 24.0
        ws_data.column_dimensions["O"].width = 22.0
        ws_data.column_dimensions["Q"].width = 22.0
        ws_data.column_dimensions["U"].width = 40.0

        for r_idx, bus in enumerate(self.all_collected_listings, start=2):
            ws_data.row_dimensions[r_idx].height = 20.0
            row_vals = [
                bus.get("Operator"),
                bus.get("Booking Time"),
                bus.get("Route"),
                bus.get("State"),
                bus.get("Km"),
                bus.get("Model Type"),
                bus.get("Booked Seats"),
                bus.get("Total Seats"),
                f"=G{r_idx}/H{r_idx}*100",
                bus.get("Average Rate"),
                bus.get("Basic Rate"),
                f"=(K{r_idx}-J{r_idx})/K{r_idx}*100",
                bus.get("Actual Rate"),
                f"=(K{r_idx}-M{r_idx})/K{r_idx}*100",
                bus.get("Dep Point"),
                bus.get("Dep Time"),
                bus.get("Arr Point"),
                bus.get("Arr Time"),
                f"=MOD(R{r_idx}-P{r_idx},1*24)",
                bus.get("Washroom"),
                bus.get("Bus Routes"),
            ]
            for c_idx, val in enumerate(row_vals, 1):
                cell = ws_data.cell(r_idx, c_idx, val)
                cell.font = self.data_font
                cell.border = self.thin_border
                if c_idx in (2,):
                    cell.number_format = "mm-dd-yy"
                elif c_idx in (5, 7, 8, 10, 11, 13):
                    cell.number_format = "#,##0"
                elif c_idx in (9, 12, 14):
                    cell.number_format = r"0\%"
                elif c_idx in (16, 18):
                    cell.number_format = "m/d/yy h:mm"
                elif c_idx in (19,):
                    cell.number_format = "h:mm"
        if ws_data.max_row > 1:
            ws_data.auto_filter.ref = f"A1:U{ws_data.max_row}"

        # 2. Processing Status Sheet
        ws_status = mwb.create_sheet(title="Processing Status")
        status_cols = [
            "Route Name", "Origin", "Destination", "Requested Travel Date",
            "RedBus Return Date (doj)", "Status", "Buses Reported", "Buses Collected",
            "Buses Written", "New Rows Added", "Existing Rows Updated",
            "Verified Actual Fares", "Verified Seat Layouts", "Error Details", "Timestamp"
        ]
        ws_status.row_dimensions[1].height = 26.0
        ws_status.freeze_panes = "A2"
        for c_idx, h in enumerate(status_cols, 1):
            cell = ws_status.cell(1, c_idx, h)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.border = self.thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
            ws_status.column_dimensions[get_column_letter(c_idx)].width = 18.0

        for r_idx, rec in enumerate(audit_records, start=2):
            ws_status.row_dimensions[r_idx].height = 20.0
            req_d = rec.get("requested_date")
            req_s = req_d.strftime("%d-%m-%Y") if isinstance(req_d, (date, datetime)) else str(req_d or "")
            row_vals = [
                rec.get("route_name"),
                rec.get("origin"),
                rec.get("destination"),
                req_s,
                rec.get("redbus_doj"),
                rec.get("status"),
                rec.get("buses_reported", 0),
                rec.get("buses_collected", 0),
                rec.get("buses_written", 0),
                rec.get("new_rows_added", 0),
                rec.get("existing_rows_updated", 0),
                rec.get("verified_actual_fares", 0),
                rec.get("verified_seat_layouts", 0),
                rec.get("error_details", ""),
                rec.get("timestamp"),
            ]
            for c_idx, val in enumerate(row_vals, 1):
                cell = ws_status.cell(r_idx, c_idx, val)
                cell.font = self.data_font
                cell.border = self.thin_border
                cell.alignment = Alignment(horizontal="left" if c_idx in (1, 14, 15) else "center", vertical="center")
        if ws_status.max_row > 1:
            ws_status.auto_filter.ref = f"A1:O{ws_status.max_row}"

        # 3. Collection Log Sheet
        ws_log = mwb.create_sheet(title="Collection Log")
        ws_log.append(["Log Entry", "Timestamp"])
        ws_log.cell(1, 1).fill = self.header_fill
        ws_log.cell(1, 1).font = self.header_font
        ws_log.cell(1, 2).fill = self.header_fill
        ws_log.cell(1, 2).font = self.header_font
        ws_log.column_dimensions["A"].width = 80.0
        ws_log.column_dimensions["B"].width = 25.0
        for rec in audit_records:
            msg = f"Route [{rec.get('route_name')}]: Status={rec.get('status')}, Reported={rec.get('buses_reported')}, Collected={rec.get('buses_collected')}, SeatLayouts={rec.get('verified_seat_layouts')}"
            ws_log.append([msg, rec.get("timestamp")])

        # 4. Schema Sheet
        ws_schema = mwb.create_sheet(title="Schema")
        ws_schema.append(["Column Index", "Column Name", "Data Type", "Number Format", "Formula / Source"])
        for c in range(1, 6):
            cell = ws_schema.cell(1, c)
            cell.fill = self.header_fill
            cell.font = self.header_font
            ws_schema.column_dimensions[get_column_letter(c)].width = 22.0
        schema_entries = [
            (1, "Operator", "Text", "General", "RedBus travelsName / operatorName"),
            (2, "Booking Time", "Date", "mm-dd-yy", "Target DOJ date (2026-10-24)"),
            (3, "Route", "Text", "General", "Display route name"),
            (4, "State", "Text", "General", "Destination state"),
            (5, "Km", "Integer", "#,##0", "Route distance in kilometers"),
            (6, "Model Type", "Text", "General", "Extracted vehicle make / model"),
            (7, "Booked Seats", "Integer", "#,##0", "Count of real seats unavailable"),
            (8, "Total Seats", "Integer", "#,##0", "Count of real physical seats (excl RB_)"),
            (9, "Book Percent", "Formula", r"0\%", "=G{r}/H{r}*100"),
            (10, "Average Rate", "Number", "#,##0", "Mean fare across real seats"),
            (11, "Basic Rate", "Number", "#,##0", "Max real seat fare"),
            (12, "Basic per Rate high", "Formula", r"0\%", "=(K{r}-J{r})/K{r}*100"),
            (13, "Actual Rate", "Number", "#,##0", "Min real seat fare"),
            (14, "Discount", "Formula", r"0\%", "=(K{r}-M{r})/K{r}*100"),
            (15, "Dep Point", "Text", "General", "Boarding point"),
            (16, "Dep Time", "DateTime", "m/d/yy h:mm", "Departure time"),
            (17, "Arr Point", "Text", "General", "Dropping point"),
            (18, "Arr Time", "DateTime", "m/d/yy h:mm", "Arrival time"),
            (19, "Total Runing Hrs", "Formula", "h:mm", "=MOD(R{r}-P{r},1*24)"),
            (20, "Washroom", "Text", "General", "Yes if washroom amenity present, else No"),
            (21, "Bus Routes", "Text", "General", "Via route stations string"),
        ]
        for item in schema_entries:
            ws_schema.append(list(item))

        mwb.save(self.project_master_path)
        print(f"[PROJECT MASTER WORKBOOK SAVED] -> {self.project_master_path}")
