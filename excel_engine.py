"""
Excel Engine for RedBus Automation Task: 23-10-2026 to 30-10-2026.
Creates a single consolidated new workbook copying the layout of both references.
Handles 40 route sheets + ONWARD + RETURN + PROCESSING_STATUS (320 records).
Maintains date-pair columns, row 2 label protection, formula cell preservation,
safe atomic file saves, and Excel COM recalculation.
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

from config import ROUTES_40, START_DATE, END_DATE, get_required_dates
from classifier import partition_buses_for_route_block


def _norm(val: Any) -> str:
    if val is None:
        return ""
    return " ".join(str(val).strip().split()).lower()


def _norm_route(val: Any) -> str:
    """Normalizes route strings and city spelling variants for duplicate matching."""
    if val is None:
        return ""
    s = str(val).strip().lower()
    # Replace en-dash, em-dash, and ' to ' with ' - '
    s = re.sub(r"[\u2013\u2014\-]+", " - ", s)
    s = re.sub(r"\bto\b", " - ", s)
    # Normalize city spelling variants
    s = s.replace("udaypur", "udaipur")
    s = s.replace("bengluru", "bengaluru").replace("bangalore", "bengaluru")
    s = s.replace("vijaywada", "vijayawada")
    s = s.replace("ahemdabad", "ahmedabad")
    s = s.replace("hydrabad", "hyderabad")
    return " ".join(s.split())


def _norm_time(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%H:%M")
    s = str(val).strip()
    if " " in s:
        s = s.split(" ")[-1]
    return s[:5]


def normalize_date_val(v: Any) -> Optional[str]:
    """Normalizes cell value in Row 1 to YYYY-MM-DD string if it represents a date."""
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


class RedBusExcelEngine:
    """Manages creation, population, and validation of the new multi-route Excel workbook."""

    def __init__(self, output_path: str):
        self.output_path = output_path
        own_candidates = [
            str(DESKTOP_DIR / 'DUPLICATE OWNWARD.xlsx'),
            str(DESKTOP_DIR / 'BUS ROUTE ANALYSIS.xlsx'),
            str(MASTER_WORKBOOK),
        ]
        self.ref_ownward_path = next((p for p in own_candidates if os.path.exists(p)), str(DESKTOP_DIR / 'BUS ROUTE ANALYSIS.xlsx'))

        ret_candidates = [
            str(DESKTOP_DIR / 'DUPLICATE  RETURN.xlsx'),
            str(DESKTOP_DIR / 'RETURN BUS ROUTE ANALYSIS 2.xlsx'),
            str(DESKTOP_DIR / 'RETURN BUS ROUTE ANALYSIS.xlsx'),
        ]
        self.ref_return_path = next((p for p in ret_candidates if os.path.exists(p)), str(DESKTOP_DIR / 'RETURN BUS ROUTE ANALYSIS 2.xlsx'))

        # Ensure reference files exist on Desktop for compatibility
        if not os.path.exists(str(DESKTOP_DIR / 'DUPLICATE OWNWARD.xlsx')) and os.path.exists(str(DESKTOP_DIR / 'BUS ROUTE ANALYSIS.xlsx')):
            try:
                shutil.copy2(str(DESKTOP_DIR / 'BUS ROUTE ANALYSIS.xlsx'), str(DESKTOP_DIR / 'DUPLICATE OWNWARD.xlsx'))
            except Exception:
                pass
        if not os.path.exists(str(DESKTOP_DIR / 'DUPLICATE  RETURN.xlsx')) and os.path.exists(str(DESKTOP_DIR / 'RETURN BUS ROUTE ANALYSIS 2.xlsx')):
            try:
                shutil.copy2(str(DESKTOP_DIR / 'RETURN BUS ROUTE ANALYSIS 2.xlsx'), str(DESKTOP_DIR / 'DUPLICATE  RETURN.xlsx'))
            except Exception:
                pass

        self.conflicts_reported: List[str] = []
        self.skipped_formula_cells: List[Tuple[str, str, str, str]] = []  # (sheet, date, cell_ref, formula)
        self.first_row_buses_not_filled: List[Tuple[str, str, str]] = []  # (sheet, date, operator)
        self.audit_records: List[Dict[str, Any]] = []

        if os.path.exists(self.output_path):
            print(f"[ExcelEngine] Loading existing working file: {self.output_path}")
            self.wb = openpyxl.load_workbook(self.output_path, data_only=False)
            if "PROCESSING_STATUS" not in self.wb.sheetnames:
                self._init_processing_status_sheet()
        else:
            source_path = str(MASTER_WORKBOOK)
            if os.path.exists(source_path):
                shutil.copy2(source_path, self.output_path)
                self.wb = openpyxl.load_workbook(self.output_path, data_only=False)
                if "PROCESSING_STATUS" not in self.wb.sheetnames:
                    self._init_processing_status_sheet()
            else:
                self.wb = openpyxl.Workbook()
                self.wb.remove(self.wb.active)
                self._initialize_consolidated_workbook()

    def _copy_sheet_data(self, src_ws, dst_ws):
        """Copies columns, row heights, cells, styles, merged cells, freeze panes with style caching."""
        # Column dimensions
        for col_letter, cdim in src_ws.column_dimensions.items():
            dst_ws.column_dimensions[col_letter].width = cdim.width
            dst_ws.column_dimensions[col_letter].hidden = cdim.hidden

        style_cache = {}
        for row in src_ws.iter_rows():
            r_idx = row[0].row
            if r_idx in src_ws.row_dimensions:
                dst_ws.row_dimensions[r_idx].height = src_ws.row_dimensions[r_idx].height

            for cell in row:
                new_cell = dst_ws.cell(row=cell.row, column=cell.column, value=cell.value)
                if cell.has_style:
                    sid = cell._style
                    if sid not in style_cache:
                        style_cache[sid] = (
                            copy(cell.font),
                            copy(cell.border),
                            copy(cell.fill),
                            cell.number_format,
                            copy(cell.alignment),
                        )
                    f, b, fl, nf, a = style_cache[sid]
                    new_cell.font = f
                    new_cell.border = b
                    new_cell.fill = fl
                    new_cell.number_format = nf
                    new_cell.alignment = a

        for merge_range in src_ws.merged_cells.ranges:
            try:
                dst_ws.merge_cells(str(merge_range))
            except Exception:
                pass

        dst_ws.freeze_panes = src_ws.freeze_panes

    def _initialize_consolidated_workbook(self):
        """Builds all 40 route sheets, ONWARD, RETURN, and PROCESSING_STATUS."""
        print("[ExcelEngine] Initializing consolidated workbook from references...")
        wb_own = openpyxl.load_workbook(self.ref_ownward_path, data_only=False)
        wb_ret = openpyxl.load_workbook(self.ref_return_path, data_only=False)

        # 1. Copy ONWARD summary sheet
        if "ONWARD" in wb_own.sheetnames:
            dst_onward = self.wb.create_sheet("ONWARD")
            self._copy_sheet_data(wb_own["ONWARD"], dst_onward)

        # 2. Copy existing route sheets from OWNWARD
        ownward_routes = [
            "PUNE HYDRABAD ",
            "NAGPUR BENGLURU ",
            "PUNE TO AHEMDABAD",
            "PUNE JAIPUR",
            "PUNE BENGLURU",
            " CHENNAI HYDRABAD ",
            "PUNE UDAYPUR ",
            "PUNE TO INDORE",
        ]
        for sname in ownward_routes:
            if sname in wb_own.sheetnames:
                dst_ws = self.wb.create_sheet(sname)
                self._copy_sheet_data(wb_own[sname], dst_ws)

        # 3. Copy existing route sheets from RETURN
        return_routes = [
            "BENGALURU TO NAGPUR ",
            "INDORE TO PUNE ",
            "JAIPUR TO PUNE",
            "HYDRABAD TO CHENNAI ",
            "HYDRABAD TO PUNE ",
            "BENGALURU TO PUNE ",
            " UDAYPUR  TO PUNE ",
            "  AHEMDABAD TO PUNE",
        ]
        for sname in return_routes:
            if sname in wb_ret.sheetnames:
                if sname in wb_own.sheetnames:
                    self.conflicts_reported.append(
                        f"Sheet {repr(sname)} exists in both references. "
                        f"OWNWARD has old 20-col layout; RETURN has 21-col + date blocks layout (matches PUNE TO INDORE). "
                        f"Used RETURN version."
                    )
                dst_ws = self.wb.create_sheet(sname)
                self._copy_sheet_data(wb_ret[sname], dst_ws)

        # 4. Copy RETURN summary sheet
        if "RETURN" in wb_ret.sheetnames:
            dst_return = self.wb.create_sheet("RETURN")
            self._copy_sheet_data(wb_ret["RETURN"], dst_return)
            if "RETURN" in wb_own.sheetnames:
                self.conflicts_reported.append(
                    "Sheet 'RETURN' summary exists in both references. Used RETURN workbook version."
                )

        # 5. Create missing route sheets (24 routes) using PUNE TO INDORE layout
        tmpl_ws = self.wb["PUNE TO INDORE"]
        for r_info in ROUTES_40:
            sname = r_info["sheet_name"]
            if sname not in self.wb.sheetnames:
                dst_ws = self.wb.create_sheet(sname)
                self._create_missing_route_sheet(tmpl_ws, dst_ws, r_info)

        # 6. Create PROCESSING_STATUS sheet
        self._init_processing_status_sheet()

        wb_own.close()
        wb_ret.close()
        print(f"[ExcelEngine] Initialized workbook with {len(self.wb.sheetnames)} sheets.")

    def _create_missing_route_sheet(self, tmpl_ws, dst_ws, r_info: Dict[str, Any]):
        """Creates a missing route sheet by cloning header structure and styles from PUNE TO INDORE."""
        for col_letter, cdim in tmpl_ws.column_dimensions.items():
            dst_ws.column_dimensions[col_letter].width = cdim.width
            dst_ws.column_dimensions[col_letter].hidden = cdim.hidden

        style_cache = {}
        for r_idx in [1, 2]:
            if r_idx in tmpl_ws.row_dimensions:
                dst_ws.row_dimensions[r_idx].height = tmpl_ws.row_dimensions[r_idx].height
            for c_idx in range(1, tmpl_ws.max_column + 1):
                src_cell = tmpl_ws.cell(r_idx, c_idx)
                dst_cell = dst_ws.cell(r_idx, c_idx, value=src_cell.value)
                if src_cell.has_style:
                    sid = src_cell._style
                    if sid not in style_cache:
                        style_cache[sid] = (
                            copy(src_cell.font),
                            copy(src_cell.border),
                            copy(src_cell.fill),
                            src_cell.number_format,
                            copy(src_cell.alignment),
                        )
                    f, b, fl, nf, a = style_cache[sid]
                    dst_cell.font = f
                    dst_cell.border = b
                    dst_cell.fill = fl
                    dst_cell.number_format = nf
                    dst_cell.alignment = a

        dst_ws.freeze_panes = tmpl_ws.freeze_panes

    def _init_processing_status_sheet(self):
        """Creates the PROCESSING_STATUS sheet with required 15 columns."""
        ws = self.wb.create_sheet("PROCESSING_STATUS")
        headers = [
            "Route Name",
            "Origin",
            "Destination",
            "Requested Travel Date",
            "RedBus doj",
            "Status",
            "Buses Reported",
            "Buses Collected",
            "Buses Written",
            "New Rows Added",
            "Existing Rows Updated",
            "Seat Layouts Verified",
            "Blank Cells",
            "Error Details",
            "Timestamp",
        ]
        ws.row_dimensions[1].height = 24.0
        header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        border = Border(
            left=Side(style="thin", color="D3D3D3"),
            right=Side(style="thin", color="D3D3D3"),
            top=Side(style="thin", color="D3D3D3"),
            bottom=Side(style="thin", color="D3D3D3"),
        )
        for col_idx, h in enumerate(headers, 1):
            cell = ws.cell(1, col_idx, h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
            ws.column_dimensions[get_column_letter(col_idx)].width = max(len(h) + 4, 15)
        ws.freeze_panes = "A2"

    def find_or_add_date_pair(self, ws, travel_date: date) -> Tuple[int, int]:
        """
        Locates the (booked_col, rate_col) pair for travel_date by real date in Row 1.
        If missing, appends the pair at the end in the same style (only for 23-30 Oct).
        """
        target_iso = travel_date.strftime("%Y-%m-%d")
        
        for c in range(1, ws.max_column + 1):
            v = ws.cell(1, c).value
            d_norm = normalize_date_val(v)
            if d_norm == target_iso:
                return c, c + 1

        # Date not found: append at end
        booked_col = ws.max_column + 1
        rate_col = booked_col + 1

        sample_b = ws.cell(2, 22) if ws.max_column >= 22 else None

        c_b1 = ws.cell(1, booked_col, travel_date)
        c_r1 = ws.cell(1, rate_col, None)
        c_b1.number_format = "yyyy-mm-dd"

        c_b2 = ws.cell(2, booked_col, "BOOKED")
        c_r2 = ws.cell(2, rate_col, "RATE")

        if sample_b and sample_b.has_style:
            for cell in [c_b1, c_r1, c_b2, c_r2]:
                cell.font = copy(sample_b.font)
                cell.border = copy(sample_b.border)
                cell.fill = copy(sample_b.fill)
                cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.column_dimensions[get_column_letter(booked_col)].width = 12.0
        ws.column_dimensions[get_column_letter(rate_col)].width = 12.0

        return booked_col, rate_col

    def update_route_date_data(
        self,
        sheet_name: str,
        listings: List[Dict[str, Any]],
        travel_date: date,
    ) -> Dict[str, Any]:
        """
        Matches each service by Operator + Route + Dep Time + Dep Point.
        Existing service: writes BOOKED and RATE into date pair.
        New service: appends new row with A-U values, formulas, and date pair.
        Never overwrites row 2 labels or formula cells.
        """
        if sheet_name not in self.wb.sheetnames:
            return {
                "buses_written": 0,
                "new_rows_added": 0,
                "existing_updated": 0,
                "blank_cells": 0,
            }

        ws = self.wb[sheet_name]
        booked_col, rate_col = self.find_or_add_date_pair(ws, travel_date)

        # Build set of coordinates covered by any array formula ranges on this sheet
        array_coords = set()
        for top_left, ref_range in getattr(ws, "array_formulae", {}).items():
            try:
                from openpyxl.utils.cell import range_boundaries
                min_c, min_r, max_c, max_r = range_boundaries(str(ref_range))
                for ar in range(min_r, max_r + 1):
                    for ac in range(min_c, max_c + 1):
                        array_coords.add((ar, ac))
            except Exception:
                pass

        existing_index: Dict[Tuple[str, str, str, str], int] = {}
        for r in range(2, ws.max_row + 1):
            op = ws.cell(r, 1).value
            rt = ws.cell(r, 3).value
            dp_pt = ws.cell(r, 15).value
            dp_tm = ws.cell(r, 16).value
            if op:
                comp_key = (_norm(op), _norm_route(rt), _norm_time(dp_tm), _norm(dp_pt))
                if comp_key not in existing_index:
                    existing_index[comp_key] = r

        new_rows = 0
        existing_updated = 0
        blank_cells = 0

        for bus in listings:
            comp_key = (
                _norm(bus.get("Operator")),
                _norm_route(bus.get("Route")),
                _norm_time(bus.get("Dep Time")),
                _norm(bus.get("Dep Point")),
            )

            booked_val = bus.get("Booked Seats")
            rate_val = bus.get("Date Rate")

            if comp_key in existing_index:
                r_idx = existing_index[comp_key]
                if r_idx == 2:
                    self.first_row_buses_not_filled.append(
                        (sheet_name, travel_date.strftime("%Y-%m-%d"), bus.get("Operator", ""))
                    )
                    continue

                cell_b = ws.cell(r_idx, booked_col)
                cell_r = ws.cell(r_idx, rate_col)

                is_b_formula = (
                    (r_idx, booked_col) in array_coords
                    or cell_b.data_type == "f"
                    or (cell_b.value is not None and str(cell_b.value).startswith("="))
                )
                if is_b_formula:
                    self.skipped_formula_cells.append(
                        (sheet_name, travel_date.strftime("%Y-%m-%d"), cell_b.coordinate, str(cell_b.value))
                    )
                else:
                    cell_b.value = booked_val
                    cell_b.alignment = Alignment(horizontal="right", vertical="center")

                is_r_formula = (
                    (r_idx, rate_col) in array_coords
                    or cell_r.data_type == "f"
                    or (cell_r.value is not None and str(cell_r.value).startswith("="))
                )
                if is_r_formula:
                    self.skipped_formula_cells.append(
                        (sheet_name, travel_date.strftime("%Y-%m-%d"), cell_r.coordinate, str(cell_r.value))
                    )
                else:
                    cell_r.value = rate_val
                    cell_r.alignment = Alignment(horizontal="right", vertical="center")

                existing_updated += 1
            else:
                r_idx = ws.max_row + 1
                new_rows += 1
                existing_index[comp_key] = r_idx

                ws.row_dimensions[r_idx].height = 20.0
                self._populate_new_bus_row(ws, r_idx, bus, travel_date)

                cell_b = ws.cell(r_idx, booked_col, booked_val)
                cell_r = ws.cell(r_idx, rate_col, rate_val)
                cell_b.alignment = Alignment(horizontal="right", vertical="center")
                cell_r.alignment = Alignment(horizontal="right", vertical="center")

            if booked_val is None:
                blank_cells += 1
            if rate_val is None:
                blank_cells += 1

        return {
            "buses_written": existing_updated + new_rows,
            "new_rows_added": new_rows,
            "existing_updated": existing_updated,
            "blank_cells": blank_cells,
        }

    def _populate_new_bus_row(self, ws, r_idx: int, bus: Dict[str, Any], travel_date: date):
        """Populates columns A-U for a new bus row with standard values, formulas, and styles."""
        # Col 1: Operator
        c1 = ws.cell(r_idx, 1, bus.get("Operator"))
        c1.alignment = Alignment(horizontal="left", vertical="center")

        # Col 2: Booking Time
        c2 = ws.cell(r_idx, 2, datetime.combine(travel_date, datetime.min.time()))
        c2.number_format = "yyyy-mm-dd"
        c2.alignment = Alignment(horizontal="center", vertical="center")

        # Col 3: Route
        c3 = ws.cell(r_idx, 3, bus.get("Route"))
        c3.alignment = Alignment(horizontal="left", vertical="center")

        # Col 4: State
        c4 = ws.cell(r_idx, 4, bus.get("State"))
        c4.alignment = Alignment(horizontal="left", vertical="center")

        # Col 5: Km
        c5 = ws.cell(r_idx, 5, bus.get("Km"))
        c5.number_format = "#,##0"
        c5.alignment = Alignment(horizontal="right", vertical="center")

        # Col 6: Model Type
        c6 = ws.cell(r_idx, 6, bus.get("Model Type"))
        c6.alignment = Alignment(horizontal="left", vertical="center")

        # Col 7: Booked Seats
        c7 = ws.cell(r_idx, 7, bus.get("Booked Seats"))
        c7.number_format = "#,##0"
        c7.alignment = Alignment(horizontal="right", vertical="center")

        # Col 8: Total Seats
        c8 = ws.cell(r_idx, 8, bus.get("Total Seats"))
        c8.number_format = "#,##0"
        c8.alignment = Alignment(horizontal="right", vertical="center")

        # Col 9: Book Percent formula
        c9 = ws.cell(r_idx, 9, f"=G{r_idx}/H{r_idx}*100")
        c9.number_format = "0.00"
        c9.alignment = Alignment(horizontal="right", vertical="center")

        # Col 10: Average Rate
        c10 = ws.cell(r_idx, 10, bus.get("Average Rate"))
        c10.number_format = "#,##0"
        c10.alignment = Alignment(horizontal="right", vertical="center")

        # Col 11: Basic Rate
        c11 = ws.cell(r_idx, 11, bus.get("Basic Rate"))
        c11.number_format = "#,##0"
        c11.alignment = Alignment(horizontal="right", vertical="center")

        # Col 12: Basic per Rate high formula
        c12 = ws.cell(r_idx, 12, f"=(K{r_idx}-J{r_idx})/K{r_idx}*100")
        c12.number_format = "0.00"
        c12.alignment = Alignment(horizontal="right", vertical="center")

        # Col 13: Actual Rate
        c13 = ws.cell(r_idx, 13, bus.get("Actual Rate"))
        c13.number_format = "#,##0"
        c13.alignment = Alignment(horizontal="right", vertical="center")

        # Col 14: Discount formula
        c14 = ws.cell(r_idx, 14, f"=(K{r_idx}-M{r_idx})/K{r_idx}*100")
        c14.number_format = "0.00"
        c14.alignment = Alignment(horizontal="right", vertical="center")

        # Col 15: Dep Point
        c15 = ws.cell(r_idx, 15, bus.get("Dep Point"))
        c15.alignment = Alignment(horizontal="left", vertical="center")

        # Col 16: Dep Time
        c16 = ws.cell(r_idx, 16, bus.get("Dep Time"))
        c16.number_format = "yyyy-mm-dd hh:mm:ss"
        c16.alignment = Alignment(horizontal="center", vertical="center")

        # Col 17: Arr point
        c17 = ws.cell(r_idx, 17, bus.get("Arr point"))
        c17.alignment = Alignment(horizontal="left", vertical="center")

        # Col 18: Arr Time
        c18 = ws.cell(r_idx, 18, bus.get("Arr Time"))
        c18.number_format = "yyyy-mm-dd hh:mm:ss"
        c18.alignment = Alignment(horizontal="center", vertical="center")

        # Col 19: Total Runing Hrs formula
        c19 = ws.cell(r_idx, 19, f"=MOD(R{r_idx}-P{r_idx},1*24)")
        c19.number_format = "hh:mm:ss"
        c19.alignment = Alignment(horizontal="center", vertical="center")

        # Col 20: Washroom
        c20 = ws.cell(r_idx, 20, bus.get("Washroom"))
        c20.alignment = Alignment(horizontal="center", vertical="center")

        # Col 21: Bus Routes
        c21 = ws.cell(r_idx, 21, bus.get("Bus Routes"))
        c21.alignment = Alignment(horizontal="left", vertical="center")

    def record_audit_entry(self, record: Dict[str, Any]):
        """Adds or updates an execution record for PROCESSING_STATUS without raw listings."""
        clean_rec = {k: v for k, v in record.items() if k != "listings"}
        req_d = clean_rec.get("requested_date")
        req_d_str = req_d.strftime("%Y-%m-%d") if isinstance(req_d, (datetime, date)) else str(req_d)[:10]
        clean_rec["requested_date"] = req_d_str

        key = (clean_rec.get("route_name"), req_d_str)
        for idx, existing in enumerate(self.audit_records):
            ex_d = existing.get("requested_date")
            ex_d_str = ex_d.strftime("%Y-%m-%d") if isinstance(ex_d, (datetime, date)) else str(ex_d)[:10]
            if (existing.get("route_name"), ex_d_str) == key:
                self.audit_records[idx] = clean_rec
                return
        self.audit_records.append(clean_rec)

    def write_all_audit_records(self):
        """Writes all accumulated audit records into PROCESSING_STATUS."""
        ws = self.wb["PROCESSING_STATUS"]
        target_rows = len(self.audit_records) + 1
        if ws.max_row > target_rows:
            ws.delete_rows(target_rows + 1, ws.max_row - target_rows)

        # Sort audit records by route_id and requested_date for deterministic ordering
        sorted_records = sorted(
            self.audit_records,
            key=lambda x: (int(x.get("route_id", 999)), str(x.get("requested_date", ""))),
        )

        border = Border(
            left=Side(style="thin", color="E0E0E0"),
            right=Side(style="thin", color="E0E0E0"),
            top=Side(style="thin", color="E0E0E0"),
            bottom=Side(style="thin", color="E0E0E0"),
        )
        status_colors = {
            "SUCCESS": "D4EDDA",
            "PARTIAL": "FFF3CD",
            "NO_LISTINGS": "E2E3E5",
            "FAILED": "F8D7DA",
            "BLOCKED": "F5C6CB",
            "DATE_NOT_VERIFIED": "FCE8E6",
        }

        for r_idx, rec in enumerate(sorted_records, 2):
            req_d = rec.get("requested_date")
            req_d_str = req_d.strftime("%Y-%m-%d") if isinstance(req_d, (datetime, date)) else str(req_d)[:10]

            vals = [
                rec.get("route_name"),
                rec.get("origin"),
                rec.get("destination"),
                req_d_str,
                rec.get("redbus_doj"),
                rec.get("status"),
                rec.get("buses_reported", 0),
                rec.get("buses_collected", 0),
                rec.get("buses_written", 0),
                rec.get("new_rows_added", 0),
                rec.get("existing_rows_updated", rec.get("existing_updated", 0)),
                rec.get("verified_seat_layouts", 0),
                rec.get("blank_cells", 0),
                rec.get("error_details", ""),
                rec.get("timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ]

            ws.row_dimensions[r_idx].height = 20.0
            st = rec.get("status", "")
            fill_color = status_colors.get(st, "FFFFFF")
            row_fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")

            for c_idx, val in enumerate(vals, 1):
                cell = ws.cell(r_idx, c_idx, val)
                cell.border = border
                cell.fill = row_fill
                if c_idx in [7, 8, 9, 10, 11, 12, 13]:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "#,##0"
                elif c_idx in [4, 5, 6, 15]:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center")

    def update_summary_sheets(self, target_dates: Optional[List[date]] = None):
        """
        Updates ONWARD and RETURN summary sheets with exact Volvo, Tata/Benz, Normal, and Other counts
        for each route block across the specified dates. Resolves any #VALUE! errors safely.
        """
        if not target_dates:
            # Gather unique dates from audit records, or fallback to standard dates
            d_set = set()
            for rec in self.audit_records:
                rd = rec.get("requested_date")
                if isinstance(rd, date):
                    d_set.add(rd)
                elif isinstance(rd, str) and len(rd) >= 10:
                    try:
                        d_set.add(datetime.strptime(rd[:10], "%Y-%m-%d").date())
                    except ValueError:
                        pass
            target_dates = sorted(list(d_set)) if d_set else get_required_dates()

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

        for direction, sheet_name in [("ONWARD", "ONWARD"), ("RETURN", "RETURN")]:
            if sheet_name not in self.wb.sheetnames:
                continue
            ws_sum = self.wb[sheet_name]

            # 1. Group summary rows into route blocks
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

            # 2. Update each target date
            for t_date in target_dates:
                target_iso = t_date.strftime("%Y-%m-%d")
                date_col = None
                for c in range(1, ws_sum.max_column + 1):
                    v = ws_sum.cell(1, c).value
                    if normalize_date_val(v) == target_iso:
                        date_col = c
                        break
                if date_col is None:
                    date_col = ws_sum.max_column + 1
                    c_d1 = ws_sum.cell(1, date_col, t_date)
                    c_d1.number_format = "yyyy-mm-dd"
                    ws_sum.cell(2, date_col, t_date.strftime("%a").upper())
                    ws_sum.column_dimensions[get_column_letter(date_col)].width = 12.0

                for from_c, to_c, r_rows in blocks:
                    r_info = _find_route(from_c, to_c, direction)
                    if not r_info or r_info["sheet_name"] not in self.wb.sheetnames:
                        continue
                    ws_route = self.wb[r_info["sheet_name"]]

                    # Find date pair on route sheet
                    r_bcol, r_rcol = None, None
                    for c in range(1, ws_route.max_column + 1):
                        if normalize_date_val(ws_route.cell(1, c).value) == target_iso:
                            r_bcol, r_rcol = c, c + 1
                            break

                    buses = []
                    for r in range(3, ws_route.max_row + 1):
                        op_val = ws_route.cell(r, 1).value
                        if not op_val:
                            continue
                        is_active = False
                        if r_bcol and (ws_route.cell(r, r_bcol).value is not None or ws_route.cell(r, r_rcol).value is not None):
                            is_active = True
                        elif not r_bcol:
                            bt = ws_route.cell(r, 2).value
                            if bt and normalize_date_val(bt) == target_iso:
                                is_active = True
                        if is_active:
                            buses.append({
                                "Operator": op_val,
                                "Model Type": ws_route.cell(r, 6).value,
                            })

                    counts = partition_buses_for_route_block(buses, r_rows)
                    for r_idx, label in r_rows:
                        cnt = counts.get(r_idx, 0)
                        ws_sum.cell(r_idx, date_col, value=cnt if cnt > 0 else None)

    def save_atomic(self):
        """Saves workbook atomically using temporary file with retry and copyfile fallback."""
        try:
            self.update_summary_sheets()
        except Exception as e:
            print(f"[Warning] Failed to update summary sheets: {e}")
        self.write_all_audit_records()
        scratch_dir = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scratch")
        os.makedirs(scratch_dir, exist_ok=True)
        tmp_path = os.path.join(scratch_dir, f"wb_atomic_{os.getpid()}_{int(time.time()*1000)}.xlsx")
        self.wb.save(tmp_path)

        saved = False
        for attempt in range(10):
            try:
                if os.path.exists(self.output_path):
                    os.replace(tmp_path, self.output_path)
                else:
                    shutil.move(tmp_path, self.output_path)
                saved = True
                break
            except PermissionError:
                try:
                    shutil.copyfile(tmp_path, self.output_path)
                    saved = True
                    break
                except Exception:
                    pass
                time.sleep(0.5)
            except Exception:
                time.sleep(0.5)

        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass
        if not saved:
            print(f"[Warning] Transient lock prevented saving {self.output_path} on this step; will retry on next step.", flush=True)

    def recalculate_with_excel(self) -> bool:
        """Opens the saved workbook in Excel via COM, calculates all formulas, and saves."""
        try:
            import subprocess
            cmd = f"""
            $excel = New-Object -ComObject Excel.Application
            $excel.Visible = $false
            $excel.DisplayAlerts = $false
            $wb = $excel.Workbooks.Open('{self.output_path}')
            $excel.Calculate()
            $wb.Save()
            $wb.Close()
            $excel.Quit()
            [System.GC]::Collect()
            [System.GC]::WaitForPendingFinalizers()
            """
            res = subprocess.run(
                ["powershell", "-NoProfile", "-Command", cmd],
                capture_output=True,
                text=True,
                timeout=60,
            )
            return res.returncode == 0
        except Exception as e:
            print(f"[Warning] Excel COM recalculation: {e}")
            return False
