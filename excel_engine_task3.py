"""
Replacement Excel Engine for Task 3: Historical Comparison Workbook.

Generates TASK3_01_TO_15_DEC_2026.xlsx matching TASK3_DEC_01_TO_15_2026_FINAL_REFERENCE.xlsx:
- Exactly 40 route worksheets in alphabetical order (no summary/index sheets).
- Both axes (Collection Date & Journey Date) cover 01-Dec-2026 through 15-Dec-2026 (15 dates).
- Actual Excel datetime objects formatted dd-mmm-yyyy.
- Full-width blue visual hierarchy across all 17 columns (A..Q) for every bus block:
    Metadata row  : #17365D (Dark Navy), White Bold Calibri 11pt, height 32.0
    Date header   : #24557D (Blue), White Bold Calibri 11pt, height 20.0
    BOOKED SEATS  : #DCE6F1 (Light Blue), #17365D Calibri 11pt, height 20.0, format 0
    ACTUAL RATE   : #EAF1F8 (Soft Blue), #17365D Calibri 11pt, height 20.0, format #,##0 or #,##0.##
- Freeze panes at C6.
- Atomic save with temporary workbook, reopen & validation, fsync, and os.replace().
"""

import os
import time
import uuid
import zipfile
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config_task3 import (
    DEFAULT_START_DATE,
    TASK3_EXACT_WORKSHEET_NAMES,
    TASK3_HARD_END_DATE,
    TASK3_ROUTES_40,
    get_task3_dates,
    get_task3_output_filename,
    get_task3_visible_collection_dates,
)
from paths import OUTPUT_DIR


def _is_whole_number(val: float) -> bool:
    return abs(val - round(val)) < 1e-9


class Task3ExcelEngine:
    """High-performance historical comparison Excel builder for Task 3."""

    def __init__(
        self,
        output_path: Optional[str] = None,
        start_date: Optional[date] = None,
        end_date: Optional[date] = None,
        current_ist_date: Optional[date] = None,
    ):
        if start_date is not None and end_date is not None:
            self.start_date = start_date
            self.end_date = end_date
        else:
            from config import resolve_date_config, resolve_reporting_period
            res_cfg = resolve_date_config(collection_date_override=current_ist_date)
            if start_date is not None:
                self.start_date = start_date
                _, self.end_date = resolve_reporting_period(self.start_date)
            elif end_date is not None:
                self.end_date = end_date
                self.start_date, _ = resolve_reporting_period(self.end_date)
            else:
                self.start_date = res_cfg.reporting_period_start
                self.end_date = res_cfg.reporting_period_end
        self.current_ist_date = current_ist_date
        # Horizontal Journey Dates: permanently fixed 01-Dec-2026 .. 15-Dec-2026 (15 cols)
        self.dates: List[date] = get_task3_dates(self.start_date, self.end_date)
        self.date_isos: List[str] = [d.strftime("%Y-%m-%d") for d in self.dates]
        # Vertical Collection Dates: dynamically expand from start_date .. min(current_ist_date, end_date)
        self.visible_collection_dates: List[date] = get_task3_visible_collection_dates(
            self.start_date,
            self.end_date,
            current_ist_date=current_ist_date,
        )
        self.visible_collection_date_isos: List[str] = [
            d.strftime("%Y-%m-%d") for d in self.visible_collection_dates
        ]
        self.total_cols: int = 2 + len(self.dates)  # Cols A, B + 15 Journey Dates = 17 (A..Q)

        default_name = get_task3_output_filename(self.start_date, self.end_date)
        self.output_path = output_path or str(OUTPUT_DIR / default_name)

        # Pre-cached reference styles (zero per-cell style object churn)
        self.fill_meta = PatternFill(start_color="17365D", end_color="17365D", fill_type="solid")
        self.fill_date_hdr = PatternFill(start_color="24557D", end_color="24557D", fill_type="solid")
        self.fill_booked = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
        self.fill_rate = PatternFill(start_color="EAF1F8", end_color="EAF1F8", fill_type="solid")

        self.font_title = Font(name="Calibri", size=16, bold=True, color="17365D")
        self.font_subtitle = Font(name="Calibri", size=11, bold=False, color="526D89")
        self.font_white_bold = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        self.font_data = Font(name="Calibri", size=11, bold=False, color="17365D")
        self.font_metric = Font(name="Calibri", size=11, bold=True, color="17365D")

        thin_side = Side(style="thin", color="B8CCE4")
        self.border_grid = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        self.align_left = Alignment(horizontal="left", vertical="center")
        self.align_center = Alignment(horizontal="center", vertical="center")
        self.align_right = Alignment(horizontal="right", vertical="center")

        self.wb = openpyxl.Workbook()
        self.wb.remove(self.wb.active)

    def _apply_col_widths(self, ws) -> None:
        widths = {1: 18.0, 2: 34.0, 3: 18.0, 4: 30.0, 5: 18.0, 6: 26.0}
        for c in range(1, self.total_cols + 1):
            ws.column_dimensions[get_column_letter(c)].width = widths.get(c, 18.0)

    def _format_date_span(self, d_start: date, d_end: date) -> str:
        if d_start == d_end:
            return d_start.strftime("%d %B %Y")
        if d_start.month == d_end.month and d_start.year == d_end.year:
            return f"{d_start.strftime('%d')}–{d_end.strftime('%d %B %Y')}"
        return f"{d_start.strftime('%d %b %Y')} – {d_end.strftime('%d %b %Y')}"

    def _write_sheet_header(self, ws, display_route: str, has_data: bool = False) -> None:
        last_col_letter = get_column_letter(self.total_cols)
        ws.merge_cells(f"A1:{last_col_letter}1")
        ws.merge_cells(f"A2:{last_col_letter}2")

        c1 = ws.cell(1, 1, f"TASK 3 | {display_route}")
        c1.font = self.font_title
        c1.alignment = self.align_left

        journey_lbl = self._format_date_span(self.start_date, self.end_date)
        if has_data and self.visible_collection_dates:
            coll_lbl = self._format_date_span(
                self.visible_collection_dates[0],
                self.visible_collection_dates[-1],
            )
            subtitle = f"Collection dates: {coll_lbl} | Journey dates: {journey_lbl}"
        else:
            subtitle = f"Collection dates: {journey_lbl} | Verified Task 2 Historical Comparison"
        c2 = ws.cell(2, 1, subtitle)
        c2.font = self.font_subtitle
        c2.alignment = self.align_left

        self._apply_col_widths(ws)
        ws.freeze_panes = "C6"

    def _write_bus_block(
        self,
        ws,
        start_row: int,
        bus_entry: Dict[str, Any],
    ) -> int:
        """
        Writes one complete bus historical comparison block:
        - 1 Metadata row (Dark Navy #17365D across all 17 cols)
        - 1 Journey Date header row (Blue #24557D across all 17 cols)
        - 30 Metric rows (15 Collection Dates x [BOOKED SEATS #DCE6F1, ACTUAL RATE #EAF1F8])
        Returns next available row index (including 1 blank separator row).
        """
        cells_map: Dict[Tuple[str, str], Tuple[Optional[int], Optional[float]]] = bus_entry.get("cells") or {}
        bus_id = str(bus_entry.get("bus_id") or "")
        operator_name = str(bus_entry.get("operator_name") or "")
        model_name = bus_entry.get("model_name") or ""

        # Row 0 of block: Metadata row (full-width Dark Navy #17365D)
        r_meta = start_row
        ws.row_dimensions[r_meta].height = 32.0
        meta_vals = {
            1: "BUS ID",
            2: bus_id,
            3: "OPERATOR",
            4: operator_name,
            5: "MODEL",
            6: model_name,
        }
        for c in range(1, self.total_cols + 1):
            cell = ws.cell(r_meta, c, meta_vals.get(c))
            cell.fill = self.fill_meta
            cell.font = self.font_white_bold
            cell.border = self.border_grid
            cell.alignment = self.align_center if c in (1, 3, 5) else self.align_left

        # Row 1 of block: Journey Date header row (full-width Blue #24557D)
        r_hdr = start_row + 1
        ws.row_dimensions[r_hdr].height = 20.0
        c_cd = ws.cell(r_hdr, 1, "COLLECTION DATE")
        c_cd.fill = self.fill_date_hdr
        c_cd.font = self.font_white_bold
        c_cd.border = self.border_grid
        c_cd.alignment = self.align_center

        c_mt = ws.cell(r_hdr, 2, "METRIC")
        c_mt.fill = self.fill_date_hdr
        c_mt.font = self.font_white_bold
        c_mt.border = self.border_grid
        c_mt.alignment = self.align_center

        for idx, jd in enumerate(self.dates):
            col = 3 + idx
            jc = ws.cell(r_hdr, col, datetime(jd.year, jd.month, jd.day))
            jc.fill = self.fill_date_hdr
            jc.font = self.font_white_bold
            jc.border = self.border_grid
            jc.alignment = self.align_center
            jc.number_format = "dd-mmm-yyyy"

        # Dynamic vertical metric rows: 2 x len(visible_collection_dates) (never generate future rows)
        curr_r = start_row + 2
        for c_date, c_iso in zip(self.visible_collection_dates, self.visible_collection_date_isos):
            r_booked = curr_r
            r_rate = curr_r + 1
            ws.row_dimensions[r_booked].height = 20.0
            ws.row_dimensions[r_rate].height = 20.0

            # Col A: Collection Date (on BOOKED SEATS row; blank styled on ACTUAL RATE row)
            cb_date = ws.cell(r_booked, 1, datetime(c_date.year, c_date.month, c_date.day))
            cb_date.fill = self.fill_booked
            cb_date.font = self.font_data
            cb_date.border = self.border_grid
            cb_date.alignment = self.align_center
            cb_date.number_format = "dd-mmm-yyyy"

            cr_date = ws.cell(r_rate, 1, None)
            cr_date.fill = self.fill_rate
            cr_date.font = self.font_data
            cr_date.border = self.border_grid
            cr_date.alignment = self.align_center
            cr_date.number_format = "dd-mmm-yyyy"

            # Col B: Metric labels
            cb_lbl = ws.cell(r_booked, 2, "BOOKED SEATS")
            cb_lbl.fill = self.fill_booked
            cb_lbl.font = self.font_metric
            cb_lbl.border = self.border_grid
            cb_lbl.alignment = self.align_left

            cr_lbl = ws.cell(r_rate, 2, "ACTUAL RATE")
            cr_lbl.fill = self.fill_rate
            cr_lbl.font = self.font_metric
            cr_lbl.border = self.border_grid
            cr_lbl.alignment = self.align_left

            # Cols C..Q: All 15 Journey Dates with full-width blue styling
            for j_idx, j_iso in enumerate(self.date_isos):
                col = 3 + j_idx
                obs = cells_map.get((c_iso, j_iso))
                b_val = obs[0] if obs is not None else None
                r_val = obs[1] if obs is not None else None

                cb = ws.cell(r_booked, col, int(b_val) if b_val is not None else None)
                cb.fill = self.fill_booked
                cb.font = self.font_data
                cb.border = self.border_grid
                cb.alignment = self.align_right
                cb.number_format = "0"

                if r_val is not None:
                    f_rate = float(r_val)
                    write_rate = int(round(f_rate)) if _is_whole_number(f_rate) else f_rate
                    rate_fmt = "#,##0" if _is_whole_number(f_rate) else "#,##0.##"
                else:
                    write_rate = None
                    rate_fmt = "#,##0"

                cr = ws.cell(r_rate, col, write_rate)
                cr.fill = self.fill_rate
                cr.font = self.font_data
                cr.border = self.border_grid
                cr.alignment = self.align_right
                cr.number_format = rate_fmt

            curr_r += 2

        # Leave 1 blank separator row between bus blocks
        return curr_r + 1

    def build_workbook(
        self,
        historical_grid: Dict[int, Dict[str, Dict[str, Any]]],
    ) -> Dict[str, Any]:
        """Builds all 40 exact route worksheets from bulk-loaded historical observations."""
        total_blocks = 0
        routes_with_data = 0

        for route in TASK3_ROUTES_40:
            rid = int(route["id"])
            ws_name = route["task3_sheet_name"]
            display_route = route["display_route"]
            ws = self.wb.create_sheet(title=ws_name)
            route_buses = historical_grid.get(rid) or {}
            has_data = bool(route_buses)
            self._write_sheet_header(ws, display_route, has_data=has_data)

            if has_data:
                routes_with_data += 1
                next_row = 4
                for bid in sorted(route_buses.keys()):
                    next_row = self._write_bus_block(ws, next_row, route_buses[bid])
                    total_blocks += 1

        return {
            "total_sheets": len(self.wb.sheetnames),
            "routes_with_data": routes_with_data,
            "total_bus_blocks": total_blocks,
            "visible_collection_dates": len(self.visible_collection_dates),
        }

    def save_atomic(
        self,
        pre_publish_validator: Optional[Any] = None,
    ) -> Tuple[bool, str]:
        """
        Saves workbook to a temp file, validates ZIP & openpyxl reopen + exact 40 sheet names
        + optional record-level pre-publication completeness validator, flushes via fsync,
        and atomically replaces the published workbook.
        Preserves existing published file untouched if validation fails or file is locked.
        """
        dest_abs = os.path.abspath(self.output_path)
        dest_dir = os.path.dirname(dest_abs)
        os.makedirs(dest_dir, exist_ok=True)
        tmp_path = os.path.join(dest_dir, f".tmp_task3_{os.getpid()}_{time.time_ns()}_{uuid.uuid4().hex[:8]}.xlsx")

        try:
            self.wb.save(tmp_path)
            if not os.path.isfile(tmp_path) or os.path.getsize(tmp_path) <= 0:
                return False, "Temporary Task 3 workbook is missing or empty"
            if not zipfile.is_zipfile(tmp_path):
                return False, "Temporary Task 3 workbook is not a valid ZIP archive"

            # Reopen and validate exact 40 worksheet names and order
            val_wb = openpyxl.load_workbook(tmp_path, read_only=True, data_only=False)
            try:
                if val_wb.sheetnames != TASK3_EXACT_WORKSHEET_NAMES:
                    return False, f"Worksheet names mismatch: got {len(val_wb.sheetnames)} sheets"
            finally:
                val_wb.close()

            if pre_publish_validator is not None:
                gate_res = pre_publish_validator(tmp_path)
                if isinstance(gate_res, dict) and not gate_res.get("passed", False):
                    return False, f"Task 3 pre-publication completeness gate rejected candidate: {gate_res.get('reason', 'FAILED')}"

            with open(tmp_path, "rb+") as f:
                f.flush()
                os.fsync(f.fileno())

            for attempt in range(5):
                try:
                    os.replace(tmp_path, dest_abs)
                    return True, dest_abs
                except PermissionError:
                    if attempt == 4:
                        return False, f"Output workbook is locked (e.g. open in Excel): {dest_abs}"
                    time.sleep(0.3 * (attempt + 1))
            return False, f"Failed to replace {dest_abs}"
        except Exception as exc:
            return False, f"Task 3 save error: {exc}"
        finally:
            try:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
            except Exception:
                pass
