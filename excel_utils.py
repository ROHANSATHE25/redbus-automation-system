"""
Shared Excel utility helpers for RedBus Automation:
- Freeze pane and split removal
- Permanent NEW ROUTE.xlsx template style cache and route-sheet initializer
- Pre-cached Alignment objects for high-performance openpyxl writes
"""

from copy import copy
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from paths import TEMPLATE_WORKBOOK
from config import get_india_today, resolve_date_config, resolve_reporting_period
import calendar

# Approved initial fixed December display window (01-Dec-2026 to 15-Dec-2026)
FIXED_DISPLAY_START_DATE = date(2026, 12, 1)
FIXED_DISPLAY_END_DATE = date(2026, 12, 15)


def resolve_full_month_period(reference_date: date) -> Tuple[date, date]:
    """Returns (first_day_of_month, last_day_of_month) for `reference_date`."""
    last_day = calendar.monthrange(reference_date.year, reference_date.month)[1]
    return (
        date(reference_date.year, reference_date.month, 1),
        date(reference_date.year, reference_date.month, last_day),
    )


def get_fixed_display_dates(
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    reference_date: Optional[date] = None,
) -> List[date]:
    """
    Returns the full-month display date axis (01..month_end, e.g. 01–31 Dec 2026)
    for route sheets & TASK2_BOOKED_RATE so days 1..15 and 16..31 always appear
    in their permanent calendar-date column positions without overwriting 1..15.
    """
    if start_date is not None and end_date is not None:
        s, e = start_date, end_date
    elif reference_date is not None:
        s, e = resolve_full_month_period(reference_date)
    else:
        ref = get_india_today()
        s, e = resolve_full_month_period(ref)
    return [s + timedelta(days=i) for i in range((e - s).days + 1)]

# Exact 21-column header sequence from NEW ROUTE.xlsx (Cols A..U)
NEW_ROUTE_HEADERS: List[str] = [
    "Operator",
    "Booking Time",
    "Route",
    "State",
    "Km",
    "Model Type",
    "Booked Seats",
    "Total Seats",
    "Book Percent",
    "Average Rate",
    "Basic Rate",
    "Basic per Rate high",
    "Actual Rate",
    "Discount",
    "Dep Point",
    "Dep Time",
    "Arr Point",
    "Arr Time",
    "Total Runing Hrs",
    "Washroom",
    "Bus Routes",
]

# Pre-cached Alignment singletons (avoids instantiating thousands of Alignment objects per run)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")
ALIGN_CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)


def clear_freeze_and_splits(wb) -> None:
    """Removes freeze panes, split panes, and resets scroll views on every worksheet."""
    for ws in wb.worksheets:
        ws.freeze_panes = None
        if ws.views and ws.views.sheetView:
            sv = ws.views.sheetView[0]
            sv.pane = None
            sv.selection = []
            sv.topLeftCell = "A1"


def verify_no_freeze_panes(wb) -> Tuple[bool, List[str]]:
    """Verifies that no worksheet in `wb` has active freeze panes or split panes."""
    offenders: List[str] = []
    for ws in wb.worksheets:
        if ws.freeze_panes is not None:
            offenders.append(f"{ws.title}:freeze_panes={ws.freeze_panes}")
            continue
        if ws.views and ws.views.sheetView:
            sv = ws.views.sheetView[0]
            if getattr(sv, "pane", None) is not None:
                offenders.append(f"{ws.title}:pane={sv.pane}")
    return (len(offenders) == 0, offenders)


def _copy_cell_style_dict(cell) -> Dict[str, Any]:
    return {
        "font": copy(cell.font) if cell.has_style else None,
        "fill": copy(cell.fill) if cell.has_style else None,
        "border": copy(cell.border) if cell.has_style else None,
        "alignment": copy(cell.alignment) if cell.has_style else None,
        "number_format": cell.number_format,
    }


def _apply_style_dict(cell, style: Optional[Dict[str, Any]]) -> None:
    if not style:
        return
    if style.get("font") is not None:
        cell.font = copy(style["font"])
    if style.get("fill") is not None:
        cell.fill = copy(style["fill"])
    if style.get("border") is not None:
        cell.border = copy(style["border"])
    if style.get("alignment") is not None:
        cell.alignment = copy(style["alignment"])
    if style.get("number_format") is not None:
        cell.number_format = style["number_format"]


class _TemplateCache:
    """Loads NEW ROUTE.xlsx once and caches all structural & visual styles."""

    def __init__(self) -> None:
        self._loaded = False
        self.template_path: Optional[Path] = None
        self.row1_height: float = 20.1
        self.row2_height: float = 20.1
        self.base_col_widths: Dict[int, float] = {}
        self.base_r1_styles: Dict[int, Dict[str, Any]] = {}
        self.base_r2_styles: Dict[int, Dict[str, Any]] = {}
        self.date_left_width: float = 13.0
        self.date_right_width: float = 13.0
        self.date_r1_left_style: Optional[Dict[str, Any]] = None
        self.date_r1_right_style: Optional[Dict[str, Any]] = None
        self.date_r2_booked_style: Optional[Dict[str, Any]] = None
        self.date_r2_rate_style: Optional[Dict[str, Any]] = None

    def ensure_loaded(self, template_path: Optional[Path] = None) -> bool:
        path = Path(template_path) if template_path else TEMPLATE_WORKBOOK
        if self._loaded and self.template_path == path:
            return True
        if not path.is_file():
            return False

        wb = openpyxl.load_workbook(str(path), data_only=False)
        try:
            ws = wb.active
            self.row1_height = ws.row_dimensions[1].height or 20.1
            self.row2_height = ws.row_dimensions[2].height or 20.1
            for c in range(1, 22):
                col_l = get_column_letter(c)
                w = ws.column_dimensions[col_l].width
                self.base_col_widths[c] = float(w) if w else 13.0
                self.base_r1_styles[c] = _copy_cell_style_dict(ws.cell(1, c))
                self.base_r2_styles[c] = _copy_cell_style_dict(ws.cell(2, c))

            w_v = ws.column_dimensions["V"].width
            w_w = ws.column_dimensions["W"].width
            self.date_left_width = float(w_v) if w_v else 13.0
            self.date_right_width = float(w_w) if w_w else 13.0
            self.date_r1_left_style = _copy_cell_style_dict(ws.cell(1, 22))
            self.date_r1_right_style = _copy_cell_style_dict(ws.cell(1, 23))
            self.date_r2_booked_style = _copy_cell_style_dict(ws.cell(2, 22))
            self.date_r2_rate_style = _copy_cell_style_dict(ws.cell(2, 23))
            self.template_path = path
            self._loaded = True
            return True
        finally:
            wb.close()


TEMPLATE_CACHE = _TemplateCache()


def apply_new_route_template(
    ws,
    active_dates: List[date],
    template_path: Optional[Path] = None,
) -> Dict[str, Tuple[int, int]]:
    """
    Applies the permanent NEW ROUTE.xlsx format to worksheet `ws`:
    - Exact 21 headers in Row 1 (Cols A..U) with exact template fonts, fills, borders,
      alignments, number formats, row heights, and column widths.
    - From Column V (col 22) onward: merged date header pairs (V1:W1, X1:Y1, ...)
      with Row 2 subheaders BOOKED and RATE for each date in `active_dates`.
    - Removes any stale/expired date headers from Row 1 & Row 2 in Cols V+.
    Returns mapping {"YYYY-MM-DD": (booked_col, rate_col)}.
    """
    loaded = TEMPLATE_CACHE.ensure_loaded(template_path)

    ws.freeze_panes = None
    ws.row_dimensions[1].height = TEMPLATE_CACHE.row1_height if loaded else 20.1
    ws.row_dimensions[2].height = TEMPLATE_CACHE.row2_height if loaded else 20.1

    fallback_hdr_fill = PatternFill(start_color="B4C6E7", end_color="B4C6E7", fill_type="solid")
    fallback_hdr_font = Font(name="Calibri", size=11, bold=True, color="000000")
    fallback_sub_font = Font(name="Calibri", size=11, bold=False, color="000000")
    fallback_border = Border(
        left=Side(style="thin", color="D3D3D3"),
        right=Side(style="thin", color="D3D3D3"),
        top=Side(style="thin", color="D3D3D3"),
        bottom=Side(style="thin", color="D3D3D3"),
    )

    # 1. Fixed 21 columns (A..U); enforce >=19.0 width on Dep Time (P=16) & Arr Time (R=18) so full datetimes never show ########
    for c_idx, h_name in enumerate(NEW_ROUTE_HEADERS, start=1):
        col_l = get_column_letter(c_idx)
        base_w = TEMPLATE_CACHE.base_col_widths.get(c_idx, 13.0) if loaded else 13.0
        if c_idx in (16, 18):
            base_w = max(base_w, 19.0)
        ws.column_dimensions[col_l].width = base_w
        c1 = ws.cell(1, c_idx, h_name)
        c2 = ws.cell(2, c_idx, None)
        if loaded:
            _apply_style_dict(c1, TEMPLATE_CACHE.base_r1_styles.get(c_idx))
            _apply_style_dict(c2, TEMPLATE_CACHE.base_r2_styles.get(c_idx))
        else:
            c1.fill = fallback_hdr_fill
            c1.font = fallback_hdr_font
            c1.border = fallback_border
            c1.alignment = ALIGN_CENTER_WRAP

    # Derive reporting-period display axis covering active_dates (preserves exact 01–15 Dec 2026
    # 51-column layout while automatically supporting 16–31 Dec 2026 and all subsequent months/leap years)
    if active_dates:
        min_d = min(active_dates)
        max_d = max(active_dates)
        m_start, _ = resolve_full_month_period(min_d)
        _, m_end = resolve_full_month_period(max_d)
        disp_start = min(m_start, min_d)
        disp_end = max(m_end, max_d)
        display_dates = get_fixed_display_dates(start_date=disp_start, end_date=disp_end)
    else:
        display_dates = get_fixed_display_dates()
    active_iso_set = {d.strftime("%Y-%m-%d") for d in (active_dates or [])}

    # Phase 10: Explicit date-aware data migration BEFORE modifying date headers.
    orig_date_cols: Dict[str, Tuple[int, int]] = {}
    max_existing_col = max(ws.max_column, 21 + 2 * len(display_dates))
    c_scan = 22
    while c_scan <= max_existing_col:
        hdr_v = ws.cell(1, c_scan).value
        parsed_d: Optional[date] = None
        if isinstance(hdr_v, datetime):
            parsed_d = hdr_v.date()
        elif isinstance(hdr_v, date):
            parsed_d = hdr_v
        elif isinstance(hdr_v, str) and hdr_v.strip():
            s_hdr = hdr_v.strip()
            for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%m-%d-%y", "%d-%b-%Y", "%d-%b-%y"):
                try:
                    parsed_d = datetime.strptime(s_hdr, fmt).date()
                    break
                except ValueError:
                    continue
        if parsed_d is not None:
            orig_date_cols[parsed_d.strftime("%Y-%m-%d")] = (c_scan, c_scan + 1)
            c_scan += 2
        else:
            c_scan += 1

    captured_values: Dict[Tuple[int, str], Tuple[Any, Any]] = {}
    if orig_date_cols and ws.max_row >= 3:
        for r_idx in range(3, ws.max_row + 1):
            for d_iso, (ob_col, or_col) in orig_date_cols.items():
                bv = ws.cell(r_idx, ob_col).value
                rv = ws.cell(r_idx, or_col).value
                if bv is not None or rv is not None:
                    captured_values[(r_idx, d_iso)] = (bv, rv)
            for c_clr in range(22, max_existing_col + 1):
                ws.cell(r_idx, c_clr).value = None

    # 2. Unmerge any existing Row 1 merges in Cols V+ (col >= 22) to prevent overlap/duplicates
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row == 1 and rng.max_row == 1 and rng.min_col >= 22:
            ws.unmerge_cells(str(rng))

    # Clear old Row 1 & Row 2 values in Cols V+ before writing permanent 01–15 Dec dates
    for c in range(22, max_existing_col + 1):
        ws.cell(1, c).value = None
        ws.cell(2, c).value = None

    # 3. Build fixed December date-pair columns from Column V (col 22) to AY (col 51)
    date_col_map: Dict[str, Tuple[int, int]] = {}
    seen_iso: set = set()
    curr_col = 22

    for d in display_dates:
        d_iso = d.strftime("%Y-%m-%d")
        if d_iso in seen_iso:
            continue
        seen_iso.add(d_iso)

        b_col = curr_col
        r_col = curr_col + 1
        b_let = get_column_letter(b_col)
        r_let = get_column_letter(r_col)

        ws.column_dimensions[b_let].width = TEMPLATE_CACHE.date_left_width if loaded else 13.0
        ws.column_dimensions[r_let].width = TEMPLATE_CACHE.date_right_width if loaded else 13.0

        c1_l = ws.cell(1, b_col, datetime(d.year, d.month, d.day))
        c1_r = ws.cell(1, r_col, None)
        c2_b = ws.cell(2, b_col, "BOOKED")
        c2_r = ws.cell(2, r_col, "RATE")

        if loaded:
            _apply_style_dict(c1_l, TEMPLATE_CACHE.date_r1_left_style)
            _apply_style_dict(c1_r, TEMPLATE_CACHE.date_r1_right_style)
            _apply_style_dict(c2_b, TEMPLATE_CACHE.date_r2_booked_style)
            _apply_style_dict(c2_r, TEMPLATE_CACHE.date_r2_rate_style)
            c1_l.number_format = "mm-dd-yy"
        else:
            c1_l.fill = fallback_hdr_fill
            c1_l.font = fallback_sub_font
            c1_l.border = fallback_border
            c1_l.alignment = ALIGN_CENTER
            c1_l.number_format = "mm-dd-yy"
            c2_b.fill = fallback_hdr_fill
            c2_b.font = fallback_sub_font
            c2_b.border = fallback_border
            c2_b.alignment = ALIGN_CENTER
            c2_r.fill = fallback_hdr_fill
            c2_r.font = fallback_sub_font
            c2_r.border = fallback_border
            c2_r.alignment = ALIGN_CENTER

        ws.merge_cells(start_row=1, start_column=b_col, end_row=1, end_column=r_col)
        date_col_map[d_iso] = (b_col, r_col)
        curr_col += 2

    # 4. Remap ONLY valid active-date values into their exact permanent columns (expired dates remain blank)
    if captured_values:
        for (r_idx, d_iso), (bv, rv) in captured_values.items():
            if d_iso in active_iso_set and d_iso in date_col_map:
                nb_col, nr_col = date_col_map[d_iso]
                if bv is not None:
                    ws.cell(r_idx, nb_col).value = bv
                if rv is not None:
                    ws.cell(r_idx, nr_col).value = rv

    return date_col_map
