"""
Configuration and Authoritative 40-Route Worksheet Mapping for Replacement Task 3:
Historical Comparison Engine (December 2026).

- Consumes verified Task 2 observations directly (zero network requests).
- Single configurable reporting period imported from config.py (01-Dec-2026 to 15-Dec-2026).
- Exact 40 route worksheets in alphabetical order matching TASK3_DEC_01_TO_15_2026_FINAL_REFERENCE.xlsx.
"""

from datetime import date, datetime, timedelta
from typing import Any, Dict, List, Optional

from config import (
    IST_TZ,
    ROUTES_40,
    TASK3_WINDOW_MIN_DATE as DEFAULT_START_DATE,
    TASK3_WINDOW_END_DATE as TASK3_HARD_END_DATE,
    get_india_today,
    resolve_date_config,
)

# Exact 40 Task 3 worksheet names in authoritative order (no prefixes, no spaces around hyphen)
TASK3_EXACT_WORKSHEET_NAMES: List[str] = [
    "Ahmedabad-Pune",
    "Amravati-Pune",
    "Bengaluru-Goa",
    "Bengaluru-Nagpur",
    "Bengaluru-Pune",
    "Chennai-Hyderabad",
    "Dhule-Pune",
    "Goa-Bengaluru",
    "Goa-Hyderabad",
    "Goa-Pune",
    "Hyderabad-Chennai",
    "Hyderabad-Goa",
    "Hyderabad-Pune",
    "Indore-Pune",
    "Jabalpur-Pune",
    "Jaipur-Pune",
    "Jalgaon-Pune",
    "Mumbai-Vijayawada",
    "Nagpur-Bengaluru",
    "Nagpur-Pune",
    "Nanded-Pune",
    "Pune-Ahmedabad",
    "Pune-Amravati",
    "Pune-Bengaluru",
    "Pune-Dhule",
    "Pune-Goa",
    "Pune-Hyderabad",
    "Pune-Indore",
    "Pune-Jabalpur",
    "Pune-Jaipur",
    "Pune-Jalgaon",
    "Pune-Nagpur",
    "Pune-Nanded",
    "Pune-Rewa",
    "Pune-Surat",
    "Pune-Udaipur",
    "Rewa-Pune",
    "Surat-Pune",
    "Udaipur-Pune",
    "Vijayawada-Mumbai",
]


def _build_task3_routes() -> List[Dict[str, Any]]:
    by_ws_name: Dict[str, Dict[str, Any]] = {}
    for r in ROUTES_40:
        ws_name = f"{r['from_city'].strip()}-{r['to_city'].strip()}"
        entry = dict(r)
        entry["task3_sheet_name"] = ws_name
        by_ws_name[ws_name] = entry

    ordered: List[Dict[str, Any]] = []
    for name in TASK3_EXACT_WORKSHEET_NAMES:
        if name not in by_ws_name:
            raise RuntimeError(f"Configured Task 3 route worksheet '{name}' missing from ROUTES_40!")
        ordered.append(by_ws_name[name])
    return ordered


TASK3_ROUTES_40: List[Dict[str, Any]] = _build_task3_routes()
TASK3_ROUTE_BY_ID: Dict[int, Dict[str, Any]] = {int(r["id"]): r for r in TASK3_ROUTES_40}


def get_task3_output_filename(
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
) -> str:
    """Dynamically derives the Task 3 output filename from the configured reporting period."""
    s = start_date or DEFAULT_START_DATE
    e = end_date or TASK3_HARD_END_DATE
    if s.year == e.year and s.month == e.month:
        mon = s.strftime("%b").upper()
        return f"TASK3_{s.day:02d}_TO_{e.day:02d}_{mon}_{s.year}.xlsx"
    return f"TASK3_{s.strftime('%d%b%Y').upper()}_TO_{e.strftime('%d%b%Y').upper()}.xlsx"


def get_task3_dates(
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    now_override: Optional[datetime] = None,
) -> List[date]:
    """
    Generates the full configured Task 3 horizontal Journey Date axis
    (permanently fixed 01-Dec-2026 to 15-Dec-2026, 15 dates inclusive).
    """
    s = start_date or DEFAULT_START_DATE
    e = min(end_date or TASK3_HARD_END_DATE, TASK3_HARD_END_DATE)
    if s > e:
        raise ValueError(f"Task 3 start date {s} cannot be after end date {e}")
    if s < DEFAULT_START_DATE:
        raise ValueError(f"Task 3 start date {s} cannot be before reporting period start {DEFAULT_START_DATE}")
    return [s + timedelta(days=i) for i in range((e - s).days + 1)]


def get_task3_visible_collection_dates(
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    current_ist_date: Optional[date] = None,
) -> List[date]:
    """
    Generates the dynamic vertical Collection Date axis:
    visible_collection_end = min(current_ist_date, reporting_end_date)
    visible_collection_dates = inclusive_date_range(reporting_start_date, visible_collection_end)
    If current_ist_date < reporting_start_date, returns an empty list (no metric rows).
    Never generates future Collection Date rows.
    """
    s = start_date or DEFAULT_START_DATE
    e = min(end_date or TASK3_HARD_END_DATE, TASK3_HARD_END_DATE)
    if s > e:
        raise ValueError(f"Task 3 start date {s} cannot be after end date {e}")
    today_ist = current_ist_date if current_ist_date is not None else get_india_today()
    if today_ist < s:
        return []
    visible_end = min(today_ist, e)
    return [s + timedelta(days=i) for i in range((visible_end - s).days + 1)]


def validate_task3_date(d: date) -> date:
    """Enforces that date lies strictly within the configured December reporting period."""
    if d < DEFAULT_START_DATE or d > TASK3_HARD_END_DATE:
        raise ValueError(
            f"Task 3 date {d} outside configured December reporting period "
            f"({DEFAULT_START_DATE} to {TASK3_HARD_END_DATE})"
        )
    return d
