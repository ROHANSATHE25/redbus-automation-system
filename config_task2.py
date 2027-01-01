"""
Task 2 Configuration and Route Mapping for RedBus Automation — December 2026.
Dynamic active date range: max(current India date, 1 Dec 2026) through fixed 15 Dec 2026 inclusive.
Does NOT automatically extend beyond 15 December 2026.
Uses all 40 authoritative onward and return routes from config.py.
"""

from datetime import date, datetime, timedelta
from typing import List, Optional

from config import (
    ROUTES_40,
    BROWSER_CONFIG,
    AMENITY_TOILET_ID,
    BUS_MODELS,
    MIN_VALID_OPERATIONAL_DATE,
    MAX_VALID_OPERATIONAL_DATE,
    TASK1_WINDOW_MIN_DATE as TASK1_MIN_DATE,
    TASK2_WINDOW_MIN_DATE as TASK2_MIN_DATE,
    TASK2_WINDOW_END_DATE as TASK2_HARD_END_DATE,
    resolve_date_config,
    resolve_reporting_period,
)

# Dynamic effective start and end dates resolved from Asia/Kolkata
_res = resolve_date_config()
TASK2_DEFAULT_START = _res.task2_effective_start_date or _res.reporting_period_start
TASK2_DEFAULT_END = _res.task2_end_date

# Backwards compatibility aliases
START_DATE = TASK2_DEFAULT_START
END_DATE = TASK2_DEFAULT_END


def get_task2_active_dates(now_override: Optional[datetime] = None) -> List[date]:
    """
    Returns currently active Task 2 dates: max(today_ist, 1 Dec 2026) .. 15 Dec 2026.
    Returns empty list when the Task 2 window has expired (after 15 Dec 2026).
    """
    return list(resolve_date_config(now_override=now_override).task2_active_dates)


def is_task2_window_expired(now_override: Optional[datetime] = None) -> bool:
    """Returns True when current India date is strictly after TASK2_HARD_END_DATE (15 Dec 2026)."""
    return resolve_date_config(now_override=now_override).task2_window_expired


def get_required_dates(
    start: Optional[date] = None,
    end: Optional[date] = None,
    now_override: Optional[datetime] = None,
) -> List[date]:
    """
    Generates consecutive Task 2 travel dates from start through end.
    - Preserves explicitly supplied user date ranges (including historical reruns
      and future reporting periods like 16–31 Dec 2026 or 2027+).
    - When omitted, defaults to the active dynamic Asia/Kolkata reporting window.
    """
    res = resolve_date_config(now_override=now_override)
    if start is None:
        if res.task2_window_expired:
            return []
        s = res.task2_effective_start_date or res.reporting_period_start
    else:
        s = validate_date(start)

    if end is None:
        # Derive reporting period end for explicit start, or active period end
        _, p_end = resolve_reporting_period(s)
        e = p_end if start is not None else res.task2_end_date
    else:
        e = validate_date(end)

    if s > e:
        raise ValueError(f"Start date {s} cannot be after end date {e}")

    dates: List[date] = []
    curr = s
    while curr <= e:
        dates.append(curr)
        curr += timedelta(days=1)
    return dates


def validate_date(d: date) -> date:
    """Validates a Task 2 calendar date without hardcoded monthly/annual expiry."""
    if isinstance(d, datetime):
        d = d.date()
    if not isinstance(d, date):
        raise ValueError(f"Expected datetime.date, got {type(d).__name__}: {d!r}")
    if d < MIN_VALID_OPERATIONAL_DATE or d > MAX_VALID_OPERATIONAL_DATE:
        raise ValueError(
            f"Date {d} is outside valid operational calendar bounds "
            f"({MIN_VALID_OPERATIONAL_DATE} to {MAX_VALID_OPERATIONAL_DATE})"
        )
    return d


# All 40 routes are authoritative
TASK2_ROUTES_40 = ROUTES_40
# Backwards compatibility alias
TASK2_ROUTES_16 = [r for r in ROUTES_40 if r["id"] in [1, 2, 3, 4, 5, 6, 7, 8, 21, 22, 23, 24, 25, 26, 27, 28]]
