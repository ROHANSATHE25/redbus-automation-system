"""
Configuration for RedBus Automation — December 2026 Production Engine.
Centralized date-resolution mechanism (Asia/Kolkata) and authoritative 40 route directions
(20 onward, 20 return), plus browser scraping parameters.
"""

import sys
sys.dont_write_bytecode = True

from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
from typing import List, Dict, Any, Optional, Tuple

try:
    from zoneinfo import ZoneInfo
    IST_TZ = ZoneInfo("Asia/Kolkata")
except Exception:
    IST_TZ = timezone(timedelta(hours=5, minutes=30))

# ============================================================================
# CENTRALIZED DECEMBER 2026 DATE WINDOW CONFIGURATION
# Future date extensions only need to be updated here.
# ============================================================================
TASK1_WINDOW_MIN_DATE = date(2026, 12, 1)
TASK1_WINDOW_MAX_DATE = date(2026, 12, 30)

TASK2_WINDOW_MIN_DATE = date(2026, 12, 1)
TASK2_WINDOW_END_DATE = date(2026, 12, 15)  # Fixed end date; never auto-extended

TASK3_WINDOW_MIN_DATE = date(2026, 12, 1)
TASK3_WINDOW_END_DATE = TASK2_WINDOW_END_DATE


def get_india_now(now_override: Optional[datetime] = None) -> datetime:
    """Returns current timezone-aware datetime in Asia/Kolkata (IST)."""
    if now_override is not None:
        if now_override.tzinfo is None:
            return now_override.replace(tzinfo=IST_TZ)
        return now_override.astimezone(IST_TZ)
    return datetime.now(IST_TZ)


def get_india_today(now_override: Optional[datetime] = None) -> date:
    """Returns current calendar date in Asia/Kolkata (IST)."""
    return get_india_now(now_override).date()


def _date_range_tuple(start: date, end: date) -> Tuple[date, ...]:
    if start > end:
        return ()
    days = (end - start).days + 1
    return tuple(start + timedelta(days=i) for i in range(days))


@dataclass(frozen=True)
class DateResolution:
    """
    Immutable snapshot of resolved December 2026 execution dates.
    Frozen during an active run to prevent midnight-rollover drift mid-execution.
    Keeps collection_date, reference_date, travel_dates, and snapshot_timestamp distinct.
    """
    collection_date: date
    snapshot_timestamp: datetime
    snapshot_id: str

    # Task 1 selectable reference date window (1 Dec – 30 Dec 2026)
    task1_window_min: date
    task1_window_max: date
    task1_available_dates: Tuple[date, ...]
    task1_default_date: date
    task1_window_expired: bool

    # Task 2 active date window (max(today_ist, 1 Dec) – 15 Dec 2026)
    task2_window_min: date
    task2_end_date: date
    task2_effective_start_date: Optional[date]
    task2_active_dates: Tuple[date, ...]
    task2_window_expired: bool

    # Task 3 analytical window
    task3_effective_start_date: Optional[date]
    task3_end_date: date
    task3_active_dates: Tuple[date, ...]


def resolve_date_config(
    now_override: Optional[datetime] = None,
    collection_date_override: Optional[date] = None,
) -> DateResolution:
    """
    Single centralized date-resolution mechanism for all tasks.
    Refreshed at startup, before execution, and on midnight rollover.
    """
    now_ist = get_india_now(now_override)
    today_ist = collection_date_override or now_ist.date()
    snapshot_id = f"SNAP_{now_ist.strftime('%Y%m%d_%H%M%S')}"

    # Task 1: min(1 Dec 2026) .. max(30 Dec 2026); active dates start at max(today_ist, 1 Dec)
    t1_eff_start = max(today_ist, TASK1_WINDOW_MIN_DATE)
    t1_expired = t1_eff_start > TASK1_WINDOW_MAX_DATE
    t1_avail = () if t1_expired else _date_range_tuple(t1_eff_start, TASK1_WINDOW_MAX_DATE)
    t1_default = min(max(today_ist, TASK1_WINDOW_MIN_DATE), TASK1_WINDOW_MAX_DATE)

    # Task 2: max(today_ist, 1 Dec 2026) .. fixed 15 Dec 2026
    t2_eff_start_raw = max(today_ist, TASK2_WINDOW_MIN_DATE)
    t2_expired = t2_eff_start_raw > TASK2_WINDOW_END_DATE
    t2_eff_start = None if t2_expired else t2_eff_start_raw
    t2_active = () if t2_expired else _date_range_tuple(t2_eff_start_raw, TASK2_WINDOW_END_DATE)

    # Task 3: aligned with Task 2 active window (1 Dec .. 15 Dec 2026)
    t3_eff_start_raw = max(today_ist, TASK3_WINDOW_MIN_DATE)
    t3_expired = t3_eff_start_raw > TASK3_WINDOW_END_DATE
    t3_eff_start = None if t3_expired else t3_eff_start_raw
    t3_active = () if t3_expired else _date_range_tuple(t3_eff_start_raw, TASK3_WINDOW_END_DATE)

    return DateResolution(
        collection_date=today_ist,
        snapshot_timestamp=now_ist,
        snapshot_id=snapshot_id,
        task1_window_min=TASK1_WINDOW_MIN_DATE,
        task1_window_max=TASK1_WINDOW_MAX_DATE,
        task1_available_dates=t1_avail,
        task1_default_date=t1_default,
        task1_window_expired=t1_expired,
        task2_window_min=TASK2_WINDOW_MIN_DATE,
        task2_end_date=TASK2_WINDOW_END_DATE,
        task2_effective_start_date=t2_eff_start,
        task2_active_dates=t2_active,
        task2_window_expired=t2_expired,
        task3_effective_start_date=t3_eff_start,
        task3_end_date=TASK3_WINDOW_END_DATE,
        task3_active_dates=t3_active,
    )


# Dynamic module-level defaults resolved from centralized December 2026 window
_INITIAL_RESOLUTION = resolve_date_config()
START_DATE = TASK1_WINDOW_MIN_DATE
END_DATE = TASK1_WINDOW_MAX_DATE
TASK1_MIN_DATE = TASK1_WINDOW_MIN_DATE
TASK1_MAX_DATE = TASK1_WINDOW_MAX_DATE
TASK1_DEFAULT_DATE = _INITIAL_RESOLUTION.task1_default_date


def get_task1_available_dates(now_override: Optional[datetime] = None) -> List[date]:
    """Returns currently active selectable Task 1 dates (max(today_ist, 1 Dec) .. 30 Dec 2026)."""
    return list(resolve_date_config(now_override=now_override).task1_available_dates)


def get_task1_default_date(now_override: Optional[datetime] = None) -> date:
    """Returns current India date bounded by [1 Dec 2026, 30 Dec 2026]."""
    return resolve_date_config(now_override=now_override).task1_default_date


def get_required_dates(now_override: Optional[datetime] = None) -> List[date]:
    """Returns active Task 1 selectable dates for December 2026."""
    return get_task1_available_dates(now_override=now_override)


def validate_date(d: date, now_override: Optional[datetime] = None, allow_past_in_window: bool = False) -> date:
    """
    Enforces Task 1 December 2026 bounds: [1 Dec 2026, 30 Dec 2026].
    When allow_past_in_window=False, also enforces that d is within the active non-expired
    window if today is inside December.
    """
    if d < TASK1_WINDOW_MIN_DATE or d > TASK1_WINDOW_MAX_DATE:
        raise ValueError(
            f"Date {d} is outside the allowed December 2026 range "
            f"({TASK1_WINDOW_MIN_DATE} to {TASK1_WINDOW_MAX_DATE})"
        )
    if not allow_past_in_window:
        res = resolve_date_config(now_override=now_override)
        if res.task1_available_dates and d < res.task1_available_dates[0]:
            raise ValueError(
                f"Date {d} is expired for collection date {res.collection_date} "
                f"(active Task 1 range: {res.task1_available_dates[0]} to {TASK1_WINDOW_MAX_DATE})"
            )
    return d

# 40 Route Directions (20 Onward, 20 Return)
ROUTES_40: List[Dict[str, Any]] = [
    # --- ONWARD ROUTES (1 - 20) ---
    {
        "id": 1,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Udaipur",
        "slug": "pune-to-udaipur",
        "sheet_name": "PUNE UDAYPUR ",   # Note trailing space in original
        "state": "Rajasthan",
        "km": 850,
        "display_route": "Pune - Udaipur",
    },
    {
        "id": 2,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Indore",
        "slug": "pune-to-indore",
        "sheet_name": "PUNE TO INDORE",
        "state": "Madhya Pradesh",
        "km": 599,
        "display_route": "Pune - Indore",
    },
    {
        "id": 3,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Bengaluru",
        "slug": "pune-to-bangalore",
        "sheet_name": "PUNE BENGLURU",
        "state": "Karnataka",
        "km": 855,
        "display_route": "Pune - Bengaluru",
    },
    {
        "id": 4,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Jaipur",
        "slug": "pune-to-jaipur",
        "sheet_name": "PUNE JAIPUR",
        "state": "Rajasthan",
        "km": 954,
        "display_route": "Pune - Jaipur",
    },
    {
        "id": 5,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Ahmedabad",
        "slug": "pune-to-ahmedabad",
        "sheet_name": "PUNE TO AHEMDABAD",
        "state": "Gujarat",
        "km": 655,
        "display_route": "Pune - Ahmedabad",
    },
    {
        "id": 6,
        "direction": "ONWARD",
        "from_city": "Nagpur",
        "to_city": "Bengaluru",
        "slug": "nagpur-to-bangalore",
        "sheet_name": "NAGPUR BENGLURU ",
        "state": "Karnataka",
        "km": 1080,
        "display_route": "Nagpur - Bengaluru",
    },
    {
        "id": 7,
        "direction": "ONWARD",
        "from_city": "Chennai",
        "to_city": "Hyderabad",
        "slug": "chennai-to-hyderabad",
        "sheet_name": " CHENNAI HYDRABAD ",
        "state": "Telangana",
        "km": 630,
        "display_route": "Chennai - Hyderabad",
    },
    {
        "id": 8,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Hyderabad",
        "slug": "pune-to-hyderabad",
        "sheet_name": "PUNE HYDRABAD ",
        "state": "Telangana",
        "km": 563,
        "display_route": "Pune - Hyderabad",
    },
    {
        "id": 9,
        "direction": "ONWARD",
        "from_city": "Mumbai",
        "to_city": "Vijayawada",
        "slug": "mumbai-to-vijayawada",
        "sheet_name": "MUMBAI TO VIJAYAWADA",
        "state": "Andhra Pradesh",
        "km": 980,
        "display_route": "Mumbai - Vijayawada",
    },
    {
        "id": 10,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Surat",
        "slug": "pune-to-surat",
        "sheet_name": "PUNE TO SURAT",
        "state": "Gujarat",
        "km": 420,
        "display_route": "Pune - Surat",
    },
    {
        "id": 11,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Nagpur",
        "slug": "pune-to-nagpur",
        "sheet_name": "PUNE TO NAGPUR",
        "state": "Maharashtra",
        "km": 710,
        "display_route": "Pune - Nagpur",
    },
    {
        "id": 12,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Amravati",
        "slug": "pune-to-amravati",
        "sheet_name": "PUNE TO AMRAVATI",
        "state": "Maharashtra",
        "km": 560,
        "display_route": "Pune - Amravati",
    },
    {
        "id": 13,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Dhule",
        "slug": "pune-to-dhule",
        "sheet_name": "PUNE TO DHULE",
        "state": "Maharashtra",
        "km": 340,
        "display_route": "Pune - Dhule",
    },
    {
        "id": 14,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Jalgaon",
        "slug": "pune-to-jalgaon",
        "sheet_name": "PUNE TO JALGAON",
        "state": "Maharashtra",
        "km": 415,
        "display_route": "Pune - Jalgaon",
    },
    {
        "id": 15,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Jabalpur",
        "slug": "pune-to-jabalpur",
        "sheet_name": "PUNE TO JABALPUR",
        "state": "Madhya Pradesh",
        "km": 890,
        "display_route": "Pune - Jabalpur",
    },
    {
        "id": 16,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Rewa",
        "slug": "pune-to-rewa",
        "sheet_name": "PUNE TO REWA",
        "state": "Madhya Pradesh",
        "km": 1120,
        "display_route": "Pune - Rewa",
    },
    {
        "id": 17,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Goa",
        "slug": "pune-to-goa",
        "sheet_name": "PUNE TO GOA",
        "state": "Goa",
        "km": 450,
        "display_route": "Pune - Goa",
    },
    {
        "id": 18,
        "direction": "ONWARD",
        "from_city": "Goa",
        "to_city": "Hyderabad",
        "slug": "goa-to-hyderabad",
        "sheet_name": "GOA TO HYDERABAD",
        "state": "Telangana",
        "km": 680,
        "display_route": "Goa - Hyderabad",
    },
    {
        "id": 19,
        "direction": "ONWARD",
        "from_city": "Pune",
        "to_city": "Nanded",
        "slug": "pune-to-nanded",
        "sheet_name": "PUNE TO NANDED",
        "state": "Maharashtra",
        "km": 440,
        "display_route": "Pune - Nanded",
    },
    {
        "id": 20,
        "direction": "ONWARD",
        "from_city": "Goa",
        "to_city": "Bengaluru",
        "slug": "goa-to-bangalore",
        "sheet_name": "GOA TO BENGALURU",
        "state": "Karnataka",
        "km": 560,
        "display_route": "Goa - Bengaluru",
    },

    # --- RETURN ROUTES (21 - 40) ---
    {
        "id": 21,
        "direction": "RETURN",
        "from_city": "Udaipur",
        "to_city": "Pune",
        "slug": "udaipur-to-pune",
        "sheet_name": " UDAYPUR  TO PUNE ",
        "state": "Maharashtra",
        "km": 850,
        "display_route": "Udaipur - Pune",
    },
    {
        "id": 22,
        "direction": "RETURN",
        "from_city": "Indore",
        "to_city": "Pune",
        "slug": "indore-to-pune",
        "sheet_name": "INDORE TO PUNE ",
        "state": "Maharashtra",
        "km": 599,
        "display_route": "Indore - Pune",
    },
    {
        "id": 23,
        "direction": "RETURN",
        "from_city": "Bengaluru",
        "to_city": "Pune",
        "slug": "bangalore-to-pune",
        "sheet_name": "BENGALURU TO PUNE ",
        "state": "Maharashtra",
        "km": 855,
        "display_route": "Bengaluru - Pune",
    },
    {
        "id": 24,
        "direction": "RETURN",
        "from_city": "Jaipur",
        "to_city": "Pune",
        "slug": "jaipur-to-pune",
        "sheet_name": "JAIPUR TO PUNE",
        "state": "Maharashtra",
        "km": 954,
        "display_route": "Jaipur - Pune",
    },
    {
        "id": 25,
        "direction": "RETURN",
        "from_city": "Ahmedabad",
        "to_city": "Pune",
        "slug": "ahmedabad-to-pune",
        "sheet_name": "  AHEMDABAD TO PUNE",
        "state": "Maharashtra",
        "km": 655,
        "display_route": "Ahmedabad - Pune",
    },
    {
        "id": 26,
        "direction": "RETURN",
        "from_city": "Bengaluru",
        "to_city": "Nagpur",
        "slug": "bangalore-to-nagpur",
        "sheet_name": "BENGALURU TO NAGPUR ",
        "state": "Maharashtra",
        "km": 1080,
        "display_route": "Bengaluru - Nagpur",
    },
    {
        "id": 27,
        "direction": "RETURN",
        "from_city": "Hyderabad",
        "to_city": "Chennai",
        "slug": "hyderabad-to-chennai",
        "sheet_name": "HYDRABAD TO CHENNAI ",
        "state": "Tamil Nadu",
        "km": 630,
        "display_route": "Hyderabad - Chennai",
    },
    {
        "id": 28,
        "direction": "RETURN",
        "from_city": "Hyderabad",
        "to_city": "Pune",
        "slug": "hyderabad-to-pune",
        "sheet_name": "HYDRABAD TO PUNE ",
        "state": "Maharashtra",
        "km": 563,
        "display_route": "Hyderabad - Pune",
    },
    {
        "id": 29,
        "direction": "RETURN",
        "from_city": "Vijayawada",
        "to_city": "Mumbai",
        "slug": "vijayawada-to-mumbai",
        "sheet_name": "VIJAYAWADA TO MUMBAI",
        "state": "Maharashtra",
        "km": 980,
        "display_route": "Vijayawada - Mumbai",
    },
    {
        "id": 30,
        "direction": "RETURN",
        "from_city": "Surat",
        "to_city": "Pune",
        "slug": "surat-to-pune",
        "sheet_name": "SURAT TO PUNE",
        "state": "Maharashtra",
        "km": 420,
        "display_route": "Surat - Pune",
    },
    {
        "id": 31,
        "direction": "RETURN",
        "from_city": "Nagpur",
        "to_city": "Pune",
        "slug": "nagpur-to-pune",
        "sheet_name": "NAGPUR TO PUNE",
        "state": "Maharashtra",
        "km": 710,
        "display_route": "Nagpur - Pune",
    },
    {
        "id": 32,
        "direction": "RETURN",
        "from_city": "Amravati",
        "to_city": "Pune",
        "slug": "amravati-to-pune",
        "sheet_name": "AMRAVATI TO PUNE",
        "state": "Maharashtra",
        "km": 560,
        "display_route": "Amravati - Pune",
    },
    {
        "id": 33,
        "direction": "RETURN",
        "from_city": "Dhule",
        "to_city": "Pune",
        "slug": "dhule-to-pune",
        "sheet_name": "DHULE TO PUNE",
        "state": "Maharashtra",
        "km": 340,
        "display_route": "Dhule - Pune",
    },
    {
        "id": 34,
        "direction": "RETURN",
        "from_city": "Jalgaon",
        "to_city": "Pune",
        "slug": "jalgaon-to-pune",
        "sheet_name": "JALGAON TO PUNE",
        "state": "Maharashtra",
        "km": 415,
        "display_route": "Jalgaon - Pune",
    },
    {
        "id": 35,
        "direction": "RETURN",
        "from_city": "Jabalpur",
        "to_city": "Pune",
        "slug": "jabalpur-to-pune",
        "sheet_name": "JABALPUR TO PUNE",
        "state": "Maharashtra",
        "km": 890,
        "display_route": "Jabalpur - Pune",
    },
    {
        "id": 36,
        "direction": "RETURN",
        "from_city": "Rewa",
        "to_city": "Pune",
        "slug": "rewa-to-pune",
        "sheet_name": "REWA TO PUNE",
        "state": "Maharashtra",
        "km": 1120,
        "display_route": "Rewa - Pune",
    },
    {
        "id": 37,
        "direction": "RETURN",
        "from_city": "Goa",
        "to_city": "Pune",
        "slug": "goa-to-pune",
        "sheet_name": "GOA TO PUNE",
        "state": "Maharashtra",
        "km": 450,
        "display_route": "Goa - Pune",
    },
    {
        "id": 38,
        "direction": "RETURN",
        "from_city": "Hyderabad",
        "to_city": "Goa",
        "slug": "hyderabad-to-goa",
        "sheet_name": "HYDERABAD TO GOA",
        "state": "Goa",
        "km": 680,
        "display_route": "Hyderabad - Goa",
    },
    {
        "id": 39,
        "direction": "RETURN",
        "from_city": "Nanded",
        "to_city": "Pune",
        "slug": "nanded-to-pune",
        "sheet_name": "NANDED TO PUNE",
        "state": "Maharashtra",
        "km": 440,
        "display_route": "Nanded - Pune",
    },
    {
        "id": 40,
        "direction": "RETURN",
        "from_city": "Bengaluru",
        "to_city": "Goa",
        "slug": "bangalore-to-goa",
        "sheet_name": "BENGALURU TO GOA",
        "state": "Goa",
        "km": 560,
        "display_route": "Bengaluru - Goa",
    },
]

BROWSER_CONFIG = {
    "channel": "chrome",
    "headless": True,
    "user_agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36",
    "viewport": {"width": 1400, "height": 900},
    "timeout_ms": 30000,
    "retries_per_combination": 2,
    "delay_between_requests": 0.2,
}

AMENITY_TOILET_ID = 35

BUS_MODELS = [
    "Volvo 9600",
    "Volvo B11R",
    "Volvo 9400",
    "Volvo Multi Axle",
    "Volvo",
    "Bharat Benz",
    "BharatBenz",
    "Mercedes-Benz",
    "Mercedes Benz",
    "MercedesBenZ",
    "Mercedes",
    "Scania",
    "Tata",
    "Ashok Leyland",
    "Eicher",
    "VE Commercial",
    "Force",
]
