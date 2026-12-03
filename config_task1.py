"""
Configuration for Task 1: RedBus Complete Bus Data Extraction — December 2026.
Delegates authoritative 40 routes and dynamic December date resolution to config.py.
"""

from config import (
    ROUTES_40,
    AMENITY_TOILET_ID,
    BUS_MODELS,
    TASK1_WINDOW_MIN_DATE as TASK1_MIN_DATE,
    TASK1_WINDOW_MAX_DATE as TASK1_MAX_DATE,
    TASK1_DEFAULT_DATE as TARGET_DATE,
    get_task1_available_dates,
    get_task1_default_date,
    resolve_date_config,
    validate_date,
)

BROWSER_CONFIG = {
    "channel": "chrome",
    "headless": True,
    "user_agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/129.0.0.0 Safari/537.36",
    "viewport": {"width": 1400, "height": 900},
    "timeout_ms": 40000,
    "retries_per_combination": 2,
    "delay_between_requests": 2.0,
}
