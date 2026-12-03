"""
Incremental Synchronization Planner for RedBus Automation.

Classifies every required (route_id, travel_date) item into exact states:
  - VERIFIED_FRESH      : Complete validated observation within max_age_minutes
  - VERIFIED_HISTORICAL : Complete validated observation older than max_age_minutes
                          for a past date (not eligible as today's live fresh rate)
  - STALE               : Complete validated observation older than max_age_minutes
                          for an active/future travel date (must be re-fetched for fresh sync)
  - MISSING             : Never collected in store
  - INCOMPLETE          : Partial pagination, missing seat layouts, or data gaps
  - FAILED              : Upstream HTTP error / blocked / failed attempt

Never treats an old observation as today's fresh rate.
"""

from datetime import date, datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

from redbus_store import RedBusDataStore


COMPLETE_JOB_STATUSES = frozenset({
    "SUCCESS",
    "SUCCESS_COMPLETE",
    "SUCCESS_REFERENCE_COMPLETE_WITH_EXTRA_INVENTORY_DISCREPANCY",
    "VERIFIED_NO_SERVICE",
    "NO_LISTINGS",
})

INCOMPLETE_JOB_STATUSES = frozenset({
    "INCOMPLETE",
    "INCOMPLETE_PAGINATION",
    "DATA_MISSING",
    "PARTIAL_REFERENCE_MISSING",
    "MISSING_RATE",
    "MISSING_SEAT_DATA",
})


class IncrementalSyncPlanner:
    """Computes exact missing/stale work before collection or report generation."""

    def __init__(self, store: RedBusDataStore):
        self.store = store

    @staticmethod
    def classify_item(
        job: Optional[Dict[str, Any]],
        travel_date: date,
        now_dt: Optional[datetime] = None,
        max_age_minutes: float = 60.0,
    ) -> str:
        """Classifies one (route, date) job record against strict freshness and completeness rules."""
        if job is None:
            return "MISSING"

        status = str(job.get("status") or "").upper()
        if status in INCOMPLETE_JOB_STATUSES or not job.get("pagination_complete", 0):
            if status not in COMPLETE_JOB_STATUSES:
                return "INCOMPLETE" if status in INCOMPLETE_JOB_STATUSES else "FAILED"

        if status not in COMPLETE_JOB_STATUSES:
            return "FAILED"

        # Parse fetched_at timestamp for strict freshness evaluation
        now = now_dt or datetime.now()
        fetched_raw = str(job.get("fetched_at") or "").strip()
        try:
            fetched_dt = datetime.strptime(fetched_raw[:19], "%Y-%m-%d %H:%M:%S")
        except ValueError:
            return "STALE"

        age_min = (now - fetched_dt).total_seconds() / 60.0
        if age_min <= max_age_minutes:
            return "VERIFIED_FRESH"

        if travel_date < now.date():
            return "VERIFIED_HISTORICAL"

        return "STALE"

    def plan_sync(
        self,
        task_scope: str,
        routes: List[Dict[str, Any]],
        dates: List[date],
        max_age_minutes: float = 60.0,
        now_dt: Optional[datetime] = None,
    ) -> Dict[str, Any]:
        """
        Evaluates all required (route, date) items and returns exact classification
        counts plus lists of items needing collection vs reusable verified items.
        """
        if not routes or not dates:
            return {
                "total_required": 0,
                "counts": {},
                "needs_fetch": [],
                "reusable_fresh": [],
                "classifications": {},
            }

        jobs = self.store.get_jobs_for_scope(task_scope, min(dates), max(dates))
        counts = {
            "VERIFIED_FRESH": 0,
            "VERIFIED_HISTORICAL": 0,
            "STALE": 0,
            "MISSING": 0,
            "INCOMPLETE": 0,
            "FAILED": 0,
        }
        needs_fetch: List[Tuple[Dict[str, Any], date, str]] = []
        reusable_fresh: List[Tuple[Dict[str, Any], date]] = []
        classifications: Dict[str, str] = {}

        for route in routes:
            rid = int(route["id"])
            for d in dates:
                d_iso = d.strftime("%Y-%m-%d")
                job = jobs.get((rid, d_iso))
                state = self.classify_item(job, d, now_dt=now_dt, max_age_minutes=max_age_minutes)
                counts[state] = counts.get(state, 0) + 1
                classifications[f"{rid}_{d_iso}"] = state
                if state == "VERIFIED_FRESH":
                    reusable_fresh.append((route, d))
                else:
                    needs_fetch.append((route, d, state))

        return {
            "total_required": len(routes) * len(dates),
            "counts": counts,
            "needs_fetch": needs_fetch,
            "reusable_fresh": reusable_fresh,
            "classifications": classifications,
        }
