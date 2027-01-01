"""
Execution Modes, Run/Snapshot Identity, and Strict Status Propagation.

Eliminates:
- Defect 4: Same-day snapshot reuse based solely on collection_date.
- Defect 5: Failed/partial/blocked/unknown Task 1 snapshots promoted to SUCCESS in Task 2.
"""

from __future__ import annotations

import uuid
from datetime import datetime
from typing import Any, Optional


EXEC_MODE_NEW_RUN = "NEW_RUN"
EXEC_MODE_RESUME_RUN = "RESUME_RUN"
EXEC_MODE_COORDINATED = "COORDINATED_TASK1_TASK2"

VALID_EXECUTION_MODES = (
    EXEC_MODE_NEW_RUN,
    EXEC_MODE_RESUME_RUN,
    EXEC_MODE_COORDINATED,
)

# Explicit closed-world mapping for reused snapshot statuses.
# Unknown, empty, or unhandled statuses MUST fail closed (never become SUCCESS).
_EXPLICIT_SNAPSHOT_STATUS_MAP = {
    "SUCCESS": "SUCCESS",
    "VERIFIED": "SUCCESS",
    "NO_LISTINGS": "NO_LISTINGS",
    "PARTIAL_SEAT_LAYOUT_MISSING": "PARTIAL_SEAT_LAYOUT_MISSING",
    "PARTIAL_PAGINATION": "PARTIAL_PAGINATION",
    "PARTIAL_DATA": "PARTIAL_DATA",
    "PARTIALLY_VERIFIED": "PARTIAL_DATA",
    "FAILED": "FAILED",
    "ERROR": "FAILED",
    "TIMEOUT": "FAILED",
    "DATE_MISMATCH": "FAILED",
    "BLOCKED": "SOURCE_ACCESS_BLOCKED",
    "SOURCE_ACCESS_BLOCKED": "SOURCE_ACCESS_BLOCKED",
    "VALIDATION_FAILED": "VALIDATION_FAILED",
    "UNVERIFIED": "UNVERIFIED",
    "AMBIGUOUS": "UNVERIFIED",
}


def validate_execution_mode(mode: Optional[str]) -> str:
    m = str(mode or EXEC_MODE_NEW_RUN).strip().upper()
    if m not in VALID_EXECUTION_MODES:
        raise ValueError(f"Invalid execution_mode '{mode}'. Expected one of {VALID_EXECUTION_MODES}.")
    return m


def generate_run_id(prefix: str = "RUN") -> str:
    ts = datetime.now().strftime("%Y%m%dT%H%M%S")
    return f"{prefix}_{ts}_{uuid.uuid4().hex[:8]}"


def generate_snapshot_id(prefix: str = "SNAP") -> str:
    ts = datetime.now().strftime("%Y%m%dT%H%M%S")
    return f"{prefix}_{ts}_{uuid.uuid4().hex[:8]}"


def propagate_reused_snapshot_status(raw_status: Any) -> str:
    """
    Strictly propagates a reused Task 1 snapshot status into Task 2.
    - Never promotes failed, blocked, partial, or unverified statuses to SUCCESS.
    - Unknown or empty statuses fail closed to 'UNVERIFIED_SNAPSHOT_STATUS'.
    """
    if raw_status is None:
        return "UNVERIFIED_SNAPSHOT_STATUS"
    norm = str(raw_status).strip().upper()
    if not norm:
        return "UNVERIFIED_SNAPSHOT_STATUS"
    return _EXPLICIT_SNAPSHOT_STATUS_MAP.get(norm, "UNVERIFIED_SNAPSHOT_STATUS")


def is_reusable_coordinated_snapshot(
    t1_job: Optional[dict],
    expected_snapshot_id: Optional[str],
    expected_collection_date_iso: str,
) -> bool:
    """
    Returns True ONLY when a Task 1 job belongs to the exact approved coordinated
    snapshot and collection date.
    """
    if not isinstance(t1_job, dict):
        return False
    if not expected_snapshot_id:
        return False
    job_snap = str(t1_job.get("snapshot_id") or "").strip()
    if not job_snap or job_snap != str(expected_snapshot_id).strip():
        return False
    job_fetched = str(t1_job.get("fetched_at") or "")[:10]
    if job_fetched and job_fetched != expected_collection_date_iso:
        return False
    return True
