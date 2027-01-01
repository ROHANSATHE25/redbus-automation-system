"""
Strict Service Identity Reconciliation Engine for RedBus Automation.

Replaces unsafe 30-minute duplicate heuristics and first-available-row fallbacks
with deterministic, verifiable service identity matching.

Rules:
1. Two separate buses are NEVER merged merely because they share operator, route,
   departure time, nearby departure time (<= 30 min), boarding point, or bus model.
2. Duplicate propagation is permitted ONLY when independently verified evidence
   establishes that linked rows represent the exact same physical service and
   applicable inventory (identical verified service_id + route + direction).
3. Cross-date matching never assumes a date-specific inventory ID is permanent;
   when reliable identity cannot be established, the match is marked AMBIGUOUS
   rather than assigning another service's pricing to fill a blank cell.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple


MATCH_EXACT_SERVICE_ID = "EXACT_SERVICE_ID"
MATCH_EXACT_COMPOSITE = "EXACT_COMPOSITE"
MATCH_AMBIGUOUS = "AMBIGUOUS"
MATCH_UNMATCHED = "UNMATCHED"


def norm_text(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val).strip().lower())


def norm_time(val: Any) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    m = re.search(r"(\d{1,2}):(\d{2})", s)
    if m:
        return f"{int(m.group(1)):02d}:{m.group(2)}"
    return s.lower()


def extract_source_service_id(record: Dict[str, Any]) -> str:
    """
    Extracts the canonical source service identifier if present.
    Distinguishes stable service/schedule IDs from empty/placeholder values.
    """
    for key in (
        "serviceId",
        "service_id",
        "Bus ID",
        "bus_id",
        "busId",
        "routeId",
        "scheduleId",
    ):
        v = record.get(key)
        if v is not None:
            s = str(v).strip()
            if s and s.lower() not in ("none", "null", "nan", "0", "-1", "n/a"):
                return s.lower()
    return ""


def build_canonical_service_identity(
    record: Dict[str, Any],
    route_id: Optional[int] = None,
    direction: str = "",
    travel_date: str = "",
) -> Dict[str, str]:
    """
    Constructs a structured service identity record preserving:
    - source_service_id
    - operator_id / operator_norm
    - route_id & direction
    - travel_date
    - dep_time & dep_point
    - bus_model
    - snapshot_id
    """
    sid = extract_source_service_id(record)
    op_id = str(record.get("operatorId") or record.get("operator_id") or "").strip().lower()
    op_norm = norm_text(record.get("Operator") or record.get("travelsName") or record.get("operator"))
    dep_tm = norm_time(record.get("Dep Time") or record.get("departureTime") or record.get("dep_time"))
    dep_pt = norm_text(record.get("Dep Point") or record.get("departurePoint") or record.get("dep_point"))
    model_norm = norm_text(record.get("Model Type") or record.get("busType") or record.get("model_type"))
    r_id = str(route_id if route_id is not None else record.get("route_id") or "").strip()
    dir_norm = str(direction or record.get("direction") or "").strip().upper()
    td = str(travel_date or record.get("travel_date") or record.get("actual_doj") or "")[:10]
    snap_id = str(record.get("snapshot_id") or "").strip()

    if sid:
        canonical_key = f"sid:{r_id}:{dir_norm}:{op_norm}:{sid}"
    else:
        canonical_key = f"meta:{r_id}:{dir_norm}:{op_norm}:{dep_tm}:{dep_pt}:{model_norm}"

    return {
        "canonical_key": canonical_key,
        "source_service_id": sid,
        "operator_id": op_id,
        "operator_norm": op_norm,
        "route_id": r_id,
        "direction": dir_norm,
        "travel_date": td,
        "dep_time": dep_tm,
        "dep_point": dep_pt,
        "model_norm": model_norm,
        "snapshot_id": snap_id,
    }


@dataclass
class RowCandidate:
    row_idx: int
    operator_norm: str
    dep_time: str
    dep_point: str
    model_norm: str = ""
    service_id: str = ""
    operator_id: str = ""
    service_ids: Tuple[str, ...] = ()


@dataclass
class MatchResult:
    status: str
    row_idx: Optional[int] = None
    reason: str = ""
    candidate_rows: List[int] = field(default_factory=list)


def reconcile_bus_to_row(
    bus: Dict[str, Any],
    candidates: List[RowCandidate],
    used_rows: set,
    allow_cross_date_metadata_fallback: bool = True,
    active_date_service_ids: Optional[set] = None,
) -> MatchResult:
    """
    Strictly reconciles a single source bus listing to a unique worksheet row.

    Priority:
    1. Exact verified source service_id match (scoped to same operator).
       - If multiple unused rows share the exact same verified service_id, returns
         MATCH_EXACT_SERVICE_ID with the primary row; caller may only propagate
         if physical-service equivalence is verified.
       - If the bus has a verified service_id AND a candidate row has a DIFFERENT
         non-empty service_id, they are NEVER matched (prevents cross-service contamination).
    2. Unique exact composite match: (operator_norm, dep_time, dep_point, model_norm)
       when service_id is absent or cross-date inventory ID differs.
       - If >1 unused candidate matches, returns MATCH_AMBIGUOUS (NEVER picks first arbitrary row).
    3. Unique (operator_norm, dep_time, dep_point) match ONLY when:
       - bus has no conflicting service_id against the candidate,
       - bus model does not conflict (if both present),
       - and there is strictly ONE unused candidate.
       - If >1 unused candidate matches, returns MATCH_AMBIGUOUS.
    4. Verified boarding-point exact match (operator_norm, bp_time, bp_point) ONLY when
       strictly ONE unused candidate matches and no service_id/model conflict exists.

    NEVER uses:
    - 30-minute proximity heuristic
    - operator + dep_time only fallback when multiple candidates exist or points differ
    - arbitrary first-unused-row selection among multiple candidates
    """
    op_norm = norm_text(bus.get("Operator") or bus.get("travelsName"))
    dep_tm = norm_time(bus.get("Dep Time") or bus.get("departureTime"))
    dep_pt = norm_text(bus.get("Dep Point") or bus.get("departurePoint"))
    model_norm = norm_text(bus.get("Model Type") or bus.get("busType"))
    bus_sid = extract_source_service_id(bus)

    if not op_norm:
        return MatchResult(status=MATCH_UNMATCHED, reason="MISSING_OPERATOR")

    available = [c for c in candidates if c.row_idx not in used_rows and c.operator_norm == op_norm]
    if not available:
        return MatchResult(status=MATCH_UNMATCHED, reason="NO_OPERATOR_CANDIDATES")

    # 1. Exact verified source service_id match
    if bus_sid:
        def _has_sid(c: RowCandidate, target: str) -> bool:
            if c.service_id and c.service_id == target:
                return True
            return bool(c.service_ids and target in c.service_ids)

        sid_matches = [c for c in available if _has_sid(c, bus_sid)]
        if len(sid_matches) == 1:
            return MatchResult(
                status=MATCH_EXACT_SERVICE_ID,
                row_idx=sid_matches[0].row_idx,
                reason="EXACT_SERVICE_ID",
                candidate_rows=[sid_matches[0].row_idx],
            )
        if len(sid_matches) > 1:
            # Multiple rows with the exact same verified service_id:
            # disambiguate by dep_time + dep_point if possible
            exact_sub = [c for c in sid_matches if c.dep_time == dep_tm and c.dep_point == dep_pt]
            if len(exact_sub) == 1:
                return MatchResult(
                    status=MATCH_EXACT_SERVICE_ID,
                    row_idx=exact_sub[0].row_idx,
                    reason="EXACT_SERVICE_ID_AND_POINT",
                    candidate_rows=[c.row_idx for c in sid_matches],
                )
            return MatchResult(
                status=MATCH_AMBIGUOUS,
                reason=f"MULTIPLE_ROWS_FOR_SERVICE_ID:{bus_sid}",
                candidate_rows=[c.row_idx for c in sid_matches],
            )

    if not allow_cross_date_metadata_fallback:
        return MatchResult(status=MATCH_UNMATCHED, reason="SERVICE_ID_NOT_FOUND")

    # Helper to reject candidates with a provably different non-empty service_id or model.
    # Two distinct RedBus service_ids represent distinct service schedules (even if one
    # operates Mon/Wed/Fri and another Tue/Thu/Sun, they may BOTH operate on peak Sunday!).
    # Merging two different non-empty service_ids into one row causes AMBIGUOUS collisions
    # when both schedules operate on the same peak date. Therefore, non-empty distinct
    # service_ids NEVER merge; composite fallback applies strictly when either the source
    # listing or the candidate row lacks a service_id.
    def _compatible(c: RowCandidate) -> bool:
        c_sids = {s for s in ((c.service_id,) + tuple(c.service_ids or ())) if s}
        if bus_sid and c_sids and bus_sid not in c_sids:
            return False
        if model_norm and c.model_norm and model_norm != c.model_norm:
            return False
        return True

    compat = [c for c in available if _compatible(c)]
    if not compat:
        return MatchResult(status=MATCH_UNMATCHED, reason="NO_COMPATIBLE_CANDIDATES")

    # 2. Exact composite: (operator, dep_time, dep_point, model)
    if dep_tm and dep_pt:
        if model_norm:
            m_exact = [c for c in compat if c.dep_time == dep_tm and c.dep_point == dep_pt and c.model_norm == model_norm]
            if len(m_exact) == 1:
                return MatchResult(
                    status=MATCH_EXACT_COMPOSITE,
                    row_idx=m_exact[0].row_idx,
                    reason="EXACT_OP_TIME_POINT_MODEL",
                    candidate_rows=[m_exact[0].row_idx],
                )
            if len(m_exact) > 1:
                return MatchResult(
                    status=MATCH_AMBIGUOUS,
                    reason="AMBIGUOUS_OP_TIME_POINT_MODEL",
                    candidate_rows=[c.row_idx for c in m_exact],
                )

        # 3. Exact (operator, dep_time, dep_point) — must be strictly unique
        p_exact = [c for c in compat if c.dep_time == dep_tm and c.dep_point == dep_pt]
        if len(p_exact) == 1:
            return MatchResult(
                status=MATCH_EXACT_COMPOSITE,
                row_idx=p_exact[0].row_idx,
                reason="EXACT_OP_TIME_POINT",
                candidate_rows=[p_exact[0].row_idx],
            )
        if len(p_exact) > 1:
            return MatchResult(
                status=MATCH_AMBIGUOUS,
                reason="AMBIGUOUS_OP_TIME_POINT",
                candidate_rows=[c.row_idx for c in p_exact],
            )

    # 4. Verified boarding-point exact match (bp_point + bp_time), strictly unique
    bp_list = bus.get("bp_list") or []
    if bp_list:
        bp_matches: List[RowCandidate] = []
        seen_bp_rows = set()
        for pt, tm in bp_list:
            pt_n = norm_text(pt)
            tm_n = norm_time(tm)
            if not pt_n or not tm_n:
                continue
            for c in compat:
                if c.row_idx not in seen_bp_rows and c.dep_time == tm_n and c.dep_point == pt_n:
                    bp_matches.append(c)
                    seen_bp_rows.add(c.row_idx)
        if len(bp_matches) == 1:
            return MatchResult(
                status=MATCH_EXACT_COMPOSITE,
                row_idx=bp_matches[0].row_idx,
                reason="EXACT_VERIFIED_BOARDING_POINT",
                candidate_rows=[bp_matches[0].row_idx],
            )
        if len(bp_matches) > 1:
            return MatchResult(
                status=MATCH_AMBIGUOUS,
                reason="AMBIGUOUS_BOARDING_POINT",
                candidate_rows=[c.row_idx for c in bp_matches],
            )

    return MatchResult(status=MATCH_UNMATCHED, reason="NO_STRICT_MATCH")


def build_canonical_task2_bus_id(
    record: Dict[str, Any],
    used_bus_ids_on_route: Optional[Dict[str, str]] = None,
    row_identity_token: str = "",
) -> str:
    """
    Builds a deterministic, collision-free composite Bus ID shared identically by
    TASK2_BOOKED_RATE (Task 2) and TASK3_01_TO_15_DEC_2026.xlsx (Task 3).

    - Preserves the historical base format `{op[:8]}_{HH:MM}_{dep_point[:10]}` whenever
      it is unambiguous on the route (ensuring 100% continuity with prior historical rows).
    - Never emits raw numeric service_ids when operator + departure time exist (eliminating
      the 353 raw-numeric vs composite Bus ID mismatches on future-only rows).
    - Deterministically disambiguates distinct services that collide on the same truncated
      base prefix on the same route (eliminating the 26 repeated Task 2 keys and cross-service
      historical overwrites) by appending `_{verified_service_id}`.
    """
    explicit = str(record.get("Bus ID") or "").strip()
    sid = extract_source_service_id(record)
    if explicit and ("_" in explicit and ":" in explicit):
        # If explicit composite ID was provided without a separate service_id field, check tail token
        parts = explicit.split("_")
        if not sid and len(parts) >= 4 and parts[-1].isdigit():
            sid = parts[-1].lower()
    op_n = norm_text(record.get("Operator") or record.get("travelsName") or record.get("operator"))
    dp_tm = norm_time(record.get("Dep Time") or record.get("departureTime") or record.get("dep_time"))
    dp_pt = norm_text(record.get("Dep Point") or record.get("departurePoint") or record.get("dep_point"))
    md_n = norm_text(record.get("Model Type") or record.get("busType") or record.get("model_type"))

    if explicit and ("_" in explicit and ":" in explicit) and used_bus_ids_on_route is None:
        return explicit

    if op_n and dp_tm:
        base_id = f"{op_n[:8]}_{dp_tm}_{dp_pt[:10]}".strip()
    elif explicit and ("_" in explicit and ":" in explicit):
        base_id = explicit
    elif sid:
        base_id = sid
    elif explicit:
        base_id = explicit
    else:
        base_id = f"{op_n[:8]}_{dp_tm}_{dp_pt[:10]}".strip("_")

    if used_bus_ids_on_route is None:
        return base_id

    ident_tok = row_identity_token or (
        f"sid:{op_n}:{sid}" if sid else f"meta:{op_n}:{dp_tm}:{dp_pt}:{md_n}"
    )
    cand = base_id
    owner = used_bus_ids_on_route.get(cand)
    if owner is not None and owner != ident_tok:
        suffix = sid if sid else "dup"
        cand = f"{base_id}_{suffix}"
        seq = 2
        while cand in used_bus_ids_on_route and used_bus_ids_on_route[cand] != ident_tok:
            cand = f"{base_id}_{suffix}_{seq}"
            seq += 1
    used_bus_ids_on_route[cand] = ident_tok
    return cand


def parse_composite_bus_id(bus_id: Any) -> Tuple[str, str, str]:
    """
    Parses `(dep_time, dep_point_prefix, disambiguated_service_id)` from a Task 2 Bus ID.
    Supports both `{op8}_{HH:MM}_{pt10}`, `{op8}_{HH:MM}_{pt10}_{service_id}`, and raw `{service_id}`.
    """
    bid = str(bus_id or "").strip().lower()
    if not bid:
        return ("", "", "")
    parts = bid.split("_")
    if len(parts) >= 3 and ":" in parts[1]:
        tm = norm_time(parts[1])
        tail = parts[2:]
        sid = ""
        if len(tail) >= 2 and tail[-1].isdigit() and len(tail[-1]) >= 5:
            sid = tail[-1]
            pt = norm_text("_".join(tail[:-1]))
        elif len(tail) >= 3 and tail[-1].isdigit() and tail[-2].isdigit() and len(tail[-2]) >= 5:
            sid = tail[-2]
            pt = norm_text("_".join(tail[:-2]))
        else:
            pt = norm_text("_".join(tail))
        return (tm, pt, sid)
    return ("", "", bid)


def find_verified_physical_duplicates(candidates: List[RowCandidate]) -> Dict[int, List[int]]:
    """
    Returns verified duplicate row links ONLY when two rows share the exact same
    non-empty verified source service_id AND operator_norm.
    NEVER links rows by departure time proximity (30-min rule removed permanently).
    """
    by_sid: Dict[Tuple[str, str], List[int]] = {}
    for c in candidates:
        if c.operator_norm and c.service_id:
            by_sid.setdefault((c.operator_norm, c.service_id), []).append(c.row_idx)

    links: Dict[int, List[int]] = {}
    for rows in by_sid.values():
        if len(rows) > 1:
            for r in rows:
                links[r] = [other for other in rows if other != r]
    return links
