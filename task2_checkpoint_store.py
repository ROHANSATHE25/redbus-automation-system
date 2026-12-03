"""
Durable Transactional SQLite Checkpoint Store for Task 2.

Persists every successfully validated route-date work item (including its
validated bus listings and audit record) inside an ACID SQLite transaction
(WAL mode + synchronous=FULL) BEFORE marking the work item complete.

This decouples per-combo crash durability from expensive full-workbook Excel
serialization so Task 2 can perform a single coordinated atomic Excel save
at completion (or safe-stop) while guaranteeing zero lost work on crashes
and zero repeated work on resume.
"""

import json
import os
import sqlite3
import threading
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Set, Tuple


COMPLETED_STATUSES = frozenset({
    "SUCCESS",
    "SUCCESS_COMPLETE",
    "SUCCESS_REFERENCE_COMPLETE_WITH_EXTRA_INVENTORY_DISCREPANCY",
    "VERIFIED_NO_SERVICE",
    "NO_LISTINGS",
})


def _encode_value(obj: Any) -> Any:
    if isinstance(obj, datetime):
        return {"__type__": "datetime", "value": obj.isoformat()}
    if isinstance(obj, date):
        return {"__type__": "date", "value": obj.isoformat()}
    if isinstance(obj, set):
        return {"__type__": "set", "value": [_encode_value(x) for x in sorted(obj, key=str)]}
    if isinstance(obj, tuple):
        return {"__type__": "tuple", "value": [_encode_value(x) for x in obj]}
    if isinstance(obj, list):
        return [_encode_value(x) for x in obj]
    if isinstance(obj, dict):
        return {str(k): _encode_value(v) for k, v in obj.items()}
    return obj


def _decode_value(obj: Any) -> Any:
    if isinstance(obj, list):
        return [_decode_value(x) for x in obj]
    if isinstance(obj, dict):
        tag = obj.get("__type__")
        if tag == "datetime" and "value" in obj and len(obj) == 2:
            return datetime.fromisoformat(obj["value"])
        if tag == "date" and "value" in obj and len(obj) == 2:
            return date.fromisoformat(obj["value"])
        if tag == "set" and "value" in obj and len(obj) == 2:
            return {_decode_value(x) for x in obj["value"]}
        if tag == "tuple" and "value" in obj and len(obj) == 2:
            return tuple(_decode_value(x) for x in obj["value"])
        return {k: _decode_value(v) for k, v in obj.items()}
    return obj


def serialize_payload(payload: Any) -> str:
    return json.dumps(_encode_value(payload), ensure_ascii=False, separators=(",", ":"))


def deserialize_payload(raw: str) -> Any:
    if not raw:
        return []
    return _decode_value(json.loads(raw))


class Task2CheckpointStore:
    """Transactional SQLite store for Task 2 route-date work items."""

    def __init__(self, db_path: str):
        self.db_path = os.path.abspath(db_path)
        os.makedirs(os.path.dirname(self.db_path), exist_ok=True)
        self._local = threading.local()
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=30.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA synchronous=FULL;")
        conn.execute("PRAGMA temp_store=MEMORY;")
        conn.execute("PRAGMA cache_size=-16000;")
        conn.execute("PRAGMA busy_timeout=30000;")
        return conn

    def _init_db(self) -> None:
        conn = self._connect()
        try:
            with conn:
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS work_items (
                        combo_key TEXT PRIMARY KEY,
                        route_id INTEGER NOT NULL,
                        route_name TEXT NOT NULL,
                        travel_date TEXT NOT NULL,
                        collection_date TEXT NOT NULL DEFAULT '',
                        snapshot_id TEXT NOT NULL DEFAULT '',
                        status TEXT NOT NULL,
                        is_completed INTEGER NOT NULL DEFAULT 0,
                        listings_json TEXT NOT NULL,
                        audit_json TEXT NOT NULL,
                        attempts INTEGER NOT NULL DEFAULT 0,
                        excel_committed INTEGER NOT NULL DEFAULT 0,
                        updated_at TEXT NOT NULL
                    )
                    """
                )
                existing_cols = {
                    row["name"]
                    for row in conn.execute("PRAGMA table_info(work_items)").fetchall()
                }
                if "collection_date" not in existing_cols:
                    conn.execute("ALTER TABLE work_items ADD COLUMN collection_date TEXT NOT NULL DEFAULT ''")
                if "snapshot_id" not in existing_cols:
                    conn.execute("ALTER TABLE work_items ADD COLUMN snapshot_id TEXT NOT NULL DEFAULT ''")
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_t2_date_coll ON work_items(travel_date, collection_date)"
                )
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS store_meta (
                        key TEXT PRIMARY KEY,
                        value TEXT NOT NULL
                    )
                    """
                )
        finally:
            conn.close()

    def persist_work_item(
        self,
        combo_key: str,
        route_id: int,
        route_name: str,
        travel_date: str,
        status: str,
        listings: List[Dict[str, Any]],
        audit_entry: Dict[str, Any],
        attempts: int,
        is_completed: bool,
        collection_date: Optional[date] = None,
        snapshot_id: str = "",
    ) -> bool:
        """
        Atomically persists a validated route-date work item to SQLite.
        Returns True only after the SQLite transaction commits durably to disk.
        """
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        c_iso = (collection_date or date.today()).strftime("%Y-%m-%d")
        listings_json = serialize_payload(listings)
        audit_json = serialize_payload(audit_entry)
        conn = self._connect()
        try:
            with conn:
                conn.execute(
                    """
                    INSERT INTO work_items (
                        combo_key, route_id, route_name, travel_date, collection_date, snapshot_id,
                        status, is_completed, listings_json, audit_json, attempts,
                        excel_committed, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)
                    ON CONFLICT(combo_key) DO UPDATE SET
                        route_id = excluded.route_id,
                        route_name = excluded.route_name,
                        travel_date = excluded.travel_date,
                        collection_date = excluded.collection_date,
                        snapshot_id = excluded.snapshot_id,
                        status = excluded.status,
                        is_completed = excluded.is_completed,
                        listings_json = excluded.listings_json,
                        audit_json = excluded.audit_json,
                        attempts = excluded.attempts,
                        excel_committed = 0,
                        updated_at = excluded.updated_at
                    """,
                    (
                        combo_key,
                        int(route_id),
                        str(route_name),
                        str(travel_date)[:10],
                        c_iso,
                        str(snapshot_id or ""),
                        str(status),
                        1 if is_completed else 0,
                        listings_json,
                        audit_json,
                        int(attempts),
                        now_str,
                    ),
                )
            return True
        finally:
            conn.close()

    def mark_excel_committed(self, combo_keys: List[str]) -> None:
        """Marks persisted work items as flushed and atomically committed to Excel."""
        if not combo_keys:
            return
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn = self._connect()
        try:
            with conn:
                conn.executemany(
                    "UPDATE work_items SET excel_committed = 1 WHERE combo_key = ?",
                    [(k,) for k in combo_keys],
                )
                conn.execute(
                    """
                    INSERT INTO store_meta (key, value) VALUES ('last_excel_commit_at', ?)
                    ON CONFLICT(key) DO UPDATE SET value = excluded.value
                    """,
                    (now_str,),
                )
        finally:
            conn.close()

    def load_items_in_range(
        self,
        start_date: date,
        end_date: date,
        collection_date: Optional[date] = None,
    ) -> List[Dict[str, Any]]:
        """
        Loads persisted work items whose travel_date lies within [start_date, end_date].
        When collection_date is provided, ONLY returns items collected on that date so
        stale previous-day checkpoints are never reused as today's fresh run.
        """
        s_iso = start_date.strftime("%Y-%m-%d")
        e_iso = end_date.strftime("%Y-%m-%d")
        conn = self._connect()
        try:
            if collection_date is not None:
                c_iso = collection_date.strftime("%Y-%m-%d")
                rows = conn.execute(
                    """
                    SELECT combo_key, route_id, route_name, travel_date, collection_date, snapshot_id,
                           status, is_completed, listings_json, audit_json, attempts,
                           excel_committed, updated_at
                    FROM work_items
                    WHERE travel_date >= ? AND travel_date <= ? AND collection_date = ?
                    ORDER BY route_id ASC, travel_date ASC
                    """,
                    (s_iso, e_iso, c_iso),
                ).fetchall()
            else:
                rows = conn.execute(
                    """
                    SELECT combo_key, route_id, route_name, travel_date, collection_date, snapshot_id,
                           status, is_completed, listings_json, audit_json, attempts,
                           excel_committed, updated_at
                    FROM work_items
                    WHERE travel_date >= ? AND travel_date <= ?
                    ORDER BY route_id ASC, travel_date ASC
                    """,
                    (s_iso, e_iso),
                ).fetchall()
            out: List[Dict[str, Any]] = []
            for r in rows:
                out.append({
                    "combo_key": r["combo_key"],
                    "route_id": r["route_id"],
                    "route_name": r["route_name"],
                    "travel_date": r["travel_date"],
                    "collection_date": r["collection_date"],
                    "snapshot_id": r["snapshot_id"],
                    "status": r["status"],
                    "is_completed": bool(r["is_completed"]),
                    "listings": deserialize_payload(r["listings_json"]),
                    "audit_entry": deserialize_payload(r["audit_json"]),
                    "attempts": int(r["attempts"]),
                    "excel_committed": bool(r["excel_committed"]),
                    "updated_at": r["updated_at"],
                })
            return out
        finally:
            conn.close()

    def get_uncommitted_excel_items(self, start_date: date, end_date: date) -> List[Dict[str, Any]]:
        """Returns persisted items in range that have not yet been committed to the Excel workbook."""
        return [
            item
            for item in self.load_items_in_range(start_date, end_date)
            if not item["excel_committed"]
        ]
