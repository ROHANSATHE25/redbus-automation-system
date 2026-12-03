"""
Durable Transactional SQLite Checkpoint Store for Task 1.

Persists every validated route's listings and audit record inside an ACID SQLite
transaction (WAL mode + synchronous=FULL) with explicit collection_date and snapshot_id
so yesterday's collection is NEVER reused as today's fresh daily execution.
"""

import os
import sqlite3
from datetime import date, datetime
from typing import Any, Dict, List, Optional

from task2_checkpoint_store import serialize_payload, deserialize_payload


TASK1_COMPLETED_STATUSES = frozenset({"SUCCESS", "NO_LISTINGS"})


class Task1CheckpointStore:
    """Transactional SQLite checkpoint store for Task 1 per-route results."""

    def __init__(self, db_path: str):
        self.db_path = os.path.abspath(db_path)
        os.makedirs(os.path.dirname(self.db_path), exist_ok=True)
        self._init_db()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=30.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA synchronous=FULL;")
        conn.execute("PRAGMA busy_timeout=30000;")
        return conn

    def _init_db(self) -> None:
        conn = self._connect()
        try:
            with conn:
                conn.execute(
                    """
                    CREATE TABLE IF NOT EXISTS task1_routes (
                        route_key TEXT PRIMARY KEY,
                        route_id INTEGER NOT NULL,
                        route_name TEXT NOT NULL,
                        target_date TEXT NOT NULL,
                        collection_date TEXT NOT NULL DEFAULT '',
                        snapshot_id TEXT NOT NULL DEFAULT '',
                        status TEXT NOT NULL,
                        is_completed INTEGER NOT NULL DEFAULT 0,
                        listings_json TEXT NOT NULL,
                        audit_json TEXT NOT NULL,
                        excel_committed INTEGER NOT NULL DEFAULT 0,
                        updated_at TEXT NOT NULL
                    )
                    """
                )
                # Auto-migrate older checkpoint DBs missing collection_date / snapshot_id
                existing_cols = {
                    row["name"]
                    for row in conn.execute("PRAGMA table_info(task1_routes)").fetchall()
                }
                if "collection_date" not in existing_cols:
                    conn.execute("ALTER TABLE task1_routes ADD COLUMN collection_date TEXT NOT NULL DEFAULT ''")
                if "snapshot_id" not in existing_cols:
                    conn.execute("ALTER TABLE task1_routes ADD COLUMN snapshot_id TEXT NOT NULL DEFAULT ''")
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_t1_target_coll ON task1_routes(target_date, collection_date)"
                )
        finally:
            conn.close()

    def persist_route(
        self,
        route_id: int,
        route_name: str,
        target_date: date,
        status: str,
        listings: List[Dict[str, Any]],
        audit_entry: Dict[str, Any],
        collection_date: Optional[date] = None,
        snapshot_id: str = "",
    ) -> bool:
        """Atomically persists a route's validated Task 1 listings and audit entry."""
        d_iso = target_date.strftime("%Y-%m-%d")
        c_iso = (collection_date or date.today()).strftime("%Y-%m-%d")
        route_key = f"{route_id}_{d_iso}_{c_iso}"
        is_completed = status in TASK1_COMPLETED_STATUSES
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        conn = self._connect()
        try:
            with conn:
                conn.execute(
                    """
                    INSERT INTO task1_routes (
                        route_key, route_id, route_name, target_date, collection_date, snapshot_id,
                        status, is_completed, listings_json, audit_json, excel_committed, updated_at
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?)
                    ON CONFLICT(route_key) DO UPDATE SET
                        route_name = excluded.route_name,
                        collection_date = excluded.collection_date,
                        snapshot_id = excluded.snapshot_id,
                        status = excluded.status,
                        is_completed = excluded.is_completed,
                        listings_json = excluded.listings_json,
                        audit_json = excluded.audit_json,
                        excel_committed = 0,
                        updated_at = excluded.updated_at
                    """,
                    (
                        route_key,
                        int(route_id),
                        str(route_name),
                        d_iso,
                        c_iso,
                        str(snapshot_id or ""),
                        str(status),
                        1 if is_completed else 0,
                        serialize_payload(listings),
                        serialize_payload(audit_entry),
                        now_str,
                    ),
                )
            return True
        finally:
            conn.close()

    def mark_excel_committed(self, route_keys: List[str]) -> None:
        if not route_keys:
            return
        conn = self._connect()
        try:
            with conn:
                conn.executemany(
                    "UPDATE task1_routes SET excel_committed = 1 WHERE route_key = ?",
                    [(k,) for k in route_keys],
                )
        finally:
            conn.close()

    def load_routes_for_date(
        self,
        target_date: date,
        collection_date: Optional[date] = None,
    ) -> List[Dict[str, Any]]:
        """
        Loads persisted Task 1 routes for target_date.
        When collection_date is provided (default for daily execution), ONLY returns records
        collected on that exact collection_date so previous-day data is never reused as fresh.
        """
        d_iso = target_date.strftime("%Y-%m-%d")
        conn = self._connect()
        try:
            if collection_date is not None:
                c_iso = collection_date.strftime("%Y-%m-%d")
                rows = conn.execute(
                    """
                    SELECT route_key, route_id, route_name, target_date, collection_date, snapshot_id,
                           status, is_completed, listings_json, audit_json, excel_committed, updated_at
                    FROM task1_routes
                    WHERE target_date = ? AND collection_date = ?
                    ORDER BY route_id ASC
                    """,
                    (d_iso, c_iso),
                ).fetchall()
            else:
                rows = conn.execute(
                    """
                    SELECT route_key, route_id, route_name, target_date, collection_date, snapshot_id,
                           status, is_completed, listings_json, audit_json, excel_committed, updated_at
                    FROM task1_routes
                    WHERE target_date = ?
                    ORDER BY route_id ASC
                    """,
                    (d_iso,),
                ).fetchall()
            return [
                {
                    "route_key": r["route_key"],
                    "route_id": r["route_id"],
                    "route_name": r["route_name"],
                    "target_date": r["target_date"],
                    "collection_date": r["collection_date"],
                    "snapshot_id": r["snapshot_id"],
                    "status": r["status"],
                    "is_completed": bool(r["is_completed"]),
                    "listings": deserialize_payload(r["listings_json"]),
                    "audit_entry": deserialize_payload(r["audit_json"]),
                    "excel_committed": bool(r["excel_committed"]),
                    "updated_at": r["updated_at"],
                }
                for r in rows
            ]
        finally:
            conn.close()
