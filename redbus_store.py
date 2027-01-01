"""
Authoritative Versioned SQLite Data Store for RedBus Automation.

Provides:
- Versioned schema migrations with forward (migrate_up) and rollback (migrate_down) support
- Controlled single-writer serialization lock (WAL mode + synchronous=FULL)
- Stable unique keys and idempotent upserts for routes, observations, collection jobs,
  and report runs
- Provenance, freshness timestamps, validation statuses, and retry history
- Non-destructive import from legacy Task 1 / Task 2 SQLite checkpoint stores
"""

import json
import os
import sqlite3
import threading
from datetime import date, datetime
from typing import Any, Dict, List, Optional, Tuple

from config import ROUTES_40
from task2_checkpoint_store import deserialize_payload, serialize_payload


LATEST_SCHEMA_VERSION = 2

MIGRATION_V2_UP = [
    """
    CREATE TABLE IF NOT EXISTS immutable_observations (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        run_id TEXT NOT NULL,
        snapshot_id TEXT NOT NULL,
        collection_date TEXT NOT NULL,
        collected_at TEXT NOT NULL,
        travel_date TEXT NOT NULL,
        route_id INTEGER NOT NULL,
        direction TEXT NOT NULL DEFAULT '',
        service_identity TEXT NOT NULL,
        calculation_version TEXT NOT NULL DEFAULT '2.2.0',
        source_provenance_json TEXT NOT NULL DEFAULT '{}',
        field_status_json TEXT NOT NULL DEFAULT '{}',
        listing_json TEXT NOT NULL,
        UNIQUE(snapshot_id, route_id, travel_date, service_identity)
    )
    """,
    """
    CREATE INDEX IF NOT EXISTS idx_imm_obs_snap_route_date
    ON immutable_observations(snapshot_id, route_id, travel_date)
    """,
    """
    CREATE TABLE IF NOT EXISTS verified_calculations (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        snapshot_id TEXT NOT NULL,
        route_id INTEGER NOT NULL,
        travel_date TEXT NOT NULL,
        service_identity TEXT NOT NULL,
        calculation_version TEXT NOT NULL,
        actual_rate REAL,
        average_rate REAL,
        basic_rate REAL,
        booked_seats INTEGER,
        total_seats INTEGER,
        verification_status TEXT NOT NULL,
        verified_at TEXT NOT NULL,
        UNIQUE(snapshot_id, route_id, travel_date, service_identity, calculation_version)
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS publication_manifests (
        manifest_id TEXT PRIMARY KEY,
        run_id TEXT NOT NULL,
        snapshot_id TEXT NOT NULL,
        output_path TEXT NOT NULL,
        sha256 TEXT NOT NULL,
        validation_status TEXT NOT NULL,
        published_at TEXT NOT NULL,
        details_json TEXT NOT NULL DEFAULT '{}'
    )
    """,
]

MIGRATION_V1_UP = [
    """
    CREATE TABLE IF NOT EXISTS schema_migrations (
        version INTEGER PRIMARY KEY,
        description TEXT NOT NULL,
        applied_at TEXT NOT NULL
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS routes (
        route_id INTEGER PRIMARY KEY,
        direction TEXT NOT NULL,
        from_city TEXT NOT NULL,
        to_city TEXT NOT NULL,
        display_route TEXT NOT NULL,
        sheet_name TEXT NOT NULL,
        state TEXT NOT NULL,
        km INTEGER NOT NULL
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS observations (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        route_id INTEGER NOT NULL,
        travel_date TEXT NOT NULL,
        bus_identity TEXT NOT NULL,
        operator TEXT NOT NULL,
        model_type TEXT,
        dep_point TEXT,
        dep_time TEXT,
        arr_point TEXT,
        arr_time TEXT,
        total_seats INTEGER,
        booked_seats INTEGER,
        actual_rate REAL,
        average_rate REAL,
        basic_rate REAL,
        average_rate_tie INTEGER NOT NULL DEFAULT 0,
        seat_layout_complete INTEGER NOT NULL DEFAULT 0,
        washroom TEXT,
        bus_routes TEXT,
        listing_json TEXT NOT NULL,
        source_provenance TEXT NOT NULL,
        fetched_at TEXT NOT NULL,
        validation_status TEXT NOT NULL,
        freshness_state TEXT NOT NULL DEFAULT 'VERIFIED_FRESH',
        UNIQUE(route_id, travel_date, bus_identity)
    )
    """,
    """
    CREATE INDEX IF NOT EXISTS idx_obs_route_date
    ON observations(route_id, travel_date)
    """,
    """
    CREATE INDEX IF NOT EXISTS idx_obs_date_freshness
    ON observations(travel_date, validation_status, freshness_state)
    """,
    """
    CREATE TABLE IF NOT EXISTS collection_jobs (
        job_key TEXT PRIMARY KEY,
        task_scope TEXT NOT NULL,
        route_id INTEGER NOT NULL,
        travel_date TEXT NOT NULL,
        status TEXT NOT NULL,
        attempts INTEGER NOT NULL DEFAULT 0,
        buses_reported INTEGER NOT NULL DEFAULT 0,
        buses_collected INTEGER NOT NULL DEFAULT 0,
        seat_layouts_verified INTEGER NOT NULL DEFAULT 0,
        pagination_complete INTEGER NOT NULL DEFAULT 0,
        source_provenance TEXT NOT NULL,
        last_error TEXT DEFAULT '',
        audit_json TEXT NOT NULL DEFAULT '{}',
        fetched_at TEXT NOT NULL,
        updated_at TEXT NOT NULL
    )
    """,
    """
    CREATE INDEX IF NOT EXISTS idx_jobs_scope_date
    ON collection_jobs(task_scope, travel_date, status)
    """,
    """
    CREATE TABLE IF NOT EXISTS report_runs (
        run_id TEXT PRIMARY KEY,
        mode TEXT NOT NULL,
        gate_status TEXT NOT NULL,
        started_at TEXT NOT NULL,
        finished_at TEXT NOT NULL,
        elapsed_sec REAL NOT NULL,
        manifest_json TEXT NOT NULL
    )
    """,
]

MIGRATION_V1_DOWN = [
    "DROP TABLE IF EXISTS report_runs",
    "DROP INDEX IF EXISTS idx_jobs_scope_date",
    "DROP TABLE IF EXISTS collection_jobs",
    "DROP INDEX IF EXISTS idx_obs_date_freshness",
    "DROP INDEX IF EXISTS idx_obs_route_date",
    "DROP TABLE IF EXISTS observations",
    "DROP TABLE IF EXISTS routes",
    "DELETE FROM schema_migrations WHERE version = 1",
]


def make_bus_identity(listing: Dict[str, Any]) -> str:
    """Builds a deterministic stable bus identity key from operator + dep_time + dep_point."""
    op = str(listing.get("Operator") or "").strip().lower()
    dep_t = listing.get("Dep Time")
    if isinstance(dep_t, datetime):
        t_str = dep_t.strftime("%H:%M")
    else:
        t_str = str(dep_t or "").strip()[:16]
    dep_p = str(listing.get("Dep Point") or "").strip().lower()
    return f"{op}|{t_str}|{dep_p}"


class RedBusDataStore:
    """Authoritative versioned SQLite WAL store with controlled single-writer locking."""

    def __init__(self, db_path: str):
        self.db_path = os.path.abspath(db_path)
        os.makedirs(os.path.dirname(self.db_path), exist_ok=True)
        self._write_lock = threading.Lock()
        self.migrate_up()
        self._ensure_task3_historical_tables()
        self.seed_routes(ROUTES_40)

    def _ensure_task3_historical_tables(self) -> None:
        """Creates Task 3 historical comparison tables inside redbus_master_store.db."""
        with self._write_lock:
            conn = self._connect()
            try:
                with conn:
                    conn.execute(
                        """
                        CREATE TABLE IF NOT EXISTS task3_run_observations (
                            source_run_id TEXT NOT NULL,
                            route_id INTEGER NOT NULL,
                            bus_id TEXT NOT NULL,
                            operator_name TEXT NOT NULL,
                            model_name TEXT,
                            collection_date TEXT NOT NULL,
                            journey_date TEXT NOT NULL,
                            booked_seats INTEGER,
                            actual_rate REAL,
                            collected_at TEXT NOT NULL,
                            record_status TEXT NOT NULL,
                            PRIMARY KEY (source_run_id, route_id, bus_id, collection_date, journey_date)
                        )
                        """
                    )
                    conn.execute(
                        """
                        CREATE TABLE IF NOT EXISTS task3_historical_observations (
                            route_id INTEGER NOT NULL,
                            bus_id TEXT NOT NULL,
                            operator_name TEXT NOT NULL,
                            model_name TEXT,
                            collection_date TEXT NOT NULL,
                            journey_date TEXT NOT NULL,
                            booked_seats INTEGER,
                            actual_rate REAL,
                            collected_at TEXT NOT NULL,
                            source_run_id TEXT NOT NULL,
                            record_status TEXT NOT NULL,
                            PRIMARY KEY (route_id, bus_id, collection_date, journey_date)
                        )
                        """
                    )
                    conn.execute(
                        """
                        CREATE INDEX IF NOT EXISTS idx_t3_hist_route_dates
                        ON task3_historical_observations(route_id, collection_date, journey_date)
                        """
                    )
                    conn.execute(
                        """
                        CREATE TABLE IF NOT EXISTS task3_ingestion_runs (
                            source_run_id TEXT PRIMARY KEY,
                            ingested_at TEXT NOT NULL,
                            collection_date TEXT NOT NULL,
                            imported_count INTEGER NOT NULL DEFAULT 0,
                            duplicates_prevented INTEGER NOT NULL DEFAULT 0,
                            rejected_count INTEGER NOT NULL DEFAULT 0,
                            status TEXT NOT NULL
                        )
                        """
                    )
            finally:
                conn.close()

    def ingest_task3_observations(
        self,
        records: List[Dict[str, Any]],
        source_run_id: str,
        period_start: date,
        period_end: date,
    ) -> Dict[str, int]:
        """
        Transaction-safe, idempotent ingestion of validated Task 2 observations into
        Task 3 historical storage.
        - Rejects observations outside [period_start, period_end] (no November data).
        - Rejects observations with missing/ambiguous collection_date or bus_id.
        - Never overwrites an existing valid booked_seats/actual_rate with NULL/missing.
        - Preserves run-level provenance for multiple runs on the same day.
        """
        s_iso = period_start.strftime("%Y-%m-%d")
        e_iso = period_end.strftime("%Y-%m-%d")
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        imported = 0
        duplicates_prevented = 0
        rejected = 0
        coll_dates_seen = set()

        with self._write_lock:
            conn = self._connect()
            try:
                with conn:
                    for rec in records:
                        rid = rec.get("route_id")
                        bus_id = str(rec.get("bus_id") or "").strip()
                        op_name = str(rec.get("operator_name") or "").strip()
                        model_name = rec.get("model_name")
                        if model_name is not None:
                            model_name = str(model_name).strip() or None
                        c_date = str(rec.get("collection_date") or "").strip()[:10]
                        j_date = str(rec.get("journey_date") or "").strip()[:10]
                        collected_at = str(rec.get("collected_at") or "").strip()
                        rec_status = str(rec.get("record_status") or "VALID").strip()
                        booked = rec.get("booked_seats")
                        rate = rec.get("actual_rate")

                        # Validate mandatory identity, collection timestamp, and December bounds
                        if (
                            rid is None
                            or not bus_id
                            or not op_name
                            or len(c_date) != 10
                            or len(j_date) != 10
                            or not collected_at
                        ):
                            rejected += 1
                            continue
                        if not (s_iso <= c_date <= e_iso) or not (s_iso <= j_date <= e_iso):
                            rejected += 1
                            continue
                        if booked is None and rate is None:
                            rejected += 1
                            continue

                        coll_dates_seen.add(c_date)

                        # 1. Insert run-level provenance (idempotent for repeated processing of same run)
                        cur = conn.execute(
                            """
                            INSERT OR IGNORE INTO task3_run_observations (
                                source_run_id, route_id, bus_id, operator_name, model_name,
                                collection_date, journey_date, booked_seats, actual_rate,
                                collected_at, record_status
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            (
                                source_run_id,
                                int(rid),
                                bus_id,
                                op_name,
                                model_name,
                                c_date,
                                j_date,
                                int(booked) if booked is not None else None,
                                float(rate) if rate is not None else None,
                                collected_at,
                                rec_status,
                            ),
                        )
                        if cur.rowcount == 0:
                            duplicates_prevented += 1
                            continue

                        # 2. Upsert daily view: preserve valid values; latest valid run wins on same day
                        conn.execute(
                            """
                            INSERT INTO task3_historical_observations (
                                route_id, bus_id, operator_name, model_name,
                                collection_date, journey_date, booked_seats, actual_rate,
                                collected_at, source_run_id, record_status
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            ON CONFLICT(route_id, bus_id, collection_date, journey_date) DO UPDATE SET
                                operator_name = CASE WHEN excluded.operator_name != '' THEN excluded.operator_name ELSE task3_historical_observations.operator_name END,
                                model_name = COALESCE(excluded.model_name, task3_historical_observations.model_name),
                                booked_seats = COALESCE(excluded.booked_seats, task3_historical_observations.booked_seats),
                                actual_rate = COALESCE(excluded.actual_rate, task3_historical_observations.actual_rate),
                                collected_at = CASE WHEN excluded.collected_at >= task3_historical_observations.collected_at THEN excluded.collected_at ELSE task3_historical_observations.collected_at END,
                                source_run_id = CASE WHEN excluded.collected_at >= task3_historical_observations.collected_at THEN excluded.source_run_id ELSE task3_historical_observations.source_run_id END,
                                record_status = excluded.record_status
                            """,
                            (
                                int(rid),
                                bus_id,
                                op_name,
                                model_name,
                                c_date,
                                j_date,
                                int(booked) if booked is not None else None,
                                float(rate) if rate is not None else None,
                                collected_at,
                                source_run_id,
                                rec_status,
                            ),
                        )
                        imported += 1

                    conn.execute(
                        """
                        INSERT INTO task3_ingestion_runs (
                            source_run_id, ingested_at, collection_date,
                            imported_count, duplicates_prevented, rejected_count, status
                        ) VALUES (?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(source_run_id) DO UPDATE SET
                            ingested_at = excluded.ingested_at,
                            imported_count = task3_ingestion_runs.imported_count + excluded.imported_count,
                            duplicates_prevented = task3_ingestion_runs.duplicates_prevented + excluded.duplicates_prevented,
                            rejected_count = task3_ingestion_runs.rejected_count + excluded.rejected_count,
                            status = excluded.status
                        """,
                        (
                            source_run_id,
                            now_str,
                            sorted(coll_dates_seen)[-1] if coll_dates_seen else s_iso,
                            imported,
                            duplicates_prevented,
                            rejected,
                            "COMMITTED" if imported > 0 or duplicates_prevented > 0 else "NO_NEW_RECORDS",
                        ),
                    )
            finally:
                conn.close()

        return {
            "imported": imported,
            "duplicates_prevented": duplicates_prevented,
            "rejected": rejected,
        }

    def replace_task3_collection_dates(
        self,
        records: List[Dict[str, Any]],
        source_run_id: str,
        collection_dates_to_replace: List[str],
        period_start: date,
        period_end: date,
    ) -> Dict[str, int]:
        """
        Transactionally refreshes ONLY the specified `collection_dates_to_replace` in
        `task3_run_observations` and `task3_historical_observations` using verified canonical
        records, while preserving 100% of all other historical collection dates untouched.
        """
        target_dates = sorted({str(d)[:10] for d in collection_dates_to_replace if d})
        if not target_dates:
            return self.ingest_task3_observations(records, source_run_id, period_start, period_end)

        with self._write_lock:
            conn = self._connect()
            try:
                with conn:
                    placeholders = ",".join("?" for _ in target_dates)
                    conn.execute(
                        f"DELETE FROM task3_run_observations WHERE collection_date IN ({placeholders})",
                        tuple(target_dates),
                    )
                    conn.execute(
                        f"DELETE FROM task3_historical_observations WHERE collection_date IN ({placeholders})",
                        tuple(target_dates),
                    )
            finally:
                conn.close()

        filtered = [r for r in records if str(r.get("collection_date") or "")[:10] in set(target_dates)]
        return self.ingest_task3_observations(filtered, source_run_id, period_start, period_end)

    def load_task3_historical_grid(
        self,
        period_start: date,
        period_end: date,
    ) -> Dict[int, Dict[str, Dict[str, Any]]]:
        """
        Bulk-loads all historical Task 3 observations for [period_start, period_end]
        in a single SQLite query (zero per-cell queries).
        Returns: {route_id: {bus_id: {"bus_id", "operator_name", "model_name", "cells": {(c_iso, j_iso): (booked, rate)}}}}
        """
        s_iso = period_start.strftime("%Y-%m-%d")
        e_iso = period_end.strftime("%Y-%m-%d")
        conn = self._connect()
        try:
            rows = conn.execute(
                """
                SELECT route_id, bus_id, operator_name, model_name,
                       collection_date, journey_date, booked_seats, actual_rate
                FROM task3_historical_observations
                WHERE collection_date >= ? AND collection_date <= ?
                  AND journey_date >= ? AND journey_date <= ?
                ORDER BY route_id ASC, bus_id ASC, collection_date ASC, journey_date ASC
                """,
                (s_iso, e_iso, s_iso, e_iso),
            ).fetchall()
            grid: Dict[int, Dict[str, Dict[str, Any]]] = {}
            for r in rows:
                rid = int(r["route_id"])
                bid = str(r["bus_id"])
                rmap = grid.setdefault(rid, {})
                bentry = rmap.get(bid)
                if bentry is None:
                    bentry = {
                        "bus_id": bid,
                        "operator_name": str(r["operator_name"] or ""),
                        "model_name": r["model_name"],
                        "cells": {},
                    }
                    rmap[bid] = bentry
                else:
                    if not bentry["model_name"] and r["model_name"]:
                        bentry["model_name"] = r["model_name"]
                bentry["cells"][(str(r["collection_date"]), str(r["journey_date"]))] = (
                    r["booked_seats"],
                    r["actual_rate"],
                )
            return grid
        finally:
            conn.close()

    def verify_integrity(self) -> Tuple[bool, str]:
        """Runs SQLite PRAGMA integrity_check to detect corruption before reads/writes."""
        try:
            conn = self._connect()
            try:
                rows = conn.execute("PRAGMA integrity_check;").fetchall()
                msgs = [str(r[0]) for r in rows if r and r[0] is not None]
                if len(msgs) == 1 and msgs[0].strip().lower() == "ok":
                    return True, "ok"
                return False, "; ".join(msgs) or "unknown integrity failure"
            finally:
                conn.close()
        except Exception as exc:
            return False, str(exc)

    def get_task3_storage_audit(self) -> Dict[str, Any]:
        """Returns verified storage metrics for Task 3 historical persistence."""
        integrity_ok, integrity_msg = self.verify_integrity()
        if not integrity_ok:
            return {
                "db_path": os.path.abspath(self.db_path),
                "integrity_ok": False,
                "integrity_message": integrity_msg,
                "record_count": 0,
                "stored_collection_dates": [],
                "stored_route_count": 0,
                "stored_bus_count": 0,
            }
        conn = self._connect()
        try:
            rec_cnt = int(
                conn.execute("SELECT COUNT(*) FROM task3_historical_observations").fetchone()[0]
            )
            c_dates = [
                str(r[0])
                for r in conn.execute(
                    "SELECT DISTINCT collection_date FROM task3_historical_observations ORDER BY collection_date ASC"
                ).fetchall()
                if r and r[0]
            ]
            rt_cnt = int(
                conn.execute(
                    "SELECT COUNT(DISTINCT route_id) FROM task3_historical_observations"
                ).fetchone()[0]
            )
            bus_cnt = int(
                conn.execute(
                    "SELECT COUNT(*) FROM (SELECT DISTINCT route_id, bus_id FROM task3_historical_observations)"
                ).fetchone()[0]
            )
            return {
                "db_path": os.path.abspath(self.db_path),
                "integrity_ok": True,
                "integrity_message": "ok",
                "record_count": rec_cnt,
                "stored_collection_dates": c_dates,
                "stored_route_count": rt_cnt,
                "stored_bus_count": bus_cnt,
            }
        finally:
            conn.close()

    def create_task3_backup(
        self,
        backup_dir: str,
        retention_count: int = 7,
        as_of_date: Optional[date] = None,
    ) -> Dict[str, Any]:
        """
        Creates a transaction-consistent SQLite online backup (safe under WAL mode),
        verifies PRAGMA integrity_check on the backup file, atomically publishes it,
        and retains the latest `retention_count` daily backups.
        """
        os.makedirs(backup_dir, exist_ok=True)
        day_tag = (as_of_date or datetime.now().date()).strftime("%Y%m%d")
        final_path = os.path.join(backup_dir, f"task3_history_backup_{day_tag}.sqlite")
        tmp_path = os.path.join(backup_dir, f".tmp_backup_{day_tag}_{os.getpid()}.sqlite")

        try:
            src_conn = self._connect()
            try:
                dst_conn = sqlite3.connect(tmp_path, timeout=30.0)
                try:
                    src_conn.backup(dst_conn)
                    dst_conn.commit()
                    chk = dst_conn.execute("PRAGMA integrity_check;").fetchall()
                    chk_msgs = [str(r[0]) for r in chk if r and r[0] is not None]
                    if not (len(chk_msgs) == 1 and chk_msgs[0].strip().lower() == "ok"):
                        raise RuntimeError(f"Backup integrity check failed: {chk_msgs}")
                finally:
                    dst_conn.close()
            finally:
                src_conn.close()

            with open(tmp_path, "rb+") as fh:
                fh.flush()
                os.fsync(fh.fileno())
            os.replace(tmp_path, final_path)

            # Prune older backups beyond retention_count
            backups = sorted(
                [
                    os.path.join(backup_dir, f)
                    for f in os.listdir(backup_dir)
                    if f.startswith("task3_history_backup_") and f.endswith(".sqlite")
                ]
            )
            pruned = 0
            while len(backups) > max(1, int(retention_count)):
                oldest = backups.pop(0)
                try:
                    os.remove(oldest)
                    pruned += 1
                except OSError:
                    break

            return {
                "backup_ok": True,
                "backup_path": os.path.abspath(final_path),
                "backup_dir": os.path.abspath(backup_dir),
                "retained_backups": len(backups),
                "pruned_backups": pruned,
            }
        except Exception as exc:
            try:
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
            except OSError:
                pass
            return {
                "backup_ok": False,
                "backup_path": "",
                "backup_dir": os.path.abspath(backup_dir),
                "retained_backups": 0,
                "pruned_backups": 0,
                "error": str(exc),
            }

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(self.db_path, timeout=30.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA synchronous=FULL;")
        conn.execute("PRAGMA busy_timeout=30000;")
        return conn

    def get_schema_version(self) -> int:
        conn = self._connect()
        try:
            row = conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table' AND name='schema_migrations'"
            ).fetchone()
            if not row:
                return 0
            v = conn.execute("SELECT MAX(version) AS v FROM schema_migrations").fetchone()
            return int(v["v"]) if (v and v["v"] is not None) else 0
        finally:
            conn.close()

    def migrate_up(
        self,
        target_version: int = LATEST_SCHEMA_VERSION,
        create_recovery_snapshot_before: bool = True,
        recovery_dir: Optional[str] = None,
    ) -> int:
        with self._write_lock:
            current = self.get_schema_version()
            if current >= target_version:
                return current
            # Create a verified compressed recovery snapshot BEFORE migrating an existing non-empty DB
            if create_recovery_snapshot_before and current > 0 and os.path.isfile(self.db_path) and os.path.getsize(self.db_path) > 0:
                from db_recovery import create_recovery_snapshot
                snap_res = create_recovery_snapshot(
                    self.db_path,
                    reason=f"pre_migrate_v{current}_to_v{target_version}",
                    recovery_dir=recovery_dir,
                )
                if not snap_res.get("ok"):
                    raise RuntimeError(
                        f"Refusing schema migration v{current}->v{target_version}: pre-migration recovery snapshot failed: {snap_res.get('reason')}"
                    )
            conn = self._connect()
            try:
                with conn:
                    if current < 1 <= target_version:
                        for stmt in MIGRATION_V1_UP:
                            conn.execute(stmt)
                        conn.execute(
                            """
                            INSERT OR REPLACE INTO schema_migrations (version, description, applied_at)
                            VALUES (1, 'Initial authoritative observations, jobs, routes, report_runs schema', ?)
                            """,
                            (datetime.now().strftime("%Y-%m-%d %H:%M:%S"),),
                        )
                    if current < 2 <= target_version:
                        for stmt in MIGRATION_V2_UP:
                            conn.execute(stmt)
                        # Safely add snapshot/run provenance columns to existing tables without data loss
                        obs_cols = {r[1] for r in conn.execute("PRAGMA table_info(observations)").fetchall()}
                        if "run_id" not in obs_cols:
                            conn.execute("ALTER TABLE observations ADD COLUMN run_id TEXT DEFAULT ''")
                        if "snapshot_id" not in obs_cols:
                            conn.execute("ALTER TABLE observations ADD COLUMN snapshot_id TEXT DEFAULT ''")
                        if "calculation_version" not in obs_cols:
                            conn.execute("ALTER TABLE observations ADD COLUMN calculation_version TEXT DEFAULT '2.1.0'")
                        job_cols = {r[1] for r in conn.execute("PRAGMA table_info(collection_jobs)").fetchall()}
                        if "run_id" not in job_cols:
                            conn.execute("ALTER TABLE collection_jobs ADD COLUMN run_id TEXT DEFAULT ''")
                        if "snapshot_id" not in job_cols:
                            conn.execute("ALTER TABLE collection_jobs ADD COLUMN snapshot_id TEXT DEFAULT ''")
                        conn.execute(
                            """
                            INSERT OR REPLACE INTO schema_migrations (version, description, applied_at)
                            VALUES (2, 'Immutable snapshot observations, verified calculations, publication manifests', ?)
                            """,
                            (datetime.now().strftime("%Y-%m-%d %H:%M:%S"),),
                        )
            finally:
                conn.close()
            return self.get_schema_version()

    def migrate_down(
        self,
        target_version: int = 0,
        create_recovery_snapshot_before: bool = True,
        recovery_dir: Optional[str] = None,
    ) -> int:
        with self._write_lock:
            current = self.get_schema_version()
            if current <= target_version:
                return current
            if create_recovery_snapshot_before and os.path.isfile(self.db_path) and os.path.getsize(self.db_path) > 0:
                from db_recovery import create_recovery_snapshot
                snap_res = create_recovery_snapshot(
                    self.db_path,
                    reason=f"pre_rollback_v{current}_to_v{target_version}",
                    recovery_dir=recovery_dir,
                )
                if not snap_res.get("ok"):
                    raise RuntimeError(
                        f"Refusing schema rollback v{current}->v{target_version}: pre-rollback recovery snapshot failed: {snap_res.get('reason')}"
                    )
            conn = self._connect()
            try:
                with conn:
                    if current >= 1 > target_version:
                        for stmt in MIGRATION_V1_DOWN:
                            conn.execute(stmt)
            finally:
                conn.close()
            return self.get_schema_version()

    def seed_routes(self, routes: List[Dict[str, Any]]) -> None:
        with self._write_lock:
            conn = self._connect()
            try:
                with conn:
                    conn.executemany(
                        """
                        INSERT INTO routes (
                            route_id, direction, from_city, to_city,
                            display_route, sheet_name, state, km
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(route_id) DO UPDATE SET
                            direction = excluded.direction,
                            from_city = excluded.from_city,
                            to_city = excluded.to_city,
                            display_route = excluded.display_route,
                            sheet_name = excluded.sheet_name,
                            state = excluded.state,
                            km = excluded.km
                        """,
                        [
                            (
                                int(r["id"]),
                                str(r["direction"]),
                                str(r["from_city"]),
                                str(r["to_city"]),
                                str(r["display_route"]),
                                str(r["sheet_name"]),
                                str(r["state"]),
                                int(r["km"]),
                            )
                            for r in routes
                        ],
                    )
            finally:
                conn.close()

    def upsert_observations_and_job(
        self,
        task_scope: str,
        route_id: int,
        travel_date: date,
        listings: List[Dict[str, Any]],
        status: str,
        source_provenance: str,
        audit_entry: Optional[Dict[str, Any]] = None,
        attempts: int = 1,
        buses_reported: int = 0,
        seat_layouts_verified: int = 0,
        pagination_complete: bool = True,
        last_error: str = "",
        fetched_at: Optional[str] = None,
        run_id: str = "",
        snapshot_id: str = "",
        direction: str = "",
        calculation_version: str = "2.2.0",
    ) -> int:
        """
        Atomically upserts all bus observations (latest-state projection with monotonicity guard),
        inserts immutable snapshot observations, and updates the parent collection_job record
        inside a single controlled SQLite transaction.
        """
        d_iso = travel_date.strftime("%Y-%m-%d")
        now_str = fetched_at or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        coll_date_iso = now_str[:10]
        eff_run_id = str(run_id or f"RUN_{coll_date_iso}")
        eff_snap_id = str(snapshot_id or f"SNAP_{now_str.replace(' ', 'T')}")
        job_key = f"{task_scope}_{route_id}_{d_iso}"

        with self._write_lock:
            conn = self._connect()
            try:
                with conn:
                    obs_rows = []
                    imm_rows = []
                    for b in listings:
                        bid = make_bus_identity(b)
                        dep_t = b.get("Dep Time")
                        arr_t = b.get("Arr Time")
                        dep_t_s = dep_t.isoformat() if isinstance(dep_t, datetime) else (str(dep_t) if dep_t else None)
                        arr_t_s = arr_t.isoformat() if isinstance(arr_t, datetime) else (str(arr_t) if arr_t else None)
                        sl_comp = 1 if b.get("seat_layout_complete", b.get("Has Seat Layout", False)) else 0
                        val_status = "VALID" if b.get("Actual Rate") is not None else "MISSING_RATE"
                        b_calc_ver = str(b.get("calculation_version") or calculation_version)
                        b_dir = str(direction or b.get("direction") or "")
                        payload_str = serialize_payload(b)
                        obs_rows.append((
                            int(route_id),
                            d_iso,
                            bid,
                            str(b.get("Operator") or "").strip(),
                            b.get("Model Type"),
                            b.get("Dep Point"),
                            dep_t_s,
                            b.get("Arr Point") or b.get("Arr point"),
                            arr_t_s,
                            b.get("Total Seats"),
                            b.get("Booked Seats"),
                            b.get("Actual Rate"),
                            b.get("Average Rate"),
                            b.get("Basic Rate"),
                            1 if b.get("average_rate_tie") else 0,
                            sl_comp,
                            b.get("Washroom"),
                            b.get("Bus Routes"),
                            payload_str,
                            source_provenance,
                            now_str,
                            val_status,
                            "VERIFIED_FRESH",
                            eff_run_id,
                            eff_snap_id,
                            b_calc_ver,
                        ))
                        field_statuses = {
                            "actual_rate_status": b.get("actual_rate_status", val_status),
                            "average_rate_status": b.get("average_rate_status", ""),
                            "basic_rate_status": b.get("basic_rate_status", ""),
                            "booked_seats_status": b.get("booked_seats_status", ""),
                        }
                        imm_rows.append((
                            eff_run_id,
                            eff_snap_id,
                            coll_date_iso,
                            now_str,
                            d_iso,
                            int(route_id),
                            b_dir,
                            bid,
                            b_calc_ver,
                            json.dumps({"source": source_provenance}),
                            json.dumps(field_statuses),
                            payload_str,
                        ))

                    if imm_rows:
                        conn.executemany(
                            """
                            INSERT OR IGNORE INTO immutable_observations (
                                run_id, snapshot_id, collection_date, collected_at,
                                travel_date, route_id, direction, service_identity,
                                calculation_version, source_provenance_json,
                                field_status_json, listing_json
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            imm_rows,
                        )

                    if obs_rows:
                        conn.executemany(
                            """
                            INSERT INTO observations (
                                route_id, travel_date, bus_identity, operator, model_type,
                                dep_point, dep_time, arr_point, arr_time, total_seats,
                                booked_seats, actual_rate, average_rate, basic_rate,
                                average_rate_tie, seat_layout_complete, washroom, bus_routes,
                                listing_json, source_provenance, fetched_at, validation_status,
                                freshness_state, run_id, snapshot_id, calculation_version
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            ON CONFLICT(route_id, travel_date, bus_identity) DO UPDATE SET
                                operator = excluded.operator,
                                model_type = excluded.model_type,
                                dep_point = excluded.dep_point,
                                dep_time = excluded.dep_time,
                                arr_point = excluded.arr_point,
                                arr_time = excluded.arr_time,
                                total_seats = excluded.total_seats,
                                booked_seats = excluded.booked_seats,
                                actual_rate = excluded.actual_rate,
                                average_rate = excluded.average_rate,
                                basic_rate = excluded.basic_rate,
                                average_rate_tie = excluded.average_rate_tie,
                                seat_layout_complete = excluded.seat_layout_complete,
                                washroom = excluded.washroom,
                                bus_routes = excluded.bus_routes,
                                listing_json = excluded.listing_json,
                                source_provenance = excluded.source_provenance,
                                fetched_at = excluded.fetched_at,
                                validation_status = excluded.validation_status,
                                freshness_state = excluded.freshness_state,
                                run_id = excluded.run_id,
                                snapshot_id = excluded.snapshot_id,
                                calculation_version = excluded.calculation_version
                            WHERE excluded.fetched_at >= observations.fetched_at
                            """,
                            obs_rows,
                        )

                    conn.execute(
                        """
                        INSERT INTO collection_jobs (
                            job_key, task_scope, route_id, travel_date, status, attempts,
                            buses_reported, buses_collected, seat_layouts_verified,
                            pagination_complete, source_provenance, last_error,
                            audit_json, fetched_at, updated_at, run_id, snapshot_id
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(job_key) DO UPDATE SET
                            status = excluded.status,
                            attempts = excluded.attempts,
                            buses_reported = excluded.buses_reported,
                            buses_collected = excluded.buses_collected,
                            seat_layouts_verified = excluded.seat_layouts_verified,
                            pagination_complete = excluded.pagination_complete,
                            source_provenance = excluded.source_provenance,
                            last_error = excluded.last_error,
                            audit_json = excluded.audit_json,
                            fetched_at = excluded.fetched_at,
                            updated_at = excluded.updated_at,
                            run_id = excluded.run_id,
                            snapshot_id = excluded.snapshot_id
                        WHERE excluded.fetched_at >= collection_jobs.fetched_at
                        """,
                        (
                            job_key,
                            task_scope,
                            int(route_id),
                            d_iso,
                            str(status),
                            int(attempts),
                            int(buses_reported),
                            len(listings),
                            int(seat_layouts_verified),
                            1 if pagination_complete else 0,
                            source_provenance,
                            str(last_error or ""),
                            serialize_payload(audit_entry or {}),
                            now_str,
                            now_str,
                            eff_run_id,
                            eff_snap_id,
                        ),
                    )
                return len(obs_rows)
            finally:
                conn.close()

    def get_observations_for_route_date(
        self,
        route_id: int,
        travel_date: date,
        snapshot_id: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        d_iso = travel_date.strftime("%Y-%m-%d")
        conn = self._connect()
        try:
            if snapshot_id:
                rows = conn.execute(
                    """
                    SELECT listing_json, collected_at AS fetched_at, source_provenance_json AS source_provenance,
                           snapshot_id, run_id
                    FROM immutable_observations
                    WHERE snapshot_id = ? AND route_id = ? AND travel_date = ?
                    ORDER BY id ASC
                    """,
                    (str(snapshot_id), int(route_id), d_iso),
                ).fetchall()
            else:
                rows = conn.execute(
                    """
                    SELECT listing_json, fetched_at, source_provenance, snapshot_id, run_id
                    FROM observations
                    WHERE route_id = ? AND travel_date = ?
                    ORDER BY id ASC
                    """,
                    (int(route_id), d_iso),
                ).fetchall()
            out: List[Dict[str, Any]] = []
            seen_sid_idx: Dict[str, int] = {}
            for r in rows:
                item = deserialize_payload(r["listing_json"])
                if isinstance(item, dict):
                    item.setdefault("_fetched_at", r["fetched_at"])
                    item.setdefault("_source_provenance", r["source_provenance"])
                    item.setdefault("snapshot_id", r["snapshot_id"])
                    item.setdefault("run_id", r["run_id"])
                    sid = str(item.get("service_id") or item.get("serviceId") or item.get("routeId") or "").strip()
                    if sid:
                        if sid in seen_sid_idx:
                            out[seen_sid_idx[sid]] = item
                        else:
                            seen_sid_idx[sid] = len(out)
                            out.append(item)
                    else:
                        out.append(item)
            return out
        finally:
            conn.close()

    def get_jobs_for_scope(self, task_scope: str, start_date: date, end_date: date) -> Dict[Tuple[int, str], Dict[str, Any]]:
        s_iso = start_date.strftime("%Y-%m-%d")
        e_iso = end_date.strftime("%Y-%m-%d")
        conn = self._connect()
        try:
            rows = conn.execute(
                """
                SELECT job_key, route_id, travel_date, status, attempts,
                       buses_reported, buses_collected, seat_layouts_verified,
                       pagination_complete, source_provenance, last_error,
                       audit_json, fetched_at, updated_at, run_id, snapshot_id
                FROM collection_jobs
                WHERE task_scope = ? AND travel_date >= ? AND travel_date <= ?
                """,
                (task_scope, s_iso, e_iso),
            ).fetchall()
            out: Dict[Tuple[int, str], Dict[str, Any]] = {}
            for r in rows:
                d_row = dict(r)
                d_row["audit_entry"] = deserialize_payload(r["audit_json"]) if r["audit_json"] else {}
                out[(int(r["route_id"]), str(r["travel_date"]))] = d_row
            return out
        finally:
            conn.close()

    def record_publication_manifest(
        self,
        manifest_id: str,
        run_id: str,
        snapshot_id: str,
        output_path: str,
        sha256: str,
        validation_status: str,
        details: Optional[Dict[str, Any]] = None,
    ) -> None:
        with self._write_lock:
            conn = self._connect()
            try:
                with conn:
                    conn.execute(
                        """
                        INSERT OR REPLACE INTO publication_manifests (
                            manifest_id, run_id, snapshot_id, output_path, sha256,
                            validation_status, published_at, details_json
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            manifest_id,
                            run_id,
                            snapshot_id,
                            output_path,
                            sha256,
                            validation_status,
                            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                            json.dumps(details or {}),
                        ),
                    )
            finally:
                conn.close()

    def record_website_verifications(
        self,
        run_id: str,
        snapshot_id: str,
        records: List[Dict[str, Any]],
    ) -> int:
        """Persists website-to-Excel comparison evidence for Task 1, Task 2, and Task 3 auditing."""
        with self._write_lock:
            conn = self._connect()
            try:
                with conn:
                    conn.execute(
                        """
                        CREATE TABLE IF NOT EXISTS website_verifications (
                            id INTEGER PRIMARY KEY AUTOINCREMENT,
                            run_id TEXT NOT NULL,
                            snapshot_id TEXT NOT NULL,
                            route TEXT NOT NULL,
                            operator TEXT NOT NULL,
                            bus_identity TEXT NOT NULL,
                            travel_date TEXT NOT NULL,
                            website_displayed_rate REAL,
                            excel_rate REAL,
                            rate_difference REAL,
                            website_booked_seats INTEGER,
                            excel_booked_seats INTEGER,
                            booked_difference INTEGER,
                            collection_timestamp TEXT NOT NULL,
                            website_verification_timestamp TEXT NOT NULL,
                            source_evidence_ref TEXT NOT NULL,
                            verification_status TEXT NOT NULL,
                            diagnosis TEXT DEFAULT ''
                        )
                        """
                    )
                    rows = [
                        (
                            run_id,
                            snapshot_id,
                            str(r.get("route") or ""),
                            str(r.get("operator") or ""),
                            str(r.get("bus_identity") or ""),
                            str(r.get("travel_date") or "")[:10],
                            r.get("website_displayed_rate"),
                            r.get("excel_rate"),
                            r.get("rate_difference"),
                            r.get("website_booked_seats"),
                            r.get("excel_booked_seats"),
                            r.get("booked_difference"),
                            str(r.get("collection_timestamp") or ""),
                            str(r.get("website_verification_timestamp") or ""),
                            str(r.get("source_evidence_ref") or "NONE"),
                            str(r.get("verification_status") or "WEBSITE VERIFICATION UNAVAILABLE"),
                            str(r.get("diagnosis") or ""),
                        )
                        for r in records
                    ]
                    if rows:
                        conn.executemany(
                            """
                            INSERT INTO website_verifications (
                                run_id, snapshot_id, route, operator, bus_identity, travel_date,
                                website_displayed_rate, excel_rate, rate_difference,
                                website_booked_seats, excel_booked_seats, booked_difference,
                                collection_timestamp, website_verification_timestamp,
                                source_evidence_ref, verification_status, diagnosis
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                            """,
                            rows,
                        )
                return len(rows)
            finally:
                conn.close()

    def record_report_run(
        self,
        run_id: str,
        mode: str,
        gate_status: str,
        started_at: str,
        finished_at: str,
        elapsed_sec: float,
        manifest: Dict[str, Any],
    ) -> None:
        with self._write_lock:
            conn = self._connect()
            try:
                with conn:
                    conn.execute(
                        """
                        INSERT OR REPLACE INTO report_runs (
                            run_id, mode, gate_status, started_at, finished_at, elapsed_sec, manifest_json
                        ) VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            run_id,
                            mode,
                            gate_status,
                            started_at,
                            finished_at,
                            float(elapsed_sec),
                            json.dumps(manifest, default=str),
                        ),
                    )
            finally:
                conn.close()

    def import_from_legacy_checkpoints(
        self,
        task1_db_path: Optional[str] = None,
        task2_db_path: Optional[str] = None,
    ) -> Dict[str, int]:
        """Non-destructively imports existing Task 1 & Task 2 SQLite checkpoint records."""
        imported = {"task1_routes": 0, "task2_combos": 0, "observations": 0}

        if task1_db_path and os.path.isfile(task1_db_path):
            src = sqlite3.connect(task1_db_path, timeout=15.0)
            src.row_factory = sqlite3.Row
            try:
                rows = src.execute("SELECT * FROM task1_routes").fetchall()
                for r in rows:
                    listings = deserialize_payload(r["listings_json"])
                    audit = deserialize_payload(r["audit_json"])
                    td = datetime.strptime(str(r["target_date"])[:10], "%Y-%m-%d").date()
                    cnt = self.upsert_observations_and_job(
                        task_scope="TASK1",
                        route_id=int(r["route_id"]),
                        travel_date=td,
                        listings=listings,
                        status=str(r["status"]),
                        source_provenance=f"legacy_task1_db:{os.path.basename(task1_db_path)}",
                        audit_entry=audit,
                        buses_reported=int(audit.get("buses_reported", len(listings))),
                        seat_layouts_verified=int(audit.get("verified_seat_layouts", 0)),
                        pagination_complete=(str(r["status"]) in ("SUCCESS", "NO_LISTINGS")),
                        fetched_at=str(r["updated_at"]),
                    )
                    imported["task1_routes"] += 1
                    imported["observations"] += cnt
            finally:
                src.close()

        if task2_db_path and os.path.isfile(task2_db_path):
            src = sqlite3.connect(task2_db_path, timeout=15.0)
            src.row_factory = sqlite3.Row
            try:
                rows = src.execute("SELECT * FROM work_items").fetchall()
                for r in rows:
                    listings = deserialize_payload(r["listings_json"])
                    audit = deserialize_payload(r["audit_json"])
                    td = datetime.strptime(str(r["travel_date"])[:10], "%Y-%m-%d").date()
                    cnt = self.upsert_observations_and_job(
                        task_scope="TASK2",
                        route_id=int(r["route_id"]),
                        travel_date=td,
                        listings=listings,
                        status=str(r["status"]),
                        source_provenance=f"legacy_task2_db:{os.path.basename(task2_db_path)}",
                        audit_entry=audit,
                        attempts=int(r["attempts"]),
                        buses_reported=int(audit.get("buses_reported", len(listings))),
                        seat_layouts_verified=int(audit.get("verified_seat_layouts", 0)),
                        pagination_complete=(str(r["status"]) in ("SUCCESS", "SUCCESS_COMPLETE", "VERIFIED_NO_SERVICE", "NO_LISTINGS")),
                        fetched_at=str(r["updated_at"]),
                    )
                    imported["task2_combos"] += 1
                    imported["observations"] += cnt
            finally:
                src.close()

        return imported
