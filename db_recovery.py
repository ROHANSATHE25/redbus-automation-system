"""
Controlled SQLite Recovery Snapshot Manager for RedBus Automation.

Implements safe, on-demand and pre-migration recovery protection without redundant
daily multi-GB backups:
- Uses the SQLite Online Backup API (transactionally safe under WAL mode).
- Validates every candidate snapshot with PRAGMA integrity_check before compression.
- Compresses snapshots with gzip (.sqlite.gz) and deduplicates via SHA-256 content
  fingerprints so identical database states never create duplicate archives.
- Stores recovery snapshots OUTSIDE the active database directory and Git repository
  (default: ~/.redbus_recovery_snapshots, overridable via REDBUS_RECOVERY_DIR).
- Maintains a configurable retention policy while always preserving the last
  known-good recovery point.
"""

from __future__ import annotations

import gzip
import hashlib
import json
import os
import shutil
import sqlite3
import tempfile
import threading
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


DEFAULT_RECOVERY_DIR = Path.home() / ".redbus_recovery_snapshots"
DEFAULT_RETENTION_COUNT = 3


def get_default_recovery_dir() -> Path:
    """Returns external recovery directory outside the active DB directory and Git repo."""
    env_dir = os.getenv("REDBUS_RECOVERY_DIR", "").strip()
    if env_dir:
        return Path(env_dir).expanduser().resolve()
    return DEFAULT_RECOVERY_DIR.resolve()


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _verify_sqlite_integrity(db_path: Path) -> Tuple[bool, str]:
    conn = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True, timeout=30.0)
    try:
        rows = conn.execute("PRAGMA integrity_check;").fetchall()
        msgs = [str(r[0]) for r in rows if r and r[0] is not None]
        ok = len(msgs) == 1 and msgs[0].strip().lower() == "ok"
        return ok, "; ".join(msgs) if msgs else "EMPTY_RESULT"
    finally:
        conn.close()


def _load_manifest(recovery_dir: Path) -> Dict[str, Any]:
    mpath = recovery_dir / "recovery_manifest.json"
    if not mpath.is_file():
        return {"snapshots": [], "last_known_good": None}
    try:
        return json.loads(mpath.read_text(encoding="utf-8"))
    except Exception:
        return {"snapshots": [], "last_known_good": None}


def _save_manifest(recovery_dir: Path, manifest: Dict[str, Any]) -> None:
    recovery_dir.mkdir(parents=True, exist_ok=True)
    mpath = recovery_dir / "recovery_manifest.json"
    tmp = recovery_dir / f".recovery_manifest_{os.getpid()}.tmp"
    tmp.write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    os.replace(tmp, mpath)


def create_recovery_snapshot(
    source_db_path: str,
    reason: str = "pre_migration",
    recovery_dir: Optional[str] = None,
    retention_count: int = DEFAULT_RETENTION_COUNT,
    compress: bool = True,
) -> Dict[str, Any]:
    """
    Creates a transactionally consistent, integrity-verified, fingerprint-deduplicated
    SQLite recovery snapshot outside the active DB directory and Git repository.
    """
    src_path = Path(source_db_path).resolve()
    if not src_path.is_file():
        return {
            "ok": False,
            "skipped": True,
            "reason": f"Source database does not exist: {src_path}",
            "snapshot_path": "",
        }

    out_dir = Path(recovery_dir).expanduser().resolve() if recovery_dir else get_default_recovery_dir()
    out_dir.mkdir(parents=True, exist_ok=True)

    # Guard: ensure recovery directory is not identical to active DB directory unless explicitly requested in tests
    if recovery_dir is None and out_dir == src_path.parent:
        out_dir = DEFAULT_RECOVERY_DIR.resolve()
        out_dir.mkdir(parents=True, exist_ok=True)

    tmp_dir = Path(tempfile.mkdtemp(prefix="redbus_snap_"))
    raw_snap = tmp_dir / f"{src_path.stem}_raw.sqlite"
    try:
        # 1. Transaction-safe SQLite Online Backup API (WAL safe)
        src_conn = sqlite3.connect(str(src_path), timeout=30.0)
        try:
            dst_conn = sqlite3.connect(str(raw_snap), timeout=30.0)
            try:
                src_conn.backup(dst_conn)
                dst_conn.commit()
            finally:
                dst_conn.close()
        finally:
            src_conn.close()

        # 2. Validate snapshot integrity BEFORE compression or publication
        integrity_ok, integrity_msg = _verify_sqlite_integrity(raw_snap)
        if not integrity_ok:
            return {
                "ok": False,
                "skipped": False,
                "reason": f"Recovery snapshot failed PRAGMA integrity_check: {integrity_msg}",
                "snapshot_path": "",
            }

        # 3. Compute raw content fingerprint to prevent duplicate snapshots
        content_sha256 = _sha256_file(raw_snap)
        raw_bytes = raw_snap.stat().st_size
        manifest = _load_manifest(out_dir)

        for existing in manifest.get("snapshots", []):
            ex_path = Path(existing.get("path", ""))
            if existing.get("content_sha256") == content_sha256 and ex_path.is_file():
                manifest["last_known_good"] = existing["path"]
                _save_manifest(out_dir, manifest)
                return {
                    "ok": True,
                    "deduplicated": True,
                    "snapshot_path": str(ex_path),
                    "content_sha256": content_sha256,
                    "raw_bytes": raw_bytes,
                    "stored_bytes": ex_path.stat().st_size,
                    "integrity": "ok",
                    "recovery_dir": str(out_dir),
                    "retained_count": len(manifest.get("snapshots", [])),
                }

        # 4. Atomically write compressed (or raw) snapshot
        ts_tag = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe_reason = "".join(c if c.isalnum() or c in ("-", "_") else "_" for c in reason)[:32]
        ext = ".sqlite.gz" if compress else ".sqlite"
        final_name = f"{src_path.stem}_{safe_reason}_{ts_tag}_{content_sha256[:10]}{ext}"
        final_path = out_dir / final_name
        tmp_final = out_dir / f".tmp_{os.getpid()}_{final_name}"

        if compress:
            with open(raw_snap, "rb") as f_in, gzip.open(tmp_final, "wb", compresslevel=6) as f_out:
                shutil.copyfileobj(f_in, f_out, length=1024 * 1024)
        else:
            shutil.copy2(raw_snap, tmp_final)

        with open(tmp_final, "rb+") as fh:
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp_final, final_path)

        stored_bytes = final_path.stat().st_size
        entry = {
            "path": str(final_path),
            "source_db": str(src_path),
            "reason": reason,
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "content_sha256": content_sha256,
            "compressed": bool(compress),
            "raw_bytes": raw_bytes,
            "stored_bytes": stored_bytes,
            "integrity": "ok",
        }
        snapshots: List[Dict[str, Any]] = [
            s for s in manifest.get("snapshots", []) if Path(s.get("path", "")).is_file()
        ]
        snapshots.append(entry)

        # 5. Configurable retention while always preserving the last known-good snapshot
        keep = max(1, int(retention_count))
        pruned = 0
        while len(snapshots) > keep:
            oldest = snapshots.pop(0)
            old_p = Path(oldest.get("path", ""))
            if str(old_p) == str(final_path):
                snapshots.insert(0, oldest)
                break
            try:
                if old_p.is_file():
                    old_p.unlink()
                    pruned += 1
            except OSError:
                break

        manifest["snapshots"] = snapshots
        manifest["last_known_good"] = str(final_path)
        _save_manifest(out_dir, manifest)

        return {
            "ok": True,
            "deduplicated": False,
            "snapshot_path": str(final_path),
            "content_sha256": content_sha256,
            "raw_bytes": raw_bytes,
            "stored_bytes": stored_bytes,
            "compression_ratio": round(stored_bytes / max(1, raw_bytes), 4),
            "integrity": "ok",
            "recovery_dir": str(out_dir),
            "retained_count": len(snapshots),
            "pruned_count": pruned,
        }
    except Exception as exc:
        return {
            "ok": False,
            "skipped": False,
            "reason": f"{type(exc).__name__}: {exc}",
            "snapshot_path": "",
        }
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def verify_recovery_snapshot(snapshot_path: str, expected_sha256: Optional[str] = None) -> Dict[str, Any]:
    """Decompresses (if needed) to a temporary file and validates SHA-256 + PRAGMA integrity_check."""
    snap = Path(snapshot_path).resolve()
    if not snap.is_file():
        return {"ok": False, "reason": f"Snapshot not found: {snap}"}

    tmp_dir = Path(tempfile.mkdtemp(prefix="redbus_verify_snap_"))
    try:
        if snap.suffix == ".gz":
            raw_db = tmp_dir / "extracted.sqlite"
            with gzip.open(snap, "rb") as f_in, open(raw_db, "wb") as f_out:
                shutil.copyfileobj(f_in, f_out, length=1024 * 1024)
        else:
            raw_db = snap

        actual_sha = _sha256_file(raw_db)
        if expected_sha256 and actual_sha != expected_sha256:
            return {
                "ok": False,
                "reason": f"SHA-256 mismatch: expected {expected_sha256}, actual {actual_sha}",
                "content_sha256": actual_sha,
            }

        ok, msg = _verify_sqlite_integrity(raw_db)
        return {
            "ok": ok,
            "integrity": msg,
            "content_sha256": actual_sha,
            "snapshot_path": str(snap),
        }
    except Exception as exc:
        return {"ok": False, "reason": f"{type(exc).__name__}: {exc}"}
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def restore_recovery_snapshot(snapshot_path: str, target_db_path: str) -> Dict[str, Any]:
    """
    Validates a recovery snapshot and atomically restores it to target_db_path.
    Never overwrites target_db_path unless integrity verification succeeds.
    """
    snap = Path(snapshot_path).resolve()
    target = Path(target_db_path).resolve()
    if not snap.is_file():
        return {"ok": False, "reason": f"Snapshot not found: {snap}"}

    target.parent.mkdir(parents=True, exist_ok=True)
    tmp_target = target.parent / f".restore_{os.getpid()}_{target.name}"
    try:
        if snap.suffix == ".gz":
            with gzip.open(snap, "rb") as f_in, open(tmp_target, "wb") as f_out:
                shutil.copyfileobj(f_in, f_out, length=1024 * 1024)
        else:
            shutil.copy2(snap, tmp_target)

        ok, msg = _verify_sqlite_integrity(tmp_target)
        if not ok:
            tmp_target.unlink(missing_ok=True)
            return {"ok": False, "reason": f"Restored candidate failed integrity_check: {msg}"}

        with open(tmp_target, "rb+") as fh:
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp_target, target)
        # Clean up stale WAL/SHM sidecars from previous corrupted file if present
        for sidecar in (Path(f"{target}-wal"), Path(f"{target}-shm")):
            try:
                if sidecar.exists():
                    sidecar.unlink()
            except OSError:
                pass
        return {"ok": True, "restored_path": str(target), "integrity": "ok"}
    except Exception as exc:
        try:
            if tmp_target.exists():
                tmp_target.unlink()
        except OSError:
            pass
        return {"ok": False, "reason": f"{type(exc).__name__}: {exc}"}


def create_recovery_snapshot_async(
    source_db_path: str,
    reason: str = "maintenance",
    recovery_dir: Optional[str] = None,
    retention_count: int = DEFAULT_RETENTION_COUNT,
    compress: bool = True,
) -> threading.Thread:
    """Launches snapshot creation in a non-blocking background daemon thread."""
    t = threading.Thread(
        target=create_recovery_snapshot,
        kwargs={
            "source_db_path": source_db_path,
            "reason": reason,
            "recovery_dir": recovery_dir,
            "retention_count": retention_count,
            "compress": compress,
        },
        daemon=True,
    )
    t.start()
    return t


def list_recovery_snapshots(recovery_dir: Optional[str] = None) -> Dict[str, Any]:
    out_dir = Path(recovery_dir).expanduser().resolve() if recovery_dir else get_default_recovery_dir()
    manifest = _load_manifest(out_dir)
    valid = [s for s in manifest.get("snapshots", []) if Path(s.get("path", "")).is_file()]
    return {
        "recovery_dir": str(out_dir),
        "last_known_good": manifest.get("last_known_good"),
        "snapshots": valid,
    }
