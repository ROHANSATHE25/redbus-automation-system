"""
Phase 13 — True Pre-Publication Quality Gate & Atomic Workbook Publisher.

Ensures:
1. Candidate workbook is saved to a temporary staging location first.
2. Candidate is reopened from disk and audited BEFORE touching the final workbook.
3. If validation fails, candidate is rejected and the last verified workbook is preserved.
4. Locked Excel files / disk errors are handled cleanly without corrupting the final file.
5. Published workbooks are recorded in RedBusDataStore publication_manifests.
"""

from __future__ import annotations

import hashlib
import os
import uuid
from typing import Any, Callable, Dict, Optional

from validation_pipeline import audit_saved_workbook_formulas_and_integrity


def _sha256_file(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def stage_and_publish_workbook(
    save_candidate_fn: Callable[[str], None],
    final_path: str,
    run_date: Optional[Any] = None,
    extra_validator: Optional[Callable[[str], Dict[str, Any]]] = None,
    store: Optional[Any] = None,
    run_id: str = "",
    snapshot_id: str = "",
) -> Dict[str, Any]:
    """
    Executes the full Pre-Publication Quality Gate:
    1. Save candidate to staging file in target directory.
    2. Run independent saved-workbook audit (and optional extra_validator) on staging file.
    3. Reject candidate and preserve existing final_path on any failure.
    4. Atomically publish via os.replace() ONLY after all quality gates pass.
    """
    final_abs = os.path.abspath(final_path)
    parent_dir = os.path.dirname(final_abs)
    os.makedirs(parent_dir, exist_ok=True)
    staging_path = os.path.join(parent_dir, f".staging_{uuid.uuid4().hex[:10]}_{os.path.basename(final_abs)}")

    try:
        save_candidate_fn(staging_path)
    except Exception as exc:
        _safe_remove(staging_path)
        return {
            "published": False,
            "status": "STAGING_SAVE_FAILED",
            "error": str(exc),
            "final_path": final_abs,
            "audit": None,
        }

    try:
        audit = audit_saved_workbook_formulas_and_integrity(staging_path, run_date=run_date)
    except Exception as exc:
        _safe_remove(staging_path)
        return {
            "published": False,
            "status": "AUDIT_EXECUTION_FAILED",
            "error": str(exc),
            "final_path": final_abs,
            "audit": None,
        }

    extra_res: Optional[Dict[str, Any]] = None
    if extra_validator is not None:
        try:
            extra_res = extra_validator(staging_path)
        except Exception as exc:
            _safe_remove(staging_path)
            return {
                "published": False,
                "status": "EXTRA_VALIDATOR_FAILED",
                "error": str(exc),
                "final_path": final_abs,
                "audit": audit,
            }

    extra_ok = True if extra_res is None else bool(extra_res.get("passed", False))
    if not audit.get("passed", False) or not extra_ok:
        _safe_remove(staging_path)
        return {
            "published": False,
            "status": "VALIDATION_FAILED",
            "error": "Candidate workbook failed pre-publication quality gate; previous verified workbook preserved.",
            "final_path": final_abs,
            "audit": audit,
            "extra_validation": extra_res,
        }

    file_hash = _sha256_file(staging_path)
    try:
        os.replace(staging_path, final_abs)
    except PermissionError as exc:
        _safe_remove(staging_path)
        return {
            "published": False,
            "status": "TARGET_FILE_LOCKED",
            "error": f"Cannot publish because target workbook is locked by another process: {exc}",
            "final_path": final_abs,
            "audit": audit,
        }
    except OSError as exc:
        _safe_remove(staging_path)
        return {
            "published": False,
            "status": "PUBLICATION_IO_ERROR",
            "error": str(exc),
            "final_path": final_abs,
            "audit": audit,
        }

    manifest_recorded = True
    manifest_error = ""
    if store is not None and hasattr(store, "record_publication_manifest"):
        try:
            store.record_publication_manifest(
                manifest_id=f"PUB_{uuid.uuid4().hex[:12]}",
                run_id=run_id or "UNKNOWN_RUN",
                snapshot_id=snapshot_id or "UNKNOWN_SNAP",
                output_path=final_abs,
                sha256=file_hash,
                validation_status="PUBLISHED_VERIFIED",
                details={"audit_status": audit.get("status"), "total_bus_rows": audit.get("total_bus_rows")},
            )
        except Exception as exc:
            manifest_recorded = False
            manifest_error = str(exc)
            print(f"[PublicationGate ERROR] Failed to record publication manifest for {final_abs}: {exc}")

    return {
        "published": True,
        "status": "PUBLISHED" if manifest_recorded else "PUBLISHED_MANIFEST_PENDING",
        "sha256": file_hash,
        "final_path": final_abs,
        "manifest_recorded": manifest_recorded,
        "manifest_error": manifest_error,
        "audit": audit,
        "extra_validation": extra_res,
    }


def _safe_remove(path: str) -> None:
    try:
        if path and os.path.exists(path):
            os.remove(path)
    except OSError:
        pass
