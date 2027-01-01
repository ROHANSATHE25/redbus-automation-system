"""
Explicit Run Manifest for RedBus Automation.

Tracks exact source file paths, SHA-256 hashes, date ranges, execution mode
(cold_live vs warm_resume), and atomic commit status for Task 1, Task 2, and Task 3.

Prevents silent fallback to stale/older Desktop or backup workbooks when a verified
current-run workbook is available.
"""

import hashlib
import json
import os
import time
from datetime import datetime
from typing import Any, Dict, List, Optional


def compute_file_sha256(file_path: str) -> Optional[str]:
    if not file_path or not os.path.isfile(file_path):
        return None
    h = hashlib.sha256()
    with open(file_path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


class RunManifest:
    """Explicit atomic JSON run manifest tracking stage artifacts and provenance."""

    def __init__(self, manifest_path: str, run_id: Optional[str] = None, mode: str = "cold_live"):
        self.manifest_path = os.path.abspath(manifest_path)
        self.run_id = run_id or f"run_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{os.getpid()}"
        self.data: Dict[str, Any] = {
            "run_id": self.run_id,
            "mode": mode,
            "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "stages": {},
        }

    def set_mode(self, mode: str) -> None:
        self.data["mode"] = mode
        self.save()

    def set_resolved_dates(self, resolved_dates: Dict[str, Any]) -> None:
        """Persists resolved run dates in execution metadata so resumed runs keep original dates."""
        self.data["resolved_dates"] = dict(resolved_dates)
        self.data["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.save()

    def record_stage(
        self,
        stage: str,
        output_path: str,
        date_range: str,
        commit_status: str,
        source_inputs: Optional[List[str]] = None,
        extra: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """Records a stage's output workbook path, SHA-256 hash, date range, inputs, and commit status."""
        abs_out = os.path.abspath(output_path) if output_path else ""
        out_hash = compute_file_sha256(abs_out) if abs_out else None
        out_size = os.path.getsize(abs_out) if (abs_out and os.path.isfile(abs_out)) else 0

        input_records = []
        for src in (source_inputs or []):
            abs_src = os.path.abspath(src)
            input_records.append({
                "path": abs_src,
                "sha256": compute_file_sha256(abs_src),
                "exists": os.path.isfile(abs_src),
            })

        entry = {
            "output_path": abs_out,
            "sha256": out_hash,
            "file_size": out_size,
            "date_range": date_range,
            "commit_status": commit_status,
            "source_inputs": input_records,
            "recorded_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        if extra:
            entry["meta"] = extra

        self.data["stages"][stage] = entry
        self.data["updated_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.save()
        return entry

    def save(self) -> str:
        os.makedirs(os.path.dirname(self.manifest_path), exist_ok=True)
        tmp = f"{self.manifest_path}.tmp_{os.getpid()}_{time.time_ns()}"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(self.data, f, indent=2, default=str)
        os.replace(tmp, self.manifest_path)
        return self.manifest_path

    @classmethod
    def load(cls, manifest_path: str) -> Optional[Dict[str, Any]]:
        if not os.path.isfile(manifest_path):
            return None
        with open(manifest_path, "r", encoding="utf-8") as f:
            return json.load(f)

    @classmethod
    def resolve_verified_workbook(cls, manifest_path: str, stage: str) -> Optional[str]:
        """
        Returns the committed workbook path for `stage` ONLY if the manifest marks it
        COMMITTED, the file exists on disk, and its current SHA-256 matches the manifest.
        """
        data = cls.load(manifest_path)
        if not data:
            return None
        st = (data.get("stages") or {}).get(stage)
        if not st or st.get("commit_status") != "COMMITTED":
            return None
        path = st.get("output_path")
        expected_hash = st.get("sha256")
        if not path or not os.path.isfile(path) or not expected_hash:
            return None
        actual_hash = compute_file_sha256(path)
        if actual_hash != expected_hash:
            return None
        return path
