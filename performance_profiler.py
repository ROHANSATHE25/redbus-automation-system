"""
Low-overhead Structured Performance Profiler for RedBus Automation.

Tracks wall-clock elapsed time, per-stage latencies (p50, p95, p99), throughput,
network/retry/rate-limit counters, SQLite commit time, Excel load/write/save time,
and distinguishes cold-start vs warm-resume / live vs cached runs.
"""

import json
import math
import os
import threading
import time
from collections import defaultdict
from contextlib import contextmanager
from datetime import datetime
from typing import Any, Dict, List, Optional


def _percentile(sorted_vals: List[float], pct: float) -> float:
    if not sorted_vals:
        return 0.0
    if len(sorted_vals) == 1:
        return sorted_vals[0]
    k = (len(sorted_vals) - 1) * (pct / 100.0)
    f = math.floor(k)
    c = math.ceil(k)
    if f == c:
        return sorted_vals[int(k)]
    return sorted_vals[f] * (c - k) + sorted_vals[c] * (k - f)


class PerformanceProfiler:
    """Thread-safe structured profiler for Task 1, Task 2, Task 3, and combined pipeline runs."""

    def __init__(self, run_label: str = "pipeline", mode: str = "cold_live"):
        self.run_label = run_label
        self.mode = mode  # e.g., "cold_live", "warm_resume", "offline_benchmark"
        self._lock = threading.Lock()
        self.started_at = time.perf_counter()
        self.started_wall = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.ended_at: Optional[float] = None
        self._timings: Dict[str, List[float]] = defaultdict(list)
        self._counters: Dict[str, int] = defaultdict(int)
        self._metadata: Dict[str, Any] = {}

    def set_meta(self, key: str, value: Any) -> None:
        with self._lock:
            self._metadata[key] = value

    def record_duration(self, metric: str, seconds: float) -> None:
        if seconds < 0:
            seconds = 0.0
        with self._lock:
            self._timings[metric].append(float(seconds))

    def increment(self, counter: str, amount: int = 1) -> None:
        with self._lock:
            self._counters[counter] += int(amount)

    @contextmanager
    def measure(self, metric: str):
        t0 = time.perf_counter()
        try:
            yield
        finally:
            self.record_duration(metric, time.perf_counter() - t0)

    def finish(self) -> float:
        with self._lock:
            self.ended_at = time.perf_counter()
            return self.ended_at - self.started_at

    def elapsed_sec(self) -> float:
        end = self.ended_at if self.ended_at is not None else time.perf_counter()
        return max(0.0, end - self.started_at)

    def summary(self) -> Dict[str, Any]:
        with self._lock:
            total_elapsed = self.elapsed_sec()
            stages: Dict[str, Dict[str, Any]] = {}
            for name, vals in sorted(self._timings.items()):
                s = sorted(vals)
                cnt = len(s)
                tot = sum(s)
                stages[name] = {
                    "count": cnt,
                    "total_sec": round(tot, 4),
                    "mean_sec": round(tot / cnt, 4) if cnt else 0.0,
                    "min_sec": round(s[0], 4) if cnt else 0.0,
                    "p50_sec": round(_percentile(s, 50), 4),
                    "p95_sec": round(_percentile(s, 95), 4),
                    "p99_sec": round(_percentile(s, 99), 4),
                    "max_sec": round(s[-1], 4) if cnt else 0.0,
                }
            return {
                "run_label": self.run_label,
                "mode": self.mode,
                "started_wall": self.started_wall,
                "finished_wall": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "total_elapsed_sec": round(total_elapsed, 4),
                "metadata": dict(self._metadata),
                "counters": dict(sorted(self._counters.items())),
                "stages": stages,
            }

    def save_report(self, path: str) -> str:
        os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
        report = self.summary()
        tmp = f"{path}.tmp_{os.getpid()}_{time.time_ns()}"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(report, f, indent=2, default=str)
        os.replace(tmp, path)
        return path
