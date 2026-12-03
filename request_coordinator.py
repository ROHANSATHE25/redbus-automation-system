"""
Global Provider-Aware Request Coordinator for RedBus Automation.

Provides:
- Global shared concurrency semaphore across isolated workers
- Token-bucket rate pacing (respects provider limits; no evasion)
- Retry-After handling and exponential backoff with jitter
- Adaptive cooldown on HTTP 429 / 5xx / 403 / timeout bursts
- Bounded circuit breaker with automatic half-open recovery
"""

import asyncio
import random
import time
from typing import Optional

from performance_profiler import PerformanceProfiler


class RequestCoordinator:
    """Global async concurrency, rate-limit, and circuit-breaker coordinator."""

    def __init__(
        self,
        max_concurrent_requests: int = 4,
        max_requests_per_sec: float = 6.0,
        circuit_failure_threshold: int = 8,
        circuit_cooldown_sec: float = 15.0,
        profiler: Optional[PerformanceProfiler] = None,
    ):
        self.max_concurrent_requests = max(1, int(max_concurrent_requests))
        self.max_requests_per_sec = max(0.5, float(max_requests_per_sec))
        self.circuit_failure_threshold = max(3, int(circuit_failure_threshold))
        self.circuit_cooldown_sec = max(0.01, float(circuit_cooldown_sec))
        self.profiler = profiler

        self._semaphore = asyncio.Semaphore(self.max_concurrent_requests)
        self._pace_lock = asyncio.Lock()
        self._last_request_ts: float = 0.0
        self._extra_delay_sec: float = 0.0
        self._consecutive_failures: int = 0
        self._consecutive_successes: int = 0
        self._circuit_open_until: float = 0.0

    async def acquire(self) -> None:
        """Waits for circuit breaker, token-bucket pacing, and concurrency slot."""
        # 1. Respect circuit breaker cooldown if open
        now = time.monotonic()
        if now < self._circuit_open_until:
            wait_cb = self._circuit_open_until - now
            if self.profiler:
                self.profiler.increment("circuit_breaker_waits")
                self.profiler.record_duration("coordinator_wait_sec", wait_cb)
            await asyncio.sleep(wait_cb)

        # 2. Acquire global concurrency slot
        await self._semaphore.acquire()

        # 3. Pace request dispatch via minimum interval + adaptive delay
        try:
            async with self._pace_lock:
                min_interval = (1.0 / self.max_requests_per_sec) + self._extra_delay_sec
                now2 = time.monotonic()
                wait_sec = (self._last_request_ts + min_interval) - now2
                if wait_sec > 0:
                    if self.profiler:
                        self.profiler.record_duration("coordinator_wait_sec", wait_sec)
                    await asyncio.sleep(wait_sec)
                self._last_request_ts = time.monotonic()
        except BaseException:
            self._semaphore.release()
            raise

    def release(self) -> None:
        self._semaphore.release()

    def record_success(self) -> None:
        self._consecutive_failures = 0
        self._consecutive_successes += 1
        if self.profiler:
            self.profiler.increment("provider_requests_ok")
        # Gradually decay adaptive penalty after sustained clean responses
        if self._consecutive_successes >= 6 and self._extra_delay_sec > 0:
            self._extra_delay_sec = max(0.0, self._extra_delay_sec * 0.5 - 0.05)
            self._consecutive_successes = 0

    def record_rate_limit(self, status_code: int = 429, retry_after_sec: Optional[float] = None) -> float:
        """Records HTTP 429/403/5xx pressure and returns recommended backoff seconds."""
        self._consecutive_successes = 0
        self._consecutive_failures += 1
        if self.profiler:
            if status_code == 429:
                self.profiler.increment("http_429")
            elif status_code == 403:
                self.profiler.increment("http_403")
            elif status_code >= 500:
                self.profiler.increment("http_5xx")
            else:
                self.profiler.increment("provider_errors")

        # Adaptive pacing increase (capped at 2.5s)
        self._extra_delay_sec = min(2.5, self._extra_delay_sec + 0.35)

        if self._consecutive_failures >= self.circuit_failure_threshold:
            self._circuit_open_until = max(
                self._circuit_open_until, time.monotonic() + self.circuit_cooldown_sec
            )
            if self.profiler:
                self.profiler.increment("circuit_breaker_trips")

        if retry_after_sec is not None and retry_after_sec > 0:
            backoff = min(30.0, float(retry_after_sec))
        else:
            base = min(16.0, 0.8 * (2 ** min(self._consecutive_failures, 4)))
            backoff = base + random.uniform(0.1, 0.5)
        return backoff

    def compute_retry_backoff(self, attempt: int, base_sec: float = 0.6, max_sec: float = 12.0) -> float:
        """Exponential backoff with bounded jitter."""
        delay = min(max_sec, base_sec * (2 ** max(0, attempt)))
        return delay + random.uniform(0.05, 0.35)

    def stats(self) -> dict:
        return {
            "max_concurrent_requests": self.max_concurrent_requests,
            "max_requests_per_sec": self.max_requests_per_sec,
            "extra_delay_sec": round(self._extra_delay_sec, 3),
            "consecutive_failures": self._consecutive_failures,
            "circuit_open": time.monotonic() < self._circuit_open_until,
        }
