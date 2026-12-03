"""
Isolated Concurrent Worker Pool for RedBus Automation.

Spawns N bounded worker instances, each owning its own private crawler/browser/page
instance (NEVER sharing mutable page/route/session state across concurrent tasks).
Supports graceful stop_event cancellation and clean async teardown.
"""

import asyncio
from typing import Any, Awaitable, Callable, Generic, List, Optional, TypeVar

TItem = TypeVar("TItem")
TWorker = TypeVar("TWorker")
TResult = TypeVar("TResult")


class IsolatedWorkerPool(Generic[TItem, TWorker, TResult]):
    """Bounded async worker pool with strict per-worker state isolation."""

    def __init__(
        self,
        worker_factory: Callable[[int], TWorker],
        worker_start: Callable[[TWorker], Awaitable[None]],
        worker_close: Callable[[TWorker], Awaitable[None]],
        max_workers: int = 3,
        stop_event: Optional[Any] = None,
    ):
        self.worker_factory = worker_factory
        self.worker_start = worker_start
        self.worker_close = worker_close
        self.max_workers = max(1, int(max_workers))
        self.stop_event = stop_event

    async def run(
        self,
        items: List[TItem],
        handler: Callable[[TWorker, TItem, int], Awaitable[TResult]],
    ) -> List[TResult]:
        """Processes items across up to max_workers isolated workers."""
        if not items:
            return []

        worker_count = min(self.max_workers, len(items))
        queue: asyncio.Queue = asyncio.Queue()
        for item in items:
            queue.put_nowait(item)

        results: List[TResult] = []
        results_lock = asyncio.Lock()

        async def _worker_loop(worker_id: int) -> None:
            worker = self.worker_factory(worker_id)
            started = False
            try:
                await self.worker_start(worker)
                started = True
                while True:
                    if self.stop_event and self.stop_event.is_set():
                        break
                    try:
                        item = queue.get_nowait()
                    except asyncio.QueueEmpty:
                        break
                    try:
                        res = await handler(worker, item, worker_id)
                        async with results_lock:
                            results.append(res)
                    finally:
                        queue.task_done()
            finally:
                if started:
                    try:
                        await self.worker_close(worker)
                    except Exception:
                        pass

        tasks = [asyncio.create_task(_worker_loop(wid)) for wid in range(worker_count)]
        await asyncio.gather(*tasks)
        return results
