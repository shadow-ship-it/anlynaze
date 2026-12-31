from __future__ import annotations

import time
from contextlib import contextmanager
from typing import Dict, Iterator, List


class StageTimer:
    """Accumulate wall-clock seconds per pipeline stage.

    A stage opened inside another one (e.g. ``table_detect`` inside ``post``)
    is subtracted from its parent, so every reported figure is exclusive time
    and the stages add up to the measured wall clock.
    """

    def __init__(self) -> None:
        self._seconds: Dict[str, float] = {}
        self._child_seconds: Dict[str, float] = {}
        self._counts: Dict[str, int] = {}
        self._stack: List[str] = []

    @contextmanager
    def stage(self, name: str) -> Iterator[None]:
        started = time.perf_counter()
        self._stack.append(name)
        try:
            yield
        finally:
            self._stack.pop()
            elapsed = time.perf_counter() - started
            self._seconds[name] = self._seconds.get(name, 0.0) + elapsed
            self._counts[name] = self._counts.get(name, 0) + 1
            if self._stack:
                parent = self._stack[-1]
                self._child_seconds[parent] = (
                    self._child_seconds.get(parent, 0.0) + elapsed
                )

    def snapshot(self) -> dict:
        exclusive = {
            name: max(0.0, value - self._child_seconds.get(name, 0.0))
            for name, value in self._seconds.items()
        }
        total = sum(exclusive.values())
        stages = [
            {
                "stage": name,
                "seconds": round(value, 3),
                "share": round(value / total, 4) if total > 0 else 0.0,
                "count": self._counts[name],
            }
            for name, value in sorted(
                exclusive.items(), key=lambda item: -item[1]
            )
        ]
        return {"total_seconds": round(total, 3), "stages": stages}
