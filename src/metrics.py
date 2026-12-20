"""Lightweight in-process counters exposed to the UI and monitoring."""

from __future__ import annotations

import threading
import time
from collections import Counter
from typing import Any


class Metrics:
    def __init__(self) -> None:
        self._counters: Counter[str] = Counter()
        self._lock = threading.Lock()
        self._started = time.monotonic()

    def record(self, name: str, value: int = 1) -> None:
        with self._lock:
            self._counters[name] += value

    def snapshot(self) -> dict[str, Any]:
        with self._lock:
            counters = dict(sorted(self._counters.items()))
        return {
            "uptime_seconds": round(time.monotonic() - self._started, 1),
            "counters": counters,
        }


metrics = Metrics()
