"""Progress listener and in-process hub for live job updates.

Java's ``ProgressListener`` / ``LoadingOverlay`` reports real 0-1 progress while
importing, building and exporting. This module provides the equivalent: services
publish stage updates, the web API streams them over Server-Sent Events.
"""

from __future__ import annotations

import queue
import threading
from typing import Protocol


class ProgressListener(Protocol):
    def on_progress(self, fraction: float, message: str) -> None: ...


class NoopProgress:
    def on_progress(self, fraction: float, message: str) -> None:
        return None


class HubListener:
    """Adapter that publishes progress events for one run ID."""

    def __init__(self, hub: ProgressHub, run_id: str) -> None:
        self.hub = hub
        self.run_id = run_id

    def on_progress(self, fraction: float, message: str) -> None:
        self.hub.publish(self.run_id, fraction, message)


class ProgressHub:
    """Thread-safe fan-out of progress events keyed by run ID."""

    def __init__(self) -> None:
        self._subscribers: dict[str, list[queue.Queue[dict[str, object]]]] = {}
        self._latest: dict[str, dict[str, object]] = {}
        self._lock = threading.Lock()

    def listener(self, run_id: str) -> ProgressListener:
        return HubListener(self, run_id)

    def subscribe(self, run_id: str) -> queue.Queue[dict[str, object]]:
        with self._lock:
            subscriber: queue.Queue[dict[str, object]] = queue.Queue()
            last_event = self._latest.get(run_id)
            if last_event is not None:
                subscriber.put(last_event)
            self._subscribers.setdefault(run_id, []).append(subscriber)
            return subscriber

    def unsubscribe(
        self, run_id: str, subscriber: queue.Queue[dict[str, object]] | None = None
    ) -> None:
        with self._lock:
            if subscriber is None:
                self._subscribers.pop(run_id, None)
                return
            subscribers = self._subscribers.get(run_id, [])
            if subscriber in subscribers:
                subscribers.remove(subscriber)
            if not subscribers:
                self._subscribers.pop(run_id, None)

    def publish(self, run_id: str, fraction: float, message: str) -> None:
        event: dict[str, object] = {
            "run_id": run_id,
            "fraction": round(max(0.0, min(1.0, fraction)), 4),
            "percent": int(max(0, min(100, fraction * 100))),
            "message": message,
        }
        with self._lock:
            # Refresh insertion order so active runs are never FIFO-evicted.
            self._latest.pop(run_id, None)
            if len(self._latest) >= 128:
                self._latest.pop(next(iter(self._latest)))
            self._latest[run_id] = event
            subscribers = list(self._subscribers.get(run_id, []))
        for subscriber in subscribers:
            subscriber.put(event)
