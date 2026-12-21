"""Tests for real progress events and the SSE endpoint."""

from __future__ import annotations

from fastapi.testclient import TestClient

from src import api
from src.progress import ProgressHub


def test_hub_publishes_and_unsubscribes() -> None:
    hub = ProgressHub()
    subscriber = hub.subscribe("run-1")
    hub.listener("run-1").on_progress(0.42, "Parsing rows...")
    event = subscriber.get_nowait()
    assert event["percent"] == 42
    assert event["message"] == "Parsing rows..."
    hub.unsubscribe("run-1")
    hub.publish("run-1", 1.0, "ignored")
    assert subscriber.empty()


def test_hub_supports_multiple_subscribers() -> None:
    hub = ProgressHub()
    first = hub.subscribe("multi")
    second = hub.subscribe("multi")
    hub.listener("multi").on_progress(0.5, "half")
    assert first.get_nowait()["percent"] == 50
    assert second.get_nowait()["percent"] == 50
    hub.unsubscribe("multi", first)
    hub.listener("multi").on_progress(1.0, "done")
    assert first.empty()
    assert second.get_nowait()["percent"] == 100
    hub.unsubscribe("multi")


def test_progress_sse_stream() -> None:
    client = TestClient(api.app)
    api.progress_hub.publish("sse-test", 1.0, "Report complete")
    response = client.get("/api/progress/sse-test")
    assert response.status_code == 200
    assert "text/event-stream" in response.headers["content-type"]
    assert "Report complete" in response.text
    api.progress_hub.unsubscribe("sse-test")
