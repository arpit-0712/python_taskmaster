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


def test_progress_sse_stream() -> None:
    client = TestClient(api.app)
    api.progress_hub.publish("sse-test", 1.0, "Report complete")
    response = client.get("/api/progress/sse-test")
    assert response.status_code == 200
    assert "text/event-stream" in response.headers["content-type"]
    assert "Report complete" in response.text
    api.progress_hub.unsubscribe("sse-test")
