"""HTTP-level tests for the React UI backend."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path

import pytest
import yaml
from fastapi.testclient import TestClient

from src import api
from src.settings_service import Settings


@pytest.fixture
def client() -> TestClient:
    return TestClient(api.app)


@pytest.fixture
def upload(make_workbook: Callable[..., Path]) -> tuple[str, bytes]:
    path = make_workbook(
        [
            ("Ada", "T1", "S12", "Done", None, None, None, "2026-06-01: 4h", 8, 3, None),
            ("Grace", "T2", "S12", "In-progress", None, None, None, "", 4, 2, 4),
        ],
        name="api.xlsx",
    )
    return path.name, path.read_bytes()


def _files(upload: tuple[str, bytes]) -> dict[str, tuple[str, bytes, str]]:
    name, content = upload
    return {
        "file": (
            name, content,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    }


def test_metrics(client: TestClient) -> None:
    response = client.get("/api/metrics")
    assert response.status_code == 200
    payload = response.json()
    assert "counters" in payload
    assert payload["counters"].get("api_requests", 0) >= 1


def test_health_and_config(client: TestClient) -> None:
    health = client.get("/api/health")
    assert health.status_code == 200
    assert health.json()["status"] == "ok"

    config = client.get("/api/config")
    assert config.status_code == 200
    assert "quality" in config.json()["config"]


def test_validate_endpoint(client: TestClient, upload: tuple[str, bytes]) -> None:
    response = client.post("/api/reports/validate", files=_files(upload), data={"sprint": "S12"})
    assert response.status_code == 200
    payload = response.json()
    assert payload["status"] == "valid"
    assert payload["totals"]["tasks"] == 2
    assert "issues" in payload["data_quality"]


def test_generate_and_download(client: TestClient, upload: tuple[str, bytes]) -> None:
    response = client.post("/api/reports", files=_files(upload))
    assert response.status_code == 200
    payload = response.json()
    assert payload["status"] == "generated"
    assert payload["download_url"].startswith("/api/reports/")
    assert len(payload["tasks"]) == 2

    report_id = payload["report_id"]
    job = client.get(f"/api/jobs/{report_id}")
    assert job.status_code == 200
    assert job.json()["status"] == "complete"
    task_rows = client.get(f"/api/reports/{report_id}/tasks")
    assert task_rows.status_code == 200
    assert len(task_rows.json()) == 2
    manifest = client.get(f"/api/reports/{report_id}")
    assert manifest.status_code == 200
    assert manifest.json()["report_id"] == report_id

    deck = client.get(f"/api/reports/{report_id}/download")
    assert deck.status_code == 200
    assert deck.content[:2] == b"PK"  # .pptx is a zip archive

    listing = client.get("/api/reports")
    assert any(item["report_id"] == report_id for item in listing.json())


def test_quality_gate_rejects_generation(
    client: TestClient, upload: tuple[str, bytes], tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    config_path = tmp_path / "strict.yaml"
    config_path.write_text(
        yaml.safe_dump({
            "input": {"excel_path": "dummy.xlsx"},
            "output": {"pptx_path": "deck.pptx"},
            "quality": {"max_warning_issues": 0},
        }),
        encoding="utf-8",
    )
    monkeypatch.setattr(api, "BASE_CONFIG", config_path)

    preview = client.post("/api/reports/validate", files=_files(upload))
    assert preview.json()["status"] == "failed"

    blocked = client.post("/api/reports", files=_files(upload))
    assert blocked.status_code == 422
    assert blocked.json()["detail"] == "Data-quality gate failed"

    allowed = client.post(
        "/api/reports", files=_files(upload), data={"ignore_quality_gate": "true"}
    )
    assert allowed.status_code == 200
    assert allowed.json()["quality_gate"]["ignored"] is True


def test_rejects_non_xlsx_and_bad_ids(client: TestClient) -> None:
    bad_file = client.post(
        "/api/reports/validate",
        files={"file": ("notes.txt", b"hello", "text/plain")},
    )
    assert bad_file.status_code == 400
    assert client.get("/api/reports/../etc/passwd").status_code in {400, 404}


def test_settings_endpoints(
    client: TestClient, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    location = tmp_path / "config.json"
    monkeypatch.setattr(Settings, "default_location", staticmethod(lambda: location))

    current = client.get("/api/settings")
    assert current.status_code == 200
    assert current.json()["llmProvider"] == "ollama"
    assert current.json()["apiKey"] == ""

    updated = client.put("/api/settings", json={"llmProvider": "openai", "model": "gpt-4o"})
    assert updated.status_code == 200
    assert updated.json()["model"] == "gpt-4o"
    assert Settings.load(location).provider().value == "openai"


def test_invalid_run_id_rejected(client: TestClient, upload: tuple[str, bytes]) -> None:
    response = client.post(
        "/api/reports/validate", files=_files(upload), data={"run_id": "../escape"}
    )
    assert response.status_code == 400


def test_settings_payload_preserves_stored_key(
    client: TestClient, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    location = tmp_path / "config.json"
    monkeypatch.setattr(Settings, "default_location", staticmethod(lambda: location))
    Settings(llm_provider="openai", api_key="sk-saved").save(location)

    seen: dict[str, str] = {}

    def fake_test(self: Settings) -> tuple[bool, str]:
        seen["key"] = self.resolved_api_key()
        return True, "ok"

    monkeypatch.setattr(Settings, "test_connection", fake_test)
    response = client.post(
        "/api/settings/test",
        json={"llmProvider": "openai", "model": "gpt-4o", "apiKey": "********"},
    )
    assert response.status_code == 200
    assert seen["key"] == "sk-saved"


def test_config_for_applies_saved_settings(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    location = tmp_path / "config.json"
    monkeypatch.setattr(Settings, "default_location", staticmethod(lambda: location))
    Settings(llm_provider="openai", model="gpt-4o", api_key="sk-saved").save(location)
    config = api._config_for(location, tmp_path / "deck.pptx")
    assert config.llm.provider == "openai"
    assert config.llm.model == "gpt-4o"
    assert config.llm.api_key == "sk-saved"


def test_cleanup_workspace(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    reports = tmp_path / "reports"
    uploads = tmp_path / "uploads"
    reports.mkdir(); uploads.mkdir()
    monkeypatch.setattr(api, "REPORTS", reports)
    monkeypatch.setattr(api, "UPLOADS", uploads)
    for index in range(8):
        (reports / f"r{index}").mkdir()
    old = uploads / "old.xlsx"
    old.touch()
    import os
    import time
    old_time = time.time() - 10 * 86400
    os.utime(old, (old_time, old_time))

    removed = api.cleanup_workspace(max_reports=3)
    assert removed >= 5
    assert len(list(reports.iterdir())) == 3
    assert not old.exists()


def test_connection_endpoint(
    client: TestClient, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(Settings, "test_connection", lambda self: (True, "Connected"))
    response = client.post("/api/settings/test", json={"llmProvider": "ollama"})
    assert response.status_code == 200
    assert response.json() == {"ok": True, "message": "Connected"}


def test_summarize_endpoint(client: TestClient, upload: tuple[str, bytes]) -> None:
    response = client.post(
        "/api/summarize", files=_files(upload), data={"selected": "Ada"}
    )
    assert response.status_code == 200
    payload = response.json()
    assert set(payload["summaries"]) == {"Ada"}
    assert payload["summaries"]["Ada"]["executive_summary"]


def test_spa_is_served(client: TestClient) -> None:
    if not (api.DIST / "index.html").is_file():
        pytest.skip("UI not built")
    response = client.get("/")
    assert response.status_code == 200
    assert "Sprint Report Studio" in response.text
