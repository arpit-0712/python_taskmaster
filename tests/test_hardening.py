"""Regression tests for gap-closing fixes across API, CLI, config and logging."""

from __future__ import annotations

import importlib
import logging
import os
from collections.abc import Callable
from pathlib import Path

import pytest
import yaml
from fastapi.testclient import TestClient

from src import api, cli
from src.logging_config import setup_logging
from src.models import AppConfig, LoggingConfig
from src.settings_service import Settings


@pytest.fixture
def client() -> TestClient:
    return TestClient(api.app)


@pytest.fixture
def upload(make_workbook: Callable[..., Path]) -> tuple[str, bytes]:
    path = make_workbook(
        [("Ada", "T1", "S12", "Done", None, "03-04-2026", None, "03-04-2026: 4h", 4, 2, None)],
        name="gaps.xlsx",
    )
    return path.name, path.read_bytes()


def _files(upload: tuple[str, bytes], name: str | None = None) -> dict[str, tuple[str, bytes, str]]:
    filename, content = upload
    return {
        "file": (
            name or filename, content,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    }


def test_cors_restricts_origins(client: TestClient) -> None:
    response = client.options(
        "/api/health",
        headers={"Origin": "https://evil.example", "Access-Control-Request-Method": "GET"},
    )
    assert response.headers.get("access-control-allow-origin") != "https://evil.example"
    allowed = client.options(
        "/api/health",
        headers={"Origin": "http://localhost:5173", "Access-Control-Request-Method": "GET"},
    )
    assert allowed.headers.get("access-control-allow-origin") == "http://localhost:5173"


def test_api_token_auth(
    client: TestClient, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(api, "API_TOKEN", "secret-token")
    assert client.get("/api/health").status_code == 200
    assert client.get("/api/metrics").status_code == 401
    response = client.get("/api/metrics", headers={"X-API-Token": "secret-token"})
    assert response.status_code == 200
    assert client.options(
        "/api/metrics",
        headers={"Origin": "http://localhost:5173", "Access-Control-Request-Method": "GET"},
    ).status_code == 200


def test_corrupt_workbook_returns_400(client: TestClient) -> None:
    bad_xlsx = _files(("broken.xlsx", b"not a zip"), name="broken.xlsx")
    assert client.post("/api/reports/validate", files=bad_xlsx).status_code == 400
    bad_xls = ("broken.xls", b"not a workbook", "application/vnd.ms-excel")
    assert client.post("/api/reports/validate", files={"file": bad_xls}).status_code == 400


def test_upload_size_limit(client: TestClient, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(api, "MAX_UPLOAD_BYTES", 32)
    files = _files(("huge.xlsx", b"x" * 64), name="huge.xlsx")
    assert client.post("/api/reports/validate", files=files).status_code == 413


def test_day_first_override(client: TestClient, upload: tuple[str, bytes]) -> None:
    day_first = client.post(
        "/api/reports/validate", files=_files(upload), data={"day_first": "true"}
    ).json()
    month_first = client.post(
        "/api/reports/validate", files=_files(upload), data={"day_first": "false"}
    ).json()
    assert day_first["tasks"][0]["start_date"] == "2026-04-03"
    assert month_first["tasks"][0]["start_date"] == "2026-03-04"


def test_tasks_csv_endpoint(client: TestClient, upload: tuple[str, bytes]) -> None:
    generated = client.post("/api/reports", files=_files(upload)).json()
    report_id = generated["report_id"]
    response = client.get(f"/api/reports/{report_id}/tasks.csv")
    assert response.status_code == 200
    assert "text/csv" in response.headers["content-type"]
    assert "developer,task,sprint,status" in response.text
    assert "Ada,T1,S12,Done" in response.text


def test_failure_publishes_terminal_progress(
    client: TestClient, upload: tuple[str, bytes], monkeypatch: pytest.MonkeyPatch
) -> None:
    import src.report_service as report_service

    def broken(*_args: object, **_kwargs: object) -> None:
        raise RuntimeError("boom")

    monkeypatch.setattr(report_service, "validate", broken)
    tolerant = TestClient(api.app, raise_server_exceptions=False)
    response = tolerant.post(
        "/api/reports/validate", files=_files(upload), data={"run_id": "fail-run"}
    )
    assert response.status_code == 500
    stream = client.get("/api/progress/fail-run")
    assert '"fraction": 1.0' in stream.text or '"fraction": 1' in stream.text
    assert "Failed" in stream.text


def test_cleanup_skips_active_reports(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    reports = tmp_path / "reports"
    uploads = tmp_path / "uploads"
    reports.mkdir()
    uploads.mkdir()
    monkeypatch.setattr(api, "REPORTS", reports)
    monkeypatch.setattr(api, "UPLOADS", uploads)
    for index in range(4):
        (reports / f"r{index}").mkdir()
    api.mark_active("r0", True)
    try:
        assert api.cleanup_workspace(max_reports=2) == 2
        assert (reports / "r0").is_dir()
    finally:
        api.mark_active("r0", False)


def test_clear_api_key_and_bounds(
    client: TestClient, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    location = tmp_path / "config.json"
    monkeypatch.setattr(Settings, "default_location", staticmethod(lambda: location))
    Settings(api_key="sk-saved").save(location)
    assert Settings.load(location).api_key == "sk-saved"
    updated = client.put("/api/settings", json={"apiKey": "__CLEAR__"})
    assert updated.status_code == 200
    assert updated.json()["apiKey"] == ""
    assert Settings.load(location).api_key == ""
    assert client.put("/api/settings", json={"maxTokens": 0}).status_code == 400
    assert client.put("/api/settings", json={"requestTimeoutSeconds": 0}).status_code == 400


def test_profile_from_yaml_and_env(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    base = tmp_path / "config.yaml"
    data = yaml.safe_load((Path(__file__).resolve().parents[1] / "config.yaml").read_text())
    data["input"]["excel_path"] = "data/sprint_data.xlsx"
    data["runtime"]["profile"] = "ci"
    base.write_text(yaml.safe_dump(data), encoding="utf-8")
    overlay = tmp_path / "config.ci.yaml"
    overlay.write_text(yaml.safe_dump({"llm": {"enabled": False}}), encoding="utf-8")
    monkeypatch.delenv("SPRINT_RUNTIME__PROFILE", raising=False)
    assert AppConfig.from_yaml(base).llm.enabled is False
    data["runtime"]["profile"] = None
    base.write_text(yaml.safe_dump(data), encoding="utf-8")
    monkeypatch.setenv("SPRINT_RUNTIME__PROFILE", "ci")
    assert AppConfig.from_yaml(base).llm.enabled is False


def test_export_overrides_missing_default_input(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, make_workbook: Callable[..., Path]
) -> None:
    src = make_workbook(
        [("Ada", "T1", "S", "Done", None, None, None, "2026-06-01: 2h", 2, 2, None)],
        name="export.xlsx",
    )
    out = tmp_path / "out.pptx"
    monkeypatch.setattr(cli, "DEFAULT_CONFIG", tmp_path / "missing.yaml")
    base = yaml.safe_load((Path(__file__).resolve().parents[1] / "config.yaml").read_text())
    base["input"]["excel_path"] = "does-not-exist.xlsx"
    base["output"]["pptx_path"] = "output/exists.pptx"
    base["output"]["overwrite"] = False
    (tmp_path / "missing.yaml").write_text(yaml.safe_dump(base), encoding="utf-8")
    out.touch()
    args = cli.parse_args([
        "--export", str(src), str(out), "--no-llm", "--json", "--as-of", "2026-06-30"
    ])
    assert cli.run_export(args) == 0
    assert out.stat().st_size > 0


def test_setup_logging_keeps_foreign_handlers() -> None:
    root = logging.getLogger()
    foreign = logging.NullHandler()
    root.addHandler(foreign)
    try:
        setup_logging(LoggingConfig(format="json"))
        assert foreign in root.handlers
    finally:
        root.removeHandler(foreign)
        setup_logging(LoggingConfig(format="json"))


def test_pyproject_packages_run_module() -> None:
    import tomllib

    pyproject = Path(__file__).resolve().parents[1] / "pyproject.toml"
    data = tomllib.loads(pyproject.read_text(encoding="utf-8"))
    assert "run" in data["tool"]["setuptools"]["py-modules"]
    assert importlib.import_module("run").main is not None
