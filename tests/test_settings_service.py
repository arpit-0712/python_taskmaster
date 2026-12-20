"""Tests for the JSON settings layer mirroring Java AppConfig."""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any, Self

import pytest

from src.models import AppConfig
from src.settings_service import LlmProvider, Settings


class FakeResponse:
    def __init__(self, payload: dict[str, Any]) -> None:
        self.payload = payload

    def __enter__(self) -> Self:
        return self

    def __exit__(self, *args: object) -> None:
        return None

    def read(self) -> bytes:
        return json.dumps(self.payload).encode("utf-8")


def test_default_location() -> None:
    assert Settings.default_location().parts[-2:] == (".taskmanager", "config.json")


def test_save_load_roundtrip(tmp_path: Path) -> None:
    path = tmp_path / "config.json"
    settings = Settings(
        llmProvider="groq", model="llama-3.1-70b", apiKey="secret",
        maxTokens=512, outputDirectory="build",
    )
    settings.save(path)
    raw = json.loads(path.read_text(encoding="utf-8"))
    assert raw["llmProvider"] == "groq" and raw["maxTokens"] == 512
    loaded = Settings.load(path)
    assert loaded.model == "llama-3.1-70b"
    assert loaded.api_key == "secret"
    assert loaded.provider() is LlmProvider.OPENAI


def test_save_is_atomic_and_private(tmp_path: Path) -> None:
    path = tmp_path / "config.json"
    Settings().save(path)
    assert list(tmp_path.glob(".config_*.json")) == []
    if os.name != "nt":
        assert path.stat().st_mode & 0o777 == 0o600


def test_provider_aliases() -> None:
    assert LlmProvider.from_value("groq") is LlmProvider.OPENAI
    assert LlmProvider.from_value("claude") is LlmProvider.ANTHROPIC
    assert LlmProvider.from_value("azure-openai") is LlmProvider.AZURE_OPENAI
    assert LlmProvider.from_value("nonsense") is LlmProvider.OLLAMA
    assert LlmProvider.OLLAMA.label == "Ollama (local)"
    assert not LlmProvider.OLLAMA.requires_api_key
    assert LlmProvider.ANTHROPIC.requires_api_key


def test_env_resolution(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OPENAI_BASE_URL", "https://proxy.example/v1/")
    monkeypatch.setenv("OPENAI_MODEL", "gpt-4.1")
    monkeypatch.setenv("OPENAI_API_KEY", "from-env")
    monkeypatch.setenv("LLM_API_KEY", "generic")
    settings = Settings(llmProvider="openai")
    assert settings.resolved_base_url() == "https://proxy.example/v1"
    assert settings.resolved_model() == "gpt-4.1"
    assert settings.resolved_api_key() == "generic"  # generic env precedes provider env
    monkeypatch.delenv("LLM_API_KEY")
    assert settings.resolved_api_key() == "from-env"
    assert Settings(llmProvider="ollama").resolved_model() == "llama3.1"


def test_apply_to_config(tmp_path: Path) -> None:
    excel = tmp_path / "in.xlsx"
    excel.touch()
    config = AppConfig.model_validate({
        "input": {"excel_path": str(excel)},
        "output": {"pptx_path": str(tmp_path / "base.pptx")},
    })
    settings = Settings(
        llmProvider="azure_openai", llmEnabled=False, model="deployment",
        apiKey="key", apiVersion="2025-01-01", maxTokens=321,
    )
    output = tmp_path / "chosen" / "report.pptx"
    settings.apply_to(config, output)
    assert config.llm.provider == "azure"
    assert not config.llm.enabled
    assert config.llm.api_key == "key"
    assert config.llm.max_tokens == 321
    assert config.output.pptx_path == output


def test_detect_models(monkeypatch: pytest.MonkeyPatch) -> None:
    captured: dict[str, Any] = {}

    def fake_urlopen(request: Any, timeout: float | None = None) -> FakeResponse:
        captured["url"] = request.full_url
        return FakeResponse({"models": [{"name": "llama3.1"}, {"name": "mistral"}]})

    monkeypatch.setattr("src.settings_service.urllib.request.urlopen", fake_urlopen)
    settings = Settings(llmProvider="ollama")
    assert settings.detect_models() == ["llama3.1", "mistral"]
    assert captured["url"].endswith("/api/tags")
