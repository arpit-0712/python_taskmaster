"""Tests for LLM routing, structured parsing, retries, caching and fallback."""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

import pytest

from src.llm_service import LLMService
from src.models import (
    DeveloperRollup,
    LLMConfig,
    LLMInsights,
    SprintStatus,
    Task,
    TokenUsage,
)


def rollup(name: str = "Ada") -> DeveloperRollup:
    return DeveloperRollup(name, 2, 1, 0, 0.5, 6.0, 10.0, 4.0, 3.0, 0)


def tasks(name: str = "Ada") -> list[Task]:
    return [
        Task(name, "T1", "S", SprintStatus.DONE, None, None, None, 4, 2, None, {}),
        Task(name, "T2", "S", SprintStatus.IN_PROGRESS, None, None, None, 6, 3, None, {}),
    ]


def valid_response(name: str = "Ada") -> str:
    return json.dumps({
        "executive_summary": f"{name} delivered one task this sprint. No blockers remain.",
        "highlights": ["Delivered T1"],
        "blockers_risks": [],
    })


class TestRouting:
    def test_model_mapping(self) -> None:
        assert LLMService(LLMConfig(provider="openai", model="gpt-4o-mini")).litellm_model == "gpt-4o-mini"
        assert LLMService(LLMConfig(provider="anthropic", model="claude-3")).litellm_model == "anthropic/claude-3"
        assert LLMService(LLMConfig(provider="ollama", model="llama3")).litellm_model == "ollama/llama3"
        assert LLMService(LLMConfig(provider="azure", model="dep")).litellm_model == "azure/dep"

    def test_custom_endpoint_prefixes_provider(self) -> None:
        assert (
            LLMService(LLMConfig(provider="custom", model="my-model")).litellm_model
            == "openai/my-model"
        )
        assert (
            LLMService(LLMConfig(provider="openai", model="my-model", base_url="http://localhost:9"))
            .litellm_model == "openai/my-model"
        )

    def test_response_format_variants(self) -> None:
        schema = LLMService(LLMConfig(response_format="json_schema")).response_format_kwargs
        assert schema["response_format"]["type"] == "json_schema"
        assert schema["response_format"]["json_schema"]["schema"]["additionalProperties"] is False
        obj = LLMService(LLMConfig(response_format="json_object")).response_format_kwargs
        assert obj["response_format"]["type"] == "json_object"
        assert LLMService(LLMConfig(response_format="none")).response_format_kwargs == {}

    def test_availability(self, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.delenv("OPENAI_API_KEY", raising=False)
        assert not LLMService(LLMConfig(enabled=True)).is_available()
        monkeypatch.setenv("OPENAI_API_KEY", "secret")
        assert LLMService(LLMConfig(enabled=True)).is_available()
        assert LLMService(LLMConfig(enabled=True, provider="ollama")).is_available()
        assert not LLMService(LLMConfig(enabled=False)).is_available()


class TestParsing:
    def test_plain_json(self) -> None:
        result = LLMService._parse(valid_response())
        assert isinstance(result, LLMInsights)
        assert result.highlights == ["Delivered T1"]

    def test_fenced_json(self) -> None:
        raw = f"```json\n{valid_response()}\n```"
        assert LLMService._parse(raw).blockers_risks == []

    def test_prose_wrapped_json(self) -> None:
        raw = f"Here is the report:\n{valid_response()}\nHope this helps."
        assert LLMService._parse(raw).highlights == ["Delivered T1"]

    def test_invalid_schema_rejected(self) -> None:
        with pytest.raises(ValueError):
            LLMService._parse(json.dumps({"executive_summary": "One sentence only"}))


class TestGeneration:
    def test_cache_hit(self, monkeypatch: pytest.MonkeyPatch) -> None:
        service = LLMService(LLMConfig(enabled=True, rpm=600))
        monkeypatch.setenv("OPENAI_API_KEY", "secret")
        calls: list[str] = []

        def fake(prompt: str) -> tuple[str, TokenUsage]:
            calls.append(prompt)
            return valid_response(), TokenUsage(10, 5, 15, 0.0001)

        monkeypatch.setattr(service, "_complete", fake)
        first = service.generate("Ada", tasks(), rollup())
        second = service.generate("Ada", tasks(), rollup())
        assert not first.cached and second.cached
        assert len(calls) == 1
        assert first.usage is not None and first.usage.total_tokens == 15

    def test_parse_failure_is_retried(self, monkeypatch: pytest.MonkeyPatch) -> None:
        service = LLMService(LLMConfig(enabled=True, retries=2, cache_enabled=False, rpm=600))
        monkeypatch.setenv("OPENAI_API_KEY", "secret")
        responses = [("One sentence only", TokenUsage()), (valid_response(), TokenUsage())]
        calls: list[Any] = []

        def fake(prompt: str) -> tuple[str, TokenUsage]:
            calls.append(prompt)
            return responses.pop(0)

        monkeypatch.setattr(service, "_complete", fake)
        result = service.generate("Ada", tasks(), rollup())
        assert len(calls) == 2
        assert result.insights.highlights == ["Delivered T1"]

    def test_disk_cache_survives_new_service_instance(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("OPENAI_API_KEY", "secret")
        config = LLMConfig(enabled=True, rpm=600, cache_dir=tmp_path / "cache")
        calls: list[str] = []

        def fake(prompt: str) -> tuple[str, TokenUsage]:
            calls.append(prompt)
            return valid_response(), TokenUsage(3, 2, 5, 0.0002)

        first = LLMService(config)
        monkeypatch.setattr(first, "_complete", fake)
        original = first.generate("Ada", tasks(), rollup())
        assert not original.cached
        assert list((tmp_path / "cache").glob("*.json"))

        second = LLMService(config)
        def forbidden(prompt: str) -> tuple[str, TokenUsage]:  # pragma: no cover
            raise AssertionError("provider must not be called on a disk cache hit")

        monkeypatch.setattr(second, "_complete", forbidden)
        restored = second.generate("Ada", tasks(), rollup())
        assert restored.cached
        assert restored.insights == original.insights
        assert restored.usage == original.usage
        assert len(calls) == 1

    def test_disk_cache_ttl_expires(self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setenv("OPENAI_API_KEY", "secret")
        cache_dir = tmp_path / "ttl"
        config = LLMConfig(enabled=True, rpm=600, cache_dir=cache_dir, cache_ttl_seconds=60)
        calls: list[str] = []

        def fake(prompt: str) -> tuple[str, TokenUsage]:
            calls.append(prompt)
            return valid_response(), TokenUsage()

        first = LLMService(config)
        monkeypatch.setattr(first, "_complete", fake)
        first.generate("Ada", tasks(), rollup())
        entry = next(cache_dir.glob("*.json"))
        os.utime(entry, (0, 0))  # simulate an expired entry

        second = LLMService(config)
        monkeypatch.setattr(second, "_complete", fake)
        result = second.generate("Ada", tasks(), rollup())
        assert not result.cached
        assert len(calls) == 2

    def test_disabled_cache_never_writes_or_reads(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("OPENAI_API_KEY", "secret")
        config = LLMConfig(enabled=True, rpm=600, cache_enabled=False, cache_dir=tmp_path / "off")
        calls: list[str] = []

        def fake(prompt: str) -> tuple[str, TokenUsage]:
            calls.append(prompt)
            return valid_response(), TokenUsage()

        for _ in range(2):
            service = LLMService(config)
            monkeypatch.setattr(service, "_complete", fake)
            assert not service.generate("Ada", tasks(), rollup()).cached
        assert len(calls) == 2
        assert not (tmp_path / "off").exists()

    def test_disabled_uses_fallback(self) -> None:
        service = LLMService(LLMConfig(enabled=False))
        result = service.generate("Ada", tasks(), rollup())
        assert result.insights.blockers_risks == ["No blockers reported."]

    def test_generate_many(self, monkeypatch: pytest.MonkeyPatch) -> None:
        service = LLMService(LLMConfig(enabled=True, concurrency=3, rpm=600))
        monkeypatch.setenv("OPENAI_API_KEY", "secret")

        def fake(prompt: str) -> tuple[str, TokenUsage]:
            name = "Grace" if "Developer: Grace" in prompt else "Ada"
            return valid_response(name), TokenUsage()

        monkeypatch.setattr(service, "_complete", fake)
        items = [(name, tasks(name), rollup(name)) for name in ("Ada", "Grace")]
        results = service.generate_many(items)
        assert set(results) == {"Ada", "Grace"}
        assert "Ada" in results["Ada"].insights.executive_summary
        assert "Grace" in results["Grace"].insights.executive_summary
