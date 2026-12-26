"""Tests for LLM routing, structured parsing, retries, caching and fallback."""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from types import SimpleNamespace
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


def fake_completion_response(content: str = "OK") -> Any:
    return SimpleNamespace(
        choices=[SimpleNamespace(message=SimpleNamespace(content=content))],
        usage=SimpleNamespace(prompt_tokens=3, completion_tokens=2, total_tokens=5),
    )


def install_fake_litellm(
    monkeypatch: pytest.MonkeyPatch, handler: Any
) -> list[dict[str, Any]]:
    """Stub the lazily imported litellm module and record completion kwargs."""
    calls: list[dict[str, Any]] = []

    def completion(**kwargs: Any) -> Any:
        calls.append(kwargs)
        return handler(**kwargs)

    fake_module = SimpleNamespace(
        completion=completion,
        completion_cost=lambda _response: 0.0,
    )
    monkeypatch.setitem(sys.modules, "litellm", fake_module)
    return calls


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


class TestCacheKey:
    def test_cache_key_distinguishes_provider_endpoint_and_version(self) -> None:
        base = LLMConfig(
            provider="openai",
            model="openai/gpt-4o-mini",
            base_url="https://api.example.com/v1",
            api_version="2024-01-01",
            api_key_env="LLM_KEY_A",
        )
        service = LLMService(base)
        key = service._cache_key("same prompt")
        assert LLMService(base)._cache_key("same prompt") == key

        # "custom" with a fully qualified model resolves to the same litellm_model,
        # so a difference in key must come from provider itself.
        assert service.litellm_model == LLMService(
            base.model_copy(update={"provider": "custom"})
        ).litellm_model
        variants = [
            base.model_copy(update={"provider": "custom"}),
            base.model_copy(update={"base_url": "https://other.example.com/v1"}),
            base.model_copy(update={"api_version": "2024-06-01"}),
            base.model_copy(update={"api_key_env": "LLM_KEY_B"}),
        ]
        for config in variants:
            assert LLMService(config)._cache_key("same prompt") != key

    def test_disk_cache_not_shared_across_base_urls(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        monkeypatch.setenv("LLM_KEY_A", "secret")
        shared_dir = tmp_path / "cache"

        def make_service(base_url: str, name: str) -> LLMService:
            service = LLMService(
                LLMConfig(
                    enabled=True,
                    provider="openai",
                    base_url=base_url,
                    api_key_env="LLM_KEY_A",
                    rpm=600,
                    cache_dir=shared_dir,
                )
            )
            def complete(prompt: str) -> tuple[str, TokenUsage]:
                payload = json.loads(valid_response(name))
                payload["executive_summary"] = f"{name} used {base_url}. No blockers remain."
                return json.dumps(payload), TokenUsage()

            monkeypatch.setattr(service, "_complete", complete)
            return service

        first = make_service("https://api.example.com/v1", "Ada").generate(
            "Ada", tasks(), rollup()
        )
        second = make_service("https://other.example.com/v1", "Ada").generate(
            "Ada", tasks(), rollup()
        )
        assert not first.cached and not second.cached
        assert "api.example.com" in first.insights.executive_summary
        assert "other.example.com" in second.insights.executive_summary


class TestComplete:
    @pytest.mark.parametrize(
        "exc",
        [
            RuntimeError("response_format is not supported by this model"),
            ValueError("Unsupported parameter: json_schema"),
            RuntimeError("invalid_request: structured outputs are not supported"),
        ],
    )
    def test_structured_format_rejection_falls_back(
        self, monkeypatch: pytest.MonkeyPatch, exc: Exception
    ) -> None:
        def handler(**kwargs: Any) -> Any:
            if "response_format" in kwargs:
                raise exc
            return fake_completion_response(valid_response())

        calls = install_fake_litellm(monkeypatch, handler)
        service = LLMService(LLMConfig(enabled=True, retries=0, cache_enabled=False))
        content, usage = service._complete("prompt")
        assert "Ada" in content
        assert usage.total_tokens == 5
        assert len(calls) == 2
        assert "response_format" in calls[0]
        assert "response_format" not in calls[1]

    @pytest.mark.parametrize(
        "exc",
        [
            PermissionError("AuthenticationError: Invalid API key"),
            ConnectionError("network outage: unable to reach provider"),
            TimeoutError("request timed out"),
            RuntimeError("invalid_request: missing required field"),
        ],
    )
    def test_non_format_error_does_not_retry_prompt_only(
        self, monkeypatch: pytest.MonkeyPatch, exc: Exception
    ) -> None:
        def handler(**kwargs: Any) -> Any:
            raise exc

        calls = install_fake_litellm(monkeypatch, handler)
        service = LLMService(LLMConfig(enabled=True, retries=0, cache_enabled=False))
        with pytest.raises(type(exc)):
            service._complete("prompt")
        assert len(calls) == 1


class TestPing:
    @pytest.mark.parametrize(
        ("configured_timeout", "expected_timeout"),
        [(120, 15), (5, 5)],
    )
    def test_ping_caps_timeout_and_keeps_real_completion(
        self,
        monkeypatch: pytest.MonkeyPatch,
        configured_timeout: int,
        expected_timeout: int,
    ) -> None:
        calls = install_fake_litellm(
            monkeypatch,
            lambda **kwargs: fake_completion_response("OK"),
        )
        service = LLMService(
            LLMConfig(
                enabled=True,
                timeout=configured_timeout,
                retries=0,
                response_format="none",
                cache_enabled=False,
            )
        )
        assert service.ping() == "OK"
        assert len(calls) == 1
        assert calls[0]["timeout"] == expected_timeout

    def test_complete_uses_configured_timeout_by_default(
        self, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        calls = install_fake_litellm(
            monkeypatch,
            lambda **kwargs: fake_completion_response("OK"),
        )
        service = LLMService(
            LLMConfig(enabled=True, timeout=120, retries=0, cache_enabled=False)
        )
        assert service._complete("prompt")[0] == "OK"
        assert calls[0]["timeout"] == 120
