"""Provider-agnostic LLM layer (LangChain4j equivalent).

Uses LiteLLM so OpenAI, Anthropic, Azure and local Ollama models are selectable
purely via ``config.yaml``. Responses use native JSON schema / JSON-object mode
where supported, are validated against :class:`LLMInsights`, and are retried on
parse failures before degrading to a deterministic offline summary. Adds prompt
caching, rate limiting, bounded concurrency and token/cost telemetry.
"""

from __future__ import annotations

import hashlib
import json
import logging
import os
import re
import tempfile
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from contextvars import copy_context
from pathlib import Path
from typing import Any

from tenacity import Retrying, stop_after_attempt, wait_exponential

from src.metrics import metrics
from src.models import (
    DeveloperRollup,
    LLMConfig,
    LLMInsights,
    LLMResult,
    SprintStatus,
    Task,
    TokenUsage,
)

logger = logging.getLogger(__name__)

# Bound the Settings "Test connection" probe so it cannot block for the full
# configured request timeout (which defaults to tens of seconds).
PING_TIMEOUT_SECONDS = 15

SYSTEM_PROMPT = """You are a senior delivery manager writing a concise sprint report.
Respond with ONLY a single JSON object, no markdown, no code fences, with keys:
- "executive_summary": exactly two sentences describing the developer's sprint.
- "highlights": array of short bullet strings (2-4 items).
- "blockers_risks": array of short bullet strings (may be empty if none).
Be factual: use only the data provided. Do not invent numbers or tasks.
"""

USER_PROMPT_TEMPLATE = """Developer: {developer}
Sprint: {sprint}
Total tasks: {total_tasks}
Completed: {done_tasks}
Blocked: {blocked_tasks}
Completion rate: {completion_rate:.0%}
Logged hours: {total_hours:.1f}
Estimated hours: {estimate_hours:.1f}
Remaining estimated hours: {remaining_hours:.1f}
Average velocity (h/day): {velocity:.2f}
Data-quality issues: {issues}

Task details:
{task_lines}
"""


class LLMService:
    """Resilient, observable wrapper around LiteLLM's completion API."""

    def __init__(self, config: LLMConfig) -> None:
        self.config = config
        self._cache: dict[str, LLMResult] = {}
        self._cache_lock = threading.Lock()
        self._rate_lock = threading.Lock()
        self._last_request = 0.0
        self._cache_dir = (
            config.cache_dir if config.cache_enabled and config.cache_dir else None
        )
        if self._cache_dir is not None:
            self._cache_dir.mkdir(parents=True, exist_ok=True)

    # -- provider resolution ------------------------------------------------- #
    @property
    def litellm_model(self) -> str:
        provider, model = self.config.provider, self.config.model
        if provider == "ollama":
            return f"ollama/{model}"
        if provider in ("anthropic", "azure"):
            return model if model.startswith(f"{provider}/") else f"{provider}/{model}"
        if provider == "custom" or (provider == "openai" and self.config.base_url):
            # litellm cannot infer a provider from arbitrary OpenAI-compatible
            # model names, so make the provider explicit for custom endpoints.
            if "/" in model:
                return model
            return f"openai/{model}"
        return model

    @property
    def response_format_kwargs(self) -> dict[str, Any]:
        """Native structured-output settings for the configured provider."""
        if self.config.response_format == "none":
            return {}
        if self.config.response_format == "json_object":
            return {"response_format": {"type": "json_object"}}
        schema = LLMInsights.model_json_schema()
        schema["additionalProperties"] = False
        return {
            "response_format": {
                "type": "json_schema",
                "json_schema": {
                    "name": "llm_insights",
                    "schema": schema,
                    "strict": True,
                },
            }
        }

    def is_available(self) -> bool:
        if not self.config.enabled:
            return False
        if self.config.provider == "ollama":
            return True
        return bool(
            self.config.api_key
            or (self.config.api_key_env and os.environ.get(self.config.api_key_env))
        )

    # -- public API ---------------------------------------------------------- #
    def ping(self) -> str:
        """Minimal provider call used by the Settings 'Test connection' action."""
        timeout = min(self.config.timeout, PING_TIMEOUT_SECONDS)
        content, _ = self._complete("Reply with OK", timeout=timeout)
        return content

    def generate(self, developer: str, tasks: list[Task], rollup: DeveloperRollup) -> LLMResult:
        """Generate validated insights with cache, retries and fallback."""
        prompt = self._user_prompt(developer, tasks, rollup)
        metrics.record("llm_requests")
        if not self.is_available():
            metrics.record("llm_fallbacks")
            logger.info(
                "LLM disabled or credentials missing; using deterministic summary",
                extra={"developer": developer, "provider": self.config.provider},
            )
            return LLMResult(LLMInsights.fallback(developer, rollup))

        key = self._cache_key(prompt)
        if self.config.cache_enabled:
            with self._cache_lock:
                cached = self._cache.get(key)
            if cached is not None:
                metrics.record("llm_cache_hits")
                logger.debug("LLM memory cache hit", extra={"developer": developer})
                return LLMResult(cached.insights, cached=True, usage=cached.usage)

        if self.config.cache_enabled:
            persisted = self._read_disk(key)
            if persisted is not None:
                metrics.record("llm_cache_hits")
                logger.debug("LLM disk cache hit", extra={"developer": developer})
                with self._cache_lock:
                    self._cache[key] = persisted
                return persisted

        last_error: Exception | None = None
        for attempt in range(1, self.config.retries + 2):
            try:
                self._throttle()
                content, usage = self._complete(prompt)
                insights = self._parse(content)
                metrics.record("llm_successes")
                metrics.record("llm_tokens", usage.total_tokens)
                result = LLMResult(insights, cached=False, usage=usage)
                if self.config.cache_enabled:
                    with self._cache_lock:
                        if len(self._cache) >= 256:
                            self._cache.pop(next(iter(self._cache)))
                        self._cache[key] = result
                    self._write_disk(key, result)
                logger.info(
                    "LLM insights generated",
                    extra={
                        "developer": developer,
                        "attempt": attempt,
                        "prompt_tokens": usage.prompt_tokens,
                        "completion_tokens": usage.completion_tokens,
                        "estimated_cost_usd": usage.estimated_cost_usd,
                    },
                )
                return result
            except Exception as exc:
                last_error = exc
                logger.warning(
                    "LLM attempt failed",
                    extra={"developer": developer, "attempt": attempt, "error": str(exc)},
                )

        metrics.record("llm_fallbacks")
        logger.error(
            "LLM unavailable after retries; using deterministic fallback",
            extra={"developer": developer, "error": str(last_error)},
        )
        return LLMResult(LLMInsights.fallback(developer, rollup))

    def generate_many(
        self, items: list[tuple[str, list[Task], DeveloperRollup]]
    ) -> dict[str, LLMResult]:
        """Generate insights for multiple developers with bounded concurrency."""
        if not items or self.config.concurrency == 1:
            return {
                developer: self.generate(developer, tasks, rollup)
                for developer, tasks, rollup in items
            }

        results: dict[str, LLMResult] = {}
        with ThreadPoolExecutor(max_workers=self.config.concurrency) as executor:
            futures = {}
            for developer, task_list, rollup in items:
                # Copy context per task so the run_id correlation variable follows
                # work into the worker thread.
                context = copy_context()
                futures[
                    executor.submit(context.run, self.generate, developer, task_list, rollup)
                ] = developer
            for future in as_completed(futures):
                developer = futures[future]
                try:
                    results[developer] = future.result()
                except Exception as exc:  # defensive: generate() already isolates
                    logger.error(
                        "Unexpected worker failure; using fallback",
                        extra={"developer": developer, "error": str(exc)},
                    )
                    results[developer] = LLMResult(
                        LLMInsights.fallback(developer, next(r for d, _, r in items if d == developer))
                    )
        return results

    # -- internals ----------------------------------------------------------- #
    def _disk_path(self, key: str) -> Path | None:
        return self._cache_dir / f"{key}.json" if self._cache_dir is not None else None

    def _read_disk(self, key: str) -> LLMResult | None:
        path = self._disk_path(key)
        if path is None or not path.is_file():
            return None
        ttl = self.config.cache_ttl_seconds
        if ttl is not None and time.time() - path.stat().st_mtime > ttl:
            logger.debug("LLM disk cache entry expired", extra={"path": str(path)})
            path.unlink(missing_ok=True)
            return None
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            insights = LLMInsights.model_validate(data["insights"])
            usage_data = data.get("usage")
            usage = TokenUsage(**usage_data) if usage_data else None
            return LLMResult(insights, cached=True, usage=usage)
        except (OSError, ValueError, KeyError, TypeError) as exc:
            logger.warning(
                "Ignoring invalid LLM cache entry", extra={"path": str(path), "error": str(exc)}
            )
            return None

    def _write_disk(self, key: str, result: LLMResult) -> None:
        path = self._disk_path(key)
        if path is None:
            return
        payload = {
            "insights": result.insights.model_dump(),
            "usage": vars(result.usage) if result.usage else None,
        }
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            descriptor, temp_name = tempfile.mkstemp(
                prefix=f".{key}_", suffix=".json", dir=str(path.parent)
            )
            os.close(descriptor)
            temp_path = Path(temp_name)
            try:
                temp_path.write_text(
                    json.dumps(payload, ensure_ascii=False), encoding="utf-8"
                )
                os.replace(temp_path, path)
            finally:
                temp_path.unlink(missing_ok=True)
        except OSError as exc:
            logger.warning("Could not persist LLM cache", extra={"error": str(exc)})

    def _cache_key(self, prompt: str) -> str:
        payload = json.dumps(
            {
                "model": self.litellm_model,
                "provider": self.config.provider,
                "base_url": self.config.base_url,
                "api_version": self.config.api_version,
                "api_key_env": self.config.api_key_env,
                "temperature": self.config.temperature,
                "top_p": self.config.top_p,
                "max_tokens": self.config.max_tokens,
                "seed": self.config.seed,
                "response_format": self.config.response_format,
                "prompt": prompt,
            },
            sort_keys=True,
        )
        return hashlib.sha256(payload.encode("utf-8")).hexdigest()

    def _throttle(self) -> None:
        interval = 60.0 / self.config.rpm
        with self._rate_lock:
            wait = self._last_request + interval - time.monotonic()
            if wait > 0:
                time.sleep(wait)
            self._last_request = time.monotonic()

    def _user_prompt(self, developer: str, tasks: list[Task], rollup: DeveloperRollup) -> str:
        lines = [
            f"- {task.task} [{task.status.value}] start={task.start_date} "
            f"end={task.end_date} hours={task.total_hours:g} "
            f"estimate={task.estimate_hours} points={task.story_points}"
            for task in tasks
        ]
        blockers = [t.task for t in tasks if t.status is SprintStatus.BLOCKED]
        if blockers:
            lines.append("Blocked tasks: " + ", ".join(blockers))
        return USER_PROMPT_TEMPLATE.format(
            developer=developer,
            sprint=tasks[0].sprint if tasks else "Unknown",
            total_tasks=rollup.total_tasks,
            done_tasks=rollup.done_tasks,
            blocked_tasks=rollup.blocked_tasks,
            completion_rate=rollup.completion_rate,
            total_hours=rollup.total_hours,
            estimate_hours=rollup.estimate_hours,
            remaining_hours=rollup.remaining_hours,
            velocity=rollup.velocity_hours_per_day,
            issues=rollup.issues,
            task_lines="\n".join(lines) or "(no tasks)",
        )

    @staticmethod
    def _is_structured_format_error(exc: Exception) -> bool:
        """Identify providers rejecting structured output / ``response_format``."""
        name = type(exc).__name__.lower()
        message = str(exc).lower()
        if "unsupportedparam" in name or "unsupportedparameter" in name:
            return True
        format_markers = (
            "response_format",
            "json_schema",
            "json_object",
            "structured",
            "schema",
        )
        if any(marker in message for marker in format_markers):
            return True
        unsupported_markers = ("not supported", "unsupported", "does not support")
        parameter_markers = (
            "parameter",
            "params",
            "argument",
            "format",
            "json",
            "mode",
            "output",
        )
        return any(marker in message for marker in unsupported_markers) and any(
            marker in message for marker in parameter_markers
        )

    def _complete(self, prompt: str, *, timeout: int | None = None) -> tuple[str, TokenUsage]:
        try:
            import litellm  # lazy import keeps unit tests dependency-free
        except ImportError as exc:  # pragma: no cover - depends on environment
            raise RuntimeError("litellm is not installed") from exc

        kwargs: dict[str, Any] = {
            "model": self.litellm_model,
            "messages": [
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": prompt},
            ],
            "temperature": self.config.temperature,
            "top_p": self.config.top_p,
            "max_tokens": self.config.max_tokens,
            "timeout": self.config.timeout if timeout is None else timeout,
        }
        if self.config.seed is not None:
            kwargs["seed"] = self.config.seed
        if self.config.base_url:
            kwargs["api_base"] = self.config.base_url
        if self.config.api_version:
            kwargs["api_version"] = self.config.api_version
        api_key = self.config.api_key or (
            os.environ.get(self.config.api_key_env) if self.config.api_key_env else None
        )
        if api_key:
            kwargs["api_key"] = api_key

        retryer = Retrying(
            stop=stop_after_attempt(self.config.retries + 1),
            wait=wait_exponential(multiplier=1, min=1, max=8),
            reraise=True,
        )
        try:
            response = retryer(litellm.completion, **kwargs, **self.response_format_kwargs)
        except Exception as exc:
            # Only retry prompt-only when structured output was rejected; auth,
            # network and timeout failures must propagate without extra calls.
            if not self.response_format_kwargs or not self._is_structured_format_error(exc):
                raise
            logger.debug(
                "Structured response format rejected; retrying prompt-only",
                extra={"error": str(exc)},
            )
            response = retryer(litellm.completion, **kwargs)

        content = response.choices[0].message.content
        if not content:
            raise ValueError("LLM returned an empty response")
        usage = self._usage(response)
        return str(content), usage

    @staticmethod
    def _usage(response: Any) -> TokenUsage:
        raw = getattr(response, "usage", None)
        prompt_tokens = int(getattr(raw, "prompt_tokens", 0) or 0)
        completion_tokens = int(getattr(raw, "completion_tokens", 0) or 0)
        total_tokens = int(getattr(raw, "total_tokens", 0) or 0) or prompt_tokens + completion_tokens
        cost = 0.0
        try:
            import litellm

            cost = float(litellm.completion_cost(response))
        except Exception:  # cost lookup is best-effort
            pass
        return TokenUsage(prompt_tokens, completion_tokens, total_tokens, round(cost, 6))

    @staticmethod
    def _parse(raw: str) -> LLMInsights:
        """Strip code fences / surrounding prose, parse JSON, validate schema."""
        cleaned = raw.strip()
        fenced = re.match(r"^```(?:json)?\s*(.*?)\s*```$", cleaned, re.DOTALL | re.IGNORECASE)
        if fenced:
            cleaned = fenced.group(1).strip()
        try:
            data = json.loads(cleaned)
        except json.JSONDecodeError:
            start, end = cleaned.find("{"), cleaned.rfind("}")
            if start < 0 or end <= start:
                raise
            data = json.loads(cleaned[start : end + 1])
        return LLMInsights.model_validate(data)
