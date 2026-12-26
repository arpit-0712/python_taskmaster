"""JSON-backed application settings (Java ``AppConfig`` equivalent).

The reference Java app persists settings at ``~/.taskmanager/config.json`` and
resolves provider endpoints/models/secrets from explicit values, generic env vars
and provider-specific env vars. This module reproduces that behavior and can
overlay the settings onto the YAML-driven :class:`AppConfig`.
"""

from __future__ import annotations

import json
import logging
import os
import tempfile
import urllib.error
import urllib.request
from enum import Enum
from pathlib import Path
from typing import Any

from pydantic import AliasChoices, BaseModel, ConfigDict, Field, field_validator

from src.models import AppConfig

logger = logging.getLogger(__name__)


class SettingsError(RuntimeError):
    """Raised when a settings operation fails."""


class LlmProvider(str, Enum):
    OLLAMA = "ollama"
    OPENAI = "openai"
    AZURE_OPENAI = "azure_openai"
    ANTHROPIC = "anthropic"
    CUSTOM = "custom"

    @property
    def label(self) -> str:
        return {
            self.OLLAMA: "Ollama (local)",
            self.OPENAI: "OpenAI-compatible",
            self.AZURE_OPENAI: "Azure OpenAI",
            self.ANTHROPIC: "Anthropic Claude",
            self.CUSTOM: "Custom (OpenAI-compatible)",
        }[self]

    @property
    def requires_api_key(self) -> bool:
        return self not in (LlmProvider.OLLAMA,)

    @classmethod
    def from_value(cls, value: str | None) -> LlmProvider:
        token = (value or "").strip().lower().replace("-", "_").replace(" ", "_")
        aliases = {
            "ollama": cls.OLLAMA, "local": cls.OLLAMA,
            "openai": cls.OPENAI, "open_ai": cls.OPENAI,
            "openai_compatible": cls.OPENAI, "openrouter": cls.OPENAI,
            "groq": cls.OPENAI, "together": cls.OPENAI,
            "azure": cls.AZURE_OPENAI, "azure_openai": cls.AZURE_OPENAI,
            "azureopenai": cls.AZURE_OPENAI,
            "anthropic": cls.ANTHROPIC, "claude": cls.ANTHROPIC,
            "custom": cls.CUSTOM,
        }
        return aliases.get(token, cls.OLLAMA)


class Settings(BaseModel):
    """Persisted settings; accepts both camelCase JSON and snake_case keys."""

    model_config = ConfigDict(populate_by_name=True, extra="ignore")

    llm_provider: str = Field(
        default="ollama",
        validation_alias=AliasChoices("llmProvider", "llm_provider"),
    )
    llm_enabled: bool = Field(
        default=True,
        validation_alias=AliasChoices("llmEnabled", "llm_enabled"),
    )
    base_url: str = Field(default="", validation_alias=AliasChoices("baseUrl", "base_url"))
    model: str = ""
    api_key: str = Field(default="", validation_alias=AliasChoices("apiKey", "api_key"))
    api_version: str = Field(
        default="2024-06-01",
        validation_alias=AliasChoices("apiVersion", "api_version"),
    )
    temperature: float = 0.3
    max_tokens: int = Field(
        default=700, ge=1, le=16384, validation_alias=AliasChoices("maxTokens", "max_tokens")
    )
    request_timeout_seconds: int = Field(
        default=120, ge=1, le=600,
        validation_alias=AliasChoices("requestTimeoutSeconds", "request_timeout_seconds"),
    )
    output_directory: str = Field(
        default="output",
        validation_alias=AliasChoices("outputDirectory", "output_directory"),
    )
    ppt_template_path: str = Field(
        default="",
        validation_alias=AliasChoices("pptTemplatePath", "ppt_template_path"),
    )

    @field_validator("temperature")
    @classmethod
    def _temp_range(cls, value: float) -> float:
        return min(2.0, max(0.0, value))

    def provider(self) -> LlmProvider:
        return LlmProvider.from_value(self.llm_provider)

    def model_dump_json_compatible(self) -> dict[str, Any]:
        """Serialize with Java-style camelCase keys."""
        return {
            "llmProvider": self.llm_provider,
            "llmEnabled": self.llm_enabled,
            "baseUrl": self.base_url,
            "model": self.model,
            "apiKey": self.api_key,
            "apiVersion": self.api_version,
            "temperature": self.temperature,
            "maxTokens": self.max_tokens,
            "requestTimeoutSeconds": self.request_timeout_seconds,
            "outputDirectory": self.output_directory,
            "pptTemplatePath": self.ppt_template_path,
        }

    # -- resolution ---------------------------------------------------------- #
    @staticmethod
    def _env(name: str) -> str | None:
        value = os.environ.get(name)
        return value.strip() if value and value.strip() else None

    def _provider_env(self, suffix: str) -> str | None:
        prefix = {
            LlmProvider.OLLAMA: "OLLAMA_",
            LlmProvider.OPENAI: "OPENAI_",
            LlmProvider.AZURE_OPENAI: "AZURE_OPENAI_",
            LlmProvider.ANTHROPIC: "ANTHROPIC_",
            LlmProvider.CUSTOM: "LLM_",
        }[self.provider()]
        return self._env(prefix + suffix)

    def _first_non_blank(self, *values: str | None) -> str | None:
        return next((v.strip() for v in values if v and v.strip()), None)

    def resolved_base_url(self) -> str:
        defaults = {
            LlmProvider.OLLAMA: "http://localhost:11434",
            LlmProvider.OPENAI: "https://api.openai.com/v1",
            LlmProvider.AZURE_OPENAI: self._env("AZURE_OPENAI_ENDPOINT") or "",
            LlmProvider.ANTHROPIC: "https://api.anthropic.com",
            LlmProvider.CUSTOM: "",
        }
        value = self._first_non_blank(
            self.base_url, self._env("LLM_BASE_URL"), self._provider_env("BASE_URL"),
            defaults[self.provider()],
        )
        return (value or "").rstrip("/")

    def resolved_model(self) -> str:
        defaults = {
            LlmProvider.OLLAMA: "llama3.1",
            LlmProvider.OPENAI: "gpt-4o-mini",
            LlmProvider.AZURE_OPENAI: self._env("AZURE_OPENAI_DEPLOYMENT") or "gpt-4o-mini",
            LlmProvider.ANTHROPIC: "claude-3-5-sonnet-latest",
            LlmProvider.CUSTOM: "",
        }
        return (
            self._first_non_blank(
                self.model, self._env("LLM_MODEL"), self._provider_env("MODEL"),
                defaults[self.provider()],
            )
            or ""
        )

    def resolved_api_key(self) -> str:
        provider_key_env = {
            LlmProvider.OPENAI: "OPENAI_API_KEY",
            LlmProvider.AZURE_OPENAI: "AZURE_OPENAI_API_KEY",
            LlmProvider.ANTHROPIC: "ANTHROPIC_API_KEY",
        }.get(self.provider())
        return (
            self._first_non_blank(
                self.api_key, self._env("LLM_API_KEY"),
                self._env(provider_key_env) if provider_key_env else None,
            )
            or ""
        )

    # -- persistence --------------------------------------------------------- #
    @staticmethod
    def default_location() -> Path:
        return Path.home() / ".taskmanager" / "config.json"

    @classmethod
    def load(cls, path: Path | None = None) -> Settings:
        target = path or cls.default_location()
        if target.is_file():
            try:
                return cls.model_validate(json.loads(target.read_text(encoding="utf-8")))
            except (OSError, ValueError) as exc:
                logger.warning("Could not read settings; using defaults", extra={"error": str(exc)})
        return cls()

    def save(self, path: Path | None = None) -> Path:
        """Atomically persist settings with owner-only permissions (secrets)."""
        target = path or self.default_location()
        target.parent.mkdir(parents=True, exist_ok=True)
        descriptor, temp_name = tempfile.mkstemp(
            prefix=f".{target.stem}_", suffix=".json", dir=str(target.parent)
        )
        os.close(descriptor)
        temp = Path(temp_name)
        try:
            temp.write_text(
                json.dumps(self.model_dump_json_compatible(), indent=2), encoding="utf-8"
            )
            try:
                temp.chmod(0o600)  # harmless on Windows, critical on POSIX
            except OSError:  # pragma: no cover - platform dependent
                pass
            os.replace(temp, target)
        finally:
            temp.unlink(missing_ok=True)
        logger.info("Saved settings", extra={"path": str(target)})
        return target

    # -- overlay ------------------------------------------------------------- #
    def apply_to(self, config: AppConfig, output_path: Path | None = None) -> AppConfig:
        """Overlay persisted settings onto a validated YAML configuration."""
        provider = self.provider().value.replace("azure_openai", "azure")
        config.llm.enabled = self.llm_enabled
        config.llm.provider = provider  # type: ignore[assignment]
        config.llm.model = self.resolved_model()
        config.llm.base_url = self.resolved_base_url() or None
        config.llm.api_key = self.resolved_api_key() or None
        config.llm.api_version = self.api_version if provider == "azure" else None
        config.llm.temperature = self.temperature
        config.llm.max_tokens = self.max_tokens
        config.llm.timeout = self.request_timeout_seconds
        if self.ppt_template_path and Path(self.ppt_template_path).is_file():
            config.output.pptx_template_path = Path(self.ppt_template_path).resolve()
        if output_path is not None:
            config.output.pptx_path = output_path
        elif self.output_directory:
            directory = Path(self.output_directory)
            if not directory.is_absolute():
                directory = Path.cwd() / directory
            config.output.pptx_path = directory / "task-report.pptx"
        return config

    def test_connection(self) -> tuple[bool, str]:
        """Verify the configured provider with a minimal completion request."""
        from src.llm_service import LLMService
        from src.models import LLMConfig

        provider = self.provider().value.replace("azure_openai", "azure")
        config = LLMConfig(
            enabled=True,
            provider=provider,  # type: ignore[arg-type]
            model=self.resolved_model(),
            base_url=self.resolved_base_url() or None,
            api_key=self.resolved_api_key() or None,
            api_version=self.api_version if provider == "azure" else None,
            temperature=self.temperature,
            max_tokens=8,
            timeout=min(self.request_timeout_seconds, 15),
            retries=0,
            cache_enabled=False,
            response_format="none",
        )
        try:
            LLMService(config).ping()
        except Exception as exc:
            return False, str(exc)
        return True, f"Connected via {self.provider().label} using {self.resolved_model()}"

    def detect_models(self, timeout: float | None = None) -> list[str]:
        """List models offered by the configured provider (``Detect models``)."""
        provider = self.provider()
        base = self.resolved_base_url()
        if not base:
            return []
        key = self.resolved_api_key()
        headers = {"Accept": "application/json"}
        if provider is LlmProvider.OLLAMA:
            url, path = f"{base}/api/tags", ("models", "name")
        elif provider is LlmProvider.ANTHROPIC:
            url, path = f"{base}/v1/models", ("data", "id")
            headers["x-api-key"] = key
            headers["anthropic-version"] = "2023-06-01"
        elif provider is LlmProvider.AZURE_OPENAI:
            return []  # Azure exposes deployments, not a model list
        else:
            url, path = f"{base}/models", ("data", "id")
            if key:
                headers["Authorization"] = f"Bearer {key}"
        request = urllib.request.Request(url, headers=headers)
        try:
            with urllib.request.urlopen(
                request, timeout=timeout or self.request_timeout_seconds
            ) as response:
                payload = json.loads(response.read().decode("utf-8"))
        except (urllib.error.URLError, OSError, ValueError) as exc:
            raise SettingsError(f"Model detection failed: {exc}") from exc
        items = payload.get(path[0], []) if isinstance(payload, dict) else []
        if not isinstance(items, list):
            items = []
        return sorted(
            {
                str(item[path[1]])
                for item in items
                if isinstance(item, dict) and item.get(path[1])
            }
        )
