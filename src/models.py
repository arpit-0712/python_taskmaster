"""Domain models and configuration schema for the sprint reporting app.

This module is the Java ``Model`` layer equivalent. Pydantic v2 validates
external configuration and LLM structured output; frozen dataclasses model
immutable domain records.
"""

from __future__ import annotations

import logging
import os
import re
from dataclasses import dataclass, field
from datetime import UTC, date, datetime
from enum import Enum
from pathlib import Path
from typing import Any, Literal

import yaml
from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator

logger = logging.getLogger(__name__)


# --------------------------------------------------------------------------- #
# Enumerations
# --------------------------------------------------------------------------- #
class SprintStatus(str, Enum):
    """Normalized task status values (equivalent to Java enum)."""

    TO_DO = "To Do"
    IN_PROGRESS = "In-progress"
    DONE = "Done"
    BLOCKED = "Blocked"

    @classmethod
    def normalize(cls, raw: Any) -> SprintStatus:
        """Map messy spreadsheet values to a canonical status.

        Unknown / blank values degrade gracefully to ``TO_DO`` so a single bad
        cell never aborts ingestion.
        """
        if raw is None:
            return cls.TO_DO
        token = str(raw).strip().lower().replace("_", "-").replace(" ", "-")
        aliases = {
            "to-do": cls.TO_DO,
            "todo": cls.TO_DO,
            "not-started": cls.TO_DO,
            "open": cls.TO_DO,
            "in-progress": cls.IN_PROGRESS,
            "inprogress": cls.IN_PROGRESS,
            "wip": cls.IN_PROGRESS,
            "doing": cls.IN_PROGRESS,
            "done": cls.DONE,
            "completed": cls.DONE,
            "complete": cls.DONE,
            "closed": cls.DONE,
            "blocked": cls.BLOCKED,
            "impeded": cls.BLOCKED,
        }
        return aliases.get(token, cls.TO_DO)

    @classmethod
    def is_known(cls, raw: Any) -> bool:
        if raw is None:
            return True
        token = str(raw).strip().lower().replace("_", "-").replace(" ", "-")
        known = {
            "to-do", "todo", "not-started", "open", "in-progress", "inprogress",
            "wip", "doing", "done", "completed", "complete", "closed",
            "blocked", "impeded",
        }
        return token in known

    @property
    def is_done(self) -> bool:
        return self is SprintStatus.DONE


# --------------------------------------------------------------------------- #
# Configuration models (Pydantic)
# --------------------------------------------------------------------------- #
class InputConfig(BaseModel):
    model_config = ConfigDict(extra="forbid")

    excel_path: Path
    sheet_name: str | int = 0
    header_row: int = Field(default=0, ge=0)
    day_first: bool = True  # interpret ambiguous dd/mm vs mm/dd as day-first


class OutputConfig(BaseModel):
    model_config = ConfigDict(extra="forbid")

    pptx_path: Path
    pptx_template_path: Path | None = None
    overwrite: bool = True


class FiltersConfig(BaseModel):
    model_config = ConfigDict(extra="forbid")

    sprint: str | None = None
    start_date: date | None = None
    end_date: date | None = None


class LLMConfig(BaseModel):
    model_config = ConfigDict(extra="forbid")

    enabled: bool = True
    provider: Literal["openai", "anthropic", "ollama", "azure", "custom"] = "openai"
    model: str = "gpt-4o-mini"
    base_url: str | None = None
    api_key_env: str | None = "OPENAI_API_KEY"
    api_key: str | None = None  # explicit key from persisted settings (never logged)
    api_version: str | None = None
    temperature: float = Field(default=0.2, ge=0.0, le=2.0)
    top_p: float = Field(default=1.0, ge=0.0, le=1.0)
    max_tokens: int = Field(default=800, ge=1, le=16384)
    seed: int | None = None
    timeout: int = Field(default=30, gt=0)
    retries: int = Field(default=3, ge=0, le=10)
    response_format: Literal["json_schema", "json_object", "none"] = "json_schema"
    cache_enabled: bool = True
    cache_dir: Path | None = None
    cache_ttl_seconds: int | None = Field(default=None, ge=0)
    concurrency: int = Field(default=4, ge=1, le=16)
    rpm: int = Field(default=60, ge=1)

    @model_validator(mode="after")
    def _defaults_by_provider(self) -> LLMConfig:
        if self.provider == "ollama" and not self.base_url:
            self.base_url = "http://localhost:11434"
        if self.provider == "azure" and not self.api_version:
            self.api_version = "2024-06-01"
        return self


class QualityConfig(BaseModel):
    """Thresholds that can fail a build when source data is too dirty."""

    model_config = ConfigDict(extra="forbid")

    gate_enabled: bool = True
    max_error_issues: int = Field(default=0, ge=0)
    max_skipped_rows: int = Field(default=0, ge=0)
    max_warning_issues: int | None = Field(default=None, ge=0)


class RuntimeConfig(BaseModel):
    model_config = ConfigDict(extra="forbid")

    timezone: str = "UTC"
    as_of: date | None = None
    profile: str | None = None


class LoggingConfig(BaseModel):
    model_config = ConfigDict(extra="forbid")

    level: str = "INFO"
    format: Literal["json", "console"] = "console"
    file_path: Path | None = None
    max_bytes: int = Field(default=10 * 1024 * 1024, gt=0)
    backup_count: int = Field(default=5, ge=0)

    @field_validator("level")
    @classmethod
    def _check_level(cls, value: str) -> str:
        level = value.upper()
        valid = {"CRITICAL", "ERROR", "WARNING", "INFO", "DEBUG", "NOTSET"}
        if level not in valid:
            raise ValueError(f"Invalid logging level: {value}")
        return level


class RetentionConfig(BaseModel):
    """Workspace retention policy for the web API."""

    max_reports: int = Field(default=50, ge=1)
    ttl_days: int = Field(default=7, ge=1)


class AppConfig(BaseModel):
    """Root configuration object, validated on load."""

    model_config = ConfigDict(extra="forbid")

    input: InputConfig
    output: OutputConfig
    filters: FiltersConfig = Field(default_factory=FiltersConfig)
    llm: LLMConfig = Field(default_factory=LLMConfig)
    quality: QualityConfig = Field(default_factory=QualityConfig)
    runtime: RuntimeConfig = Field(default_factory=RuntimeConfig)
    retention: RetentionConfig = Field(default_factory=RetentionConfig)
    logging: LoggingConfig = Field(default_factory=LoggingConfig)

    @classmethod
    def from_yaml(
        cls,
        path: str | Path,
        profile: str | None = None,
        overrides: dict[str, Any] | None = None,
    ) -> AppConfig:
        """Load, interpolate, overlay and validate ``config.yaml``.

        Precedence: base YAML < ``config.<profile>.yaml`` < ``SPRINT_*`` env
        vars < explicit ``overrides``. Relative paths resolve against the base
        config file's directory (Spring ``@ConfigurationProperties`` equivalent).
        """
        config_path = Path(path).expanduser().resolve()
        if not config_path.is_file():
            raise FileNotFoundError(f"Configuration file not found: {config_path}")
        with config_path.open("r", encoding="utf-8") as handle:
            raw = yaml.safe_load(handle) or {}

        raw = _interpolate_env(raw)
        env_profile = None
        for env_key, env_value in os.environ.items():
            if env_key == f"{_OVERRIDE_PREFIX}RUNTIME__PROFILE":
                try:
                    env_profile = yaml.safe_load(env_value)
                except yaml.YAMLError:
                    env_profile = env_value
        effective_profile = profile or env_profile or (raw.get("runtime") or {}).get("profile")
        if effective_profile:
            overlay_path = config_path.with_name(f"config.{effective_profile}.yaml")
            if overlay_path.is_file():
                with overlay_path.open("r", encoding="utf-8") as handle:
                    raw = _deep_merge(raw, yaml.safe_load(handle) or {})
                logger.info("Applied config profile", extra={"profile": effective_profile})
            else:
                logger.warning("Config profile file not found", extra={"path": str(overlay_path)})
            raw.setdefault("runtime", {})["profile"] = effective_profile

        _apply_env_overrides(raw)
        if overrides:
            raw = _deep_merge(raw, overrides)

        cfg = cls.model_validate(raw)
        base = config_path.parent
        cfg.input.excel_path = _resolve(cfg.input.excel_path, base)
        cfg.output.pptx_path = _resolve(cfg.output.pptx_path, base)
        if cfg.output.pptx_template_path is not None:
            cfg.output.pptx_template_path = _resolve(cfg.output.pptx_template_path, base)
        if cfg.logging.file_path is not None:
            cfg.logging.file_path = _resolve(cfg.logging.file_path, base)
        if cfg.llm.cache_dir is not None:
            cfg.llm.cache_dir = _resolve(cfg.llm.cache_dir, base)
        cfg.validate_logical()
        return cfg

    def validate_logical(self) -> None:
        f = self.filters
        if f.start_date and f.end_date and f.start_date > f.end_date:
            raise ValueError("filters.start_date must be <= filters.end_date")
        if not self.input.excel_path.is_file():
            raise FileNotFoundError(f"Excel input file not found: {self.input.excel_path}")
        if self.output.pptx_template_path is not None and not self.output.pptx_template_path.is_file():
            logger.warning(
                "Template not found; blank presentation will be used",
                extra={"path": str(self.output.pptx_template_path)},
            )
            self.output.pptx_template_path = None
        parent = self.output.pptx_path.parent
        parent.mkdir(parents=True, exist_ok=True)
        if not os.access(parent, os.W_OK):
            raise PermissionError(f"Output directory is not writable: {parent}")
        if self.output.pptx_path.exists() and not self.output.overwrite:
            raise FileExistsError(f"Output already exists: {self.output.pptx_path}")
        try:
            from zoneinfo import ZoneInfo

            ZoneInfo(self.runtime.timezone)
        except Exception as exc:
            raise ValueError(f"Invalid runtime.timezone: {self.runtime.timezone}") from exc


_ENV_PATTERN = re.compile(r"\$\{([A-Za-z_][A-Za-z0-9_]*)(?::-([^}]*))?\}")
_OVERRIDE_PREFIX = "SPRINT_"


def _interpolate_env(node: Any) -> Any:
    if isinstance(node, dict):
        return {key: _interpolate_env(value) for key, value in node.items()}
    if isinstance(node, list):
        return [_interpolate_env(item) for item in node]
    if isinstance(node, str):
        def replace(match: re.Match[str]) -> str:
            value = os.environ.get(match.group(1))
            if value is None:
                if match.group(2) is None:
                    raise ValueError(f"Environment variable not set: {match.group(1)}")
                return match.group(2)
            return value
        return _ENV_PATTERN.sub(replace, node)
    return node


def _deep_merge(base: dict[str, Any], overlay: dict[str, Any]) -> dict[str, Any]:
    merged = dict(base)
    for key, value in overlay.items():
        if isinstance(value, dict) and isinstance(merged.get(key), dict):
            merged[key] = _deep_merge(merged[key], value)
        else:
            merged[key] = value
    return merged


def _apply_env_overrides(raw: dict[str, Any]) -> None:
    """Apply ``SPRINT_SECTION__KEY`` environment variables (12-factor style)."""
    sections = set(raw)
    for env_key, env_value in os.environ.items():
        if not env_key.startswith(_OVERRIDE_PREFIX):
            continue
        parts = env_key[len(_OVERRIDE_PREFIX):].lower().split("__")
        if len(parts) != 2 or parts[0] not in sections:
            continue
        node = raw.setdefault(parts[0], {})
        if not isinstance(node, dict):
            continue
        try:
            parsed = yaml.safe_load(env_value)
        except yaml.YAMLError:
            parsed = env_value
        node[parts[1]] = parsed


def _resolve(value: Path, base: Path) -> Path:
    return value if value.is_absolute() else (base / value).resolve()


# --------------------------------------------------------------------------- #
# Data quality
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class DataQualityIssue:
    code: str
    severity: Literal["warning", "error"]
    developer: str
    task: str
    message: str
    source_row: int | None = None


@dataclass
class DataQualityReport:
    issues: list[DataQualityIssue] = field(default_factory=list)
    source_rows: int = 0
    skipped_rows: int = 0

    def add(self, issue: DataQualityIssue) -> None:
        self.issues.append(issue)

    def counts_by_code(self) -> dict[str, int]:
        counts: dict[str, int] = {}
        for issue in self.issues:
            counts[issue.code] = counts.get(issue.code, 0) + 1
        return dict(sorted(counts.items()))

    @property
    def error_count(self) -> int:
        return sum(1 for issue in self.issues if issue.severity == "error")

    @property
    def warning_count(self) -> int:
        return sum(1 for issue in self.issues if issue.severity == "warning")


def evaluate_quality_gate(
    quality: DataQualityReport, config: QualityConfig
) -> list[str]:
    """Return human-readable violations; an empty list means the gate passes."""
    if not config.gate_enabled:
        return []
    violations: list[str] = []
    if quality.error_count > config.max_error_issues:
        violations.append(
            f"error issues {quality.error_count} exceed limit {config.max_error_issues}"
        )
    if quality.skipped_rows > config.max_skipped_rows:
        violations.append(
            f"skipped rows {quality.skipped_rows} exceed limit {config.max_skipped_rows}"
        )
    if config.max_warning_issues is not None and quality.warning_count > config.max_warning_issues:
        violations.append(
            f"warning issues {quality.warning_count} exceed limit {config.max_warning_issues}"
        )
    return violations


# --------------------------------------------------------------------------- #
# Domain records (dataclasses)
# --------------------------------------------------------------------------- #
@dataclass(frozen=True)
class Task:
    """A single validated task row."""

    developer: str
    task: str
    sprint: str
    status: SprintStatus
    assigned_date: date | None
    start_date: date | None
    end_date: date | None
    estimate_hours: float | None = None
    story_points: float | None = None
    remaining_hours: float | None = None
    time_spent: dict[date, float] = field(default_factory=dict)

    def __post_init__(self) -> None:
        if self.start_date and self.end_date and self.end_date < self.start_date:
            raise ValueError(
                f"end_date ({self.end_date}) precedes start_date ({self.start_date})"
            )
        if any(hours < 0 for hours in self.time_spent.values()):
            raise ValueError("time_spent contains negative hours")
        for name in ("estimate_hours", "story_points", "remaining_hours"):
            value = getattr(self, name)
            if value is not None and value < 0:
                raise ValueError(f"{name} must be non-negative")

    @property
    def total_hours(self) -> float:
        return round(sum(self.time_spent.values()), 4)

    @property
    def completed(self) -> bool:
        return self.status.is_done

    @property
    def remaining_effort(self) -> float | None:
        """Explicit remaining estimate, else estimate minus logged effort."""
        if self.remaining_hours is not None:
            return round(max(0.0, self.remaining_hours), 4)
        if self.estimate_hours is not None:
            return round(max(0.0, self.estimate_hours - self.total_hours), 4)
        return None

    @property
    def active_days(self) -> int:
        return len(self.time_spent)

    @property
    def velocity_hours_per_day(self) -> float | None:
        if not self.active_days:
            return None
        return round(self.total_hours / self.active_days, 2)


@dataclass(frozen=True)
class DeveloperRollup:
    """Per-developer aggregate shown on the executive slide."""

    developer: str
    total_tasks: int
    done_tasks: int
    blocked_tasks: int
    completion_rate: float
    total_hours: float
    estimate_hours: float
    remaining_hours: float
    velocity_hours_per_day: float
    issues: int = 0

    @classmethod
    def from_tasks(
        cls, developer: str, tasks: list[Task], issues: int = 0
    ) -> DeveloperRollup:
        total = len(tasks)
        done = sum(1 for t in tasks if t.status.is_done)
        blocked = sum(1 for t in tasks if t.status is SprintStatus.BLOCKED)
        estimates = [t.estimate_hours for t in tasks if t.estimate_hours is not None]
        remaining = [t.remaining_effort for t in tasks if t.remaining_effort is not None]
        velocities = [t.velocity_hours_per_day for t in tasks if t.velocity_hours_per_day is not None]
        return cls(
            developer=developer,
            total_tasks=total,
            done_tasks=done,
            blocked_tasks=blocked,
            completion_rate=round(done / total, 4) if total else 0.0,
            total_hours=round(sum(t.total_hours for t in tasks), 2),
            estimate_hours=round(sum(estimates), 2),
            remaining_hours=round(sum(remaining), 2),
            velocity_hours_per_day=round(sum(velocities) / len(velocities), 2) if velocities else 0.0,
            issues=issues,
        )


@dataclass(frozen=True)
class ExecutiveSummary:
    """Deck-wide aggregates."""

    total_tasks: int
    done_tasks: int
    blocked_tasks: int
    completion_rate: float
    total_hours: float
    total_estimate_hours: float
    total_remaining_hours: float
    average_velocity: float
    developers: tuple[DeveloperRollup, ...]
    sprint: str
    generated_at: datetime
    quality_counts: dict[str, int]
    skipped_rows: int

    @classmethod
    def from_sprints(
        cls,
        tasks: list[Task],
        quality: DataQualityReport | None = None,
        generated_at: datetime | None = None,
    ) -> list[ExecutiveSummary]:
        """One executive summary per sprint present in the workbook."""
        groups: dict[str, list[Task]] = {}
        for task in tasks:
            groups.setdefault(task.sprint, []).append(task)
        if not groups:
            return [cls.from_tasks([], "All Sprints", quality, generated_at)]
        return [
            cls.from_tasks(group, name, quality, generated_at)
            for name, group in sorted(groups.items())
        ]

    @classmethod
    def from_tasks(
        cls,
        tasks: list[Task],
        sprint: str = "All Sprints",
        quality: DataQualityReport | None = None,
        generated_at: datetime | None = None,
    ) -> ExecutiveSummary:
        quality = quality or DataQualityReport()
        total = len(tasks)
        done = sum(1 for t in tasks if t.status.is_done)
        blocked = sum(1 for t in tasks if t.status is SprintStatus.BLOCKED)
        by_dev: dict[str, list[Task]] = {}
        for task in tasks:
            by_dev.setdefault(task.developer, []).append(task)
        issues_by_dev: dict[str, int] = {}
        for issue in quality.issues:
            issues_by_dev[issue.developer] = issues_by_dev.get(issue.developer, 0) + 1
        rollups = tuple(
            DeveloperRollup.from_tasks(dev, dev_tasks, issues_by_dev.get(dev, 0))
            for dev, dev_tasks in sorted(by_dev.items())
        )
        estimates = [t.estimate_hours for t in tasks if t.estimate_hours is not None]
        remaining = [t.remaining_effort for t in tasks if t.remaining_effort is not None]
        velocities = [t.velocity_hours_per_day for t in tasks if t.velocity_hours_per_day is not None]
        return cls(
            total_tasks=total,
            done_tasks=done,
            blocked_tasks=blocked,
            completion_rate=round(done / total, 4) if total else 0.0,
            total_hours=round(sum(t.total_hours for t in tasks), 2),
            total_estimate_hours=round(sum(estimates), 2),
            total_remaining_hours=round(sum(remaining), 2),
            average_velocity=round(sum(velocities) / len(velocities), 2) if velocities else 0.0,
            developers=rollups,
            sprint=sprint,
            generated_at=generated_at or datetime.now(UTC),
            quality_counts=quality.counts_by_code(),
            skipped_rows=quality.skipped_rows,
        )


@dataclass(frozen=True)
class IngestionResult:
    """Output of the repository: tasks plus a data-quality audit trail."""

    tasks: tuple[Task, ...]
    quality: DataQualityReport
    schema: dict[str, str]


# --------------------------------------------------------------------------- #
# LLM structured output
# --------------------------------------------------------------------------- #
class LLMInsights(BaseModel):
    """Structured narrative returned by the LLM layer."""

    model_config = ConfigDict(extra="ignore")

    executive_summary: str = Field(
        ..., description="Exactly two sentences summarizing the developer's sprint."
    )
    highlights: list[str] = Field(default_factory=list)
    blockers_risks: list[str] = Field(default_factory=list)

    @field_validator("executive_summary")
    @classmethod
    def _validate_summary(cls, value: str) -> str:
        text = value.strip()
        if not text:
            raise ValueError("executive_summary must not be empty")
        sentences = [part for part in re.split(r"(?<=[.!?])\s+", text) if part.strip()]
        if len(sentences) != 2:
            raise ValueError(
                f"executive_summary must be exactly two sentences, got {len(sentences)}"
            )
        return text

    @classmethod
    def fallback(cls, developer: str, rollup: DeveloperRollup) -> LLMInsights:
        """Deterministic offline summary when the LLM is unavailable."""
        summary = (
            f"{developer} worked on {rollup.total_tasks} task(s) this sprint with "
            f"{rollup.completion_rate:.0%} completed. "
            f"{rollup.blocked_tasks} task(s) are currently blocked."
        )
        highlights = [f"Completed {rollup.done_tasks} of {rollup.total_tasks} tasks."]
        if rollup.remaining_hours:
            highlights.append(f"{rollup.remaining_hours:.1f}h of estimated effort remains.")
        blockers = (
            [f"{rollup.blocked_tasks} blocked task(s) require attention."]
            if rollup.blocked_tasks
            else ["No blockers reported."]
        )
        return cls(
            executive_summary=summary,
            highlights=highlights,
            blockers_risks=blockers,
        )


@dataclass(frozen=True)
class TokenUsage:
    prompt_tokens: int = 0
    completion_tokens: int = 0
    total_tokens: int = 0
    estimated_cost_usd: float = 0.0


@dataclass(frozen=True)
class LLMResult:
    insights: LLMInsights
    cached: bool = False
    usage: TokenUsage | None = None
