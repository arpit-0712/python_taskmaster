"""Application service shared by the web API.

The CLI remains the batch controller; this service exposes the same pipeline as a
reusable function so the React UI can trigger validation and generation over HTTP
without duplicating ingestion, gating, LLM or deck-building logic.
"""

from __future__ import annotations

import uuid
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

from src.cli import _config_summary as config_summary
from src.cli import _generated_at
from src.cli import _summary_payload as summary_payload
from src.excel_repository import ExcelRepository
from src.llm_service import LLMService
from src.models import AppConfig, ExecutiveSummary, evaluate_quality_gate
from src.ppt_service import PPTService


class QualityGateError(RuntimeError):
    """Raised when source data exceeds configured quality thresholds."""

    def __init__(self, violations: list[str]) -> None:
        super().__init__("; ".join(violations))
        self.violations = violations


class NoTasksError(RuntimeError):
    """Raised when the workbook yields no usable tasks."""


@dataclass(frozen=True)
class ReportOptions:
    """User-selectable overrides from the web form."""

    sprint: str | None = None
    start_date: date | None = None
    end_date: date | None = None
    as_of: date | None = None
    llm_enabled: bool | None = None


def apply_options(config: AppConfig, options: ReportOptions) -> None:
    if options.sprint is not None:
        config.filters.sprint = options.sprint or None
    if options.start_date is not None:
        config.filters.start_date = options.start_date
    if options.end_date is not None:
        config.filters.end_date = options.end_date
    if options.as_of is not None:
        config.runtime.as_of = options.as_of
        if config.filters.end_date is None:
            config.filters.end_date = options.as_of
    if options.llm_enabled is not None:
        config.llm.enabled = options.llm_enabled
    config.validate_logical()


def new_run_id() -> str:
    return uuid.uuid4().hex[:10]


def _issues_payload(quality: Any) -> list[dict[str, Any]]:
    return [
        {
            "code": issue.code,
            "severity": issue.severity,
            "developer": issue.developer,
            "task": issue.task,
            "message": issue.message,
            "source_row": issue.source_row,
        }
        for issue in quality.issues
    ]


def _prepare(config: AppConfig, run_id: str) -> tuple[list[Any], ExecutiveSummary, list[str], dict[str, Any], Any]:
    ingestion = ExcelRepository(config).load(as_of=config.runtime.as_of)
    tasks = list(ingestion.tasks)
    executive = ExecutiveSummary.from_tasks(
        tasks,
        config.filters.sprint or "All Sprints",
        quality=ingestion.quality,
        generated_at=_generated_at(config),
    )
    violations = evaluate_quality_gate(ingestion.quality, config.quality)
    gate = {
        "passed": not violations,
        "violations": violations,
        "ignored": False,
        "blocking": bool(violations),
    }
    return tasks, executive, violations, gate, ingestion.quality


def describe_config(config: AppConfig, run_id: str | None = None) -> dict[str, Any]:
    return config_summary(config, run_id or new_run_id())


def validate(config: AppConfig, options: ReportOptions) -> dict[str, Any]:
    """Run ingestion + gating only; never calls an LLM or writes a deck."""
    apply_options(config, options)
    run_id = new_run_id()
    tasks, executive, violations, gate, quality = _prepare(config, run_id)
    payload = summary_payload(config, executive, quality, run_id, {}, gate)
    payload["data_quality"]["issues"] = _issues_payload(quality)
    payload["status"] = "failed" if violations else "valid"
    payload["task_count"] = len(tasks)
    return payload


def summarize(
    config: AppConfig, options: ReportOptions, developers: list[str] | None = None
) -> dict[str, Any]:
    """Generate per-developer narratives only (web UI's 'Summarize selected')."""
    apply_options(config, options)
    run_id = new_run_id()
    _, executive, _, gate, _ = _prepare(config, run_id)
    selected = set(developers or [r.developer for r in executive.developers])
    rollups = [r for r in executive.developers if r.developer in selected]
    tasks = list(ExcelRepository(config).load(as_of=config.runtime.as_of).tasks)
    llm_service = LLMService(config.llm)
    items = [
        (rollup.developer, [t for t in tasks if t.developer == rollup.developer], rollup)
        for rollup in rollups
    ]
    results = llm_service.generate_many(items)
    return {
        "run_id": run_id,
        "quality_gate": gate,
        "summaries": {
            developer: {
                "executive_summary": result.insights.executive_summary,
                "highlights": result.insights.highlights,
                "blockers_risks": result.insights.blockers_risks,
                "cached": result.cached,
                "usage": vars(result.usage) if result.usage else None,
            }
            for developer, result in results.items()
        },
    }


def generate(
    config: AppConfig, options: ReportOptions, ignore_quality_gate: bool = False
) -> dict[str, Any]:
    """Run the full pipeline and write the deck to ``config.output.pptx_path``."""
    apply_options(config, options)
    run_id = new_run_id()
    tasks, executive, violations, gate, quality = _prepare(config, run_id)
    if not tasks:
        raise NoTasksError("The workbook contains no usable tasks")
    if violations and not ignore_quality_gate:
        raise QualityGateError(violations)
    if violations:
        gate["ignored"] = True

    llm_service = LLMService(config.llm)
    items = [
        (rollup.developer, [t for t in tasks if t.developer == rollup.developer], rollup)
        for rollup in executive.developers
    ]
    insights = llm_service.generate_many(items)

    deck: Path = PPTService(config).build(
        tasks=tasks,
        executive=executive,
        insights=insights,
        quality=quality,
        output_path=config.output.pptx_path,
        run_id=run_id,
        template_path=config.output.pptx_template_path,
    )

    payload = summary_payload(config, executive, quality, run_id, insights, gate)
    payload["data_quality"]["issues"] = _issues_payload(quality)
    payload["status"] = "generated"
    payload["output"] = str(deck)
    return payload
