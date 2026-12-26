"""Command-line entry point (Controller layer).

Usage:
    sprint-report --config config.yaml
    sprint-report --config config.yaml --as-of 2026-06-30 --json
    sprint-report --config config.yaml --validate-config
    sprint-report --config config.yaml --dry-run --verbose
    sprint-report --export tasks.xlsx [report.pptx] [--template t.pptx] [--no-llm]
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import sys
import uuid
from collections.abc import Iterator
from contextlib import contextmanager
from datetime import date, datetime, time
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

from src import __version__
from src.excel_repository import ExcelRepository
from src.llm_service import LLMService
from src.logging_config import reset_run_id, set_run_id, setup_logging
from src.models import (
    AppConfig,
    DataQualityReport,
    ExecutiveSummary,
    LoggingConfig,
    evaluate_quality_gate,
)
from src.ppt_service import PPTService
from src.settings_service import Settings, SettingsError

logger = logging.getLogger(__name__)
ROOT_DIR = Path(__file__).resolve().parents[1]
DEFAULT_CONFIG = ROOT_DIR / "config.yaml"


class OutputLocked(RuntimeError):
    """Another report process is already writing the same output."""


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="sprint-report",
        description="Generate a sprint report deck with rollups and LLM insights.",
    )
    parser.add_argument("--version", action="version", version=f"sprint-report {__version__}")
    parser.add_argument("--config", help="Path to config.yaml (required unless --export)")
    parser.add_argument("--export", action="store_true", help="Headless one-shot export")
    parser.add_argument("export_args", nargs="*", help="[input.xlsx] [output.pptx] for --export")
    parser.add_argument("--template", help="Reference .pptx for --export")
    parser.add_argument("--no-llm", action="store_true", help="Disable LLM for --export")
    parser.add_argument("--profile", help="Load config.<profile>.yaml overlay")
    parser.add_argument("--start-date", help="Override filters.start_date (YYYY-MM-DD)")
    parser.add_argument("--end-date", help="Override filters.end_date (YYYY-MM-DD)")
    parser.add_argument("--sprint", help="Override filters.sprint")
    parser.add_argument("--as-of", help="Deterministic reporting date (YYYY-MM-DD)")
    parser.add_argument("--output", help="Override output.pptx_path")
    parser.add_argument("--dry-run", action="store_true", help="Validate and summarize only")
    parser.add_argument("--validate-config", action="store_true", help="Validate config and exit")
    parser.add_argument("--json", action="store_true", help="Emit machine-readable JSON on stdout")
    parser.add_argument(
        "--ignore-quality-gate", action="store_true", help="Build even if quality thresholds are exceeded"
    )
    parser.add_argument("--verbose", action="store_true", help="Set logging level to DEBUG")
    return parser.parse_args(argv)


def _parse_iso(value: str, flag: str) -> date:
    try:
        return date.fromisoformat(value)
    except ValueError as exc:
        raise ValueError(f"{flag} must be YYYY-MM-DD, got {value!r}") from exc


def _build_overrides(args: argparse.Namespace) -> dict[str, Any]:
    overrides: dict[str, Any] = {}
    filters: dict[str, Any] = {}
    if args.start_date:
        filters["start_date"] = _parse_iso(args.start_date, "--start-date")
    if args.end_date:
        filters["end_date"] = _parse_iso(args.end_date, "--end-date")
    if args.sprint:
        filters["sprint"] = args.sprint
    if filters:
        overrides["filters"] = filters

    runtime: dict[str, Any] = {}
    if args.as_of:
        runtime["as_of"] = _parse_iso(args.as_of, "--as-of")
    if args.profile:
        runtime["profile"] = args.profile
    if runtime:
        overrides["runtime"] = runtime

    if args.output:
        overrides["output"] = {"pptx_path": Path(args.output)}
    if args.verbose:
        overrides["logging"] = {"level": "DEBUG"}
    return overrides


def _process_start_time(pid: int) -> str | None:
    """Linux start tick for PID-reuse detection; ``None`` on other platforms."""
    try:
        stat = Path(f"/proc/{pid}/stat").read_text(encoding="ascii")
        return stat.rsplit(")", 1)[1].split()[19]
    except (OSError, IndexError, ValueError):
        return None


def _lock_owner(lock_path: Path) -> tuple[int | None, str | None, int | None, int | None]:
    """Read PID/start-tick/stat identity of a lock file."""
    try:
        stat = lock_path.stat()
        token = lock_path.read_text(encoding="ascii").strip()
        pid_str, _, start = token.partition(":")
        return int(pid_str), start or None, stat.st_ino, stat.st_mtime_ns
    except (OSError, ValueError):
        return None, None, None, None


def _pid_alive(pid: int, start: str | None = None) -> bool:
    if pid <= 0:
        return False
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True  # process exists but belongs to another user
    if start and (current := _process_start_time(pid)) is not None:
        return current == start
    return True


@contextmanager
def output_lock(path: Path) -> Iterator[Path]:
    """Exclusive lock with race-safe stale-lock recovery after a crashed run."""
    lock_path = path.with_name(path.name + ".lock")
    descriptor: int | None = None
    for _attempt in range(2):
        try:
            descriptor = os.open(lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            break
        except FileExistsError:
            owner, start, ino, mtime_ns = _lock_owner(lock_path)
            if owner is not None and _pid_alive(owner, start):
                raise OutputLocked(f"Another run owns lock: {lock_path} (PID {owner})")
            logger.warning(
                "Removing stale lock", extra={"lock": str(lock_path), "owner_pid": owner}
            )
            # Recheck identity before unlinking so we never delete a live lock
            # created by another process between our read and unlink.
            try:
                if _lock_owner(lock_path)[2:] != (ino, mtime_ns):
                    continue
                lock_path.unlink()
            except FileNotFoundError:
                continue
    if descriptor is None:
        raise OutputLocked(f"Could not acquire lock after retry: {lock_path}")

    try:
        pid = os.getpid()
        start = _process_start_time(pid)
        os.write(descriptor, f"{pid}:{start or ''}".encode("ascii"))
        yield lock_path
    finally:
        os.close(descriptor)
        lock_path.unlink(missing_ok=True)


def _emit_json(payload: dict[str, Any]) -> None:
    print(json.dumps(payload, indent=2, default=str))


def _generated_at(config: AppConfig) -> datetime:
    zone = ZoneInfo(config.runtime.timezone)
    if config.runtime.as_of:
        return datetime.combine(config.runtime.as_of, time.min, tzinfo=zone)
    return datetime.now(zone)


def _early_logging(path: Path) -> LoggingConfig:
    """Best-effort logging config so config-load warnings are formatted properly."""
    try:
        import yaml

        raw = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
        return LoggingConfig.model_validate(raw.get("logging") or {})
    except (OSError, ValueError):
        return LoggingConfig()


def run_export(args: argparse.Namespace) -> int:
    """Java-compatible headless export: --export <input.xlsx> [output.pptx]."""
    if not args.export_args:
        print(
            "Usage: --export <input.xlsx> [output.pptx] [--template t.pptx] [--no-llm]",
            file=sys.stderr,
        )
        return 2
    try:
        input_path = Path(args.export_args[0]).expanduser().resolve()
        output_path = (
            Path(args.export_args[1]).expanduser().resolve()
            if len(args.export_args) > 1
            else None
        )
        setup_logging(_early_logging(DEFAULT_CONFIG))
        overrides = _build_overrides(args)
        overrides.setdefault("input", {})["excel_path"] = input_path
        out_overrides = overrides.setdefault("output", {})
        if output_path:
            out_overrides["pptx_path"] = output_path
            out_overrides["overwrite"] = True
        if args.template:
            out_overrides["pptx_template_path"] = Path(args.template).expanduser().resolve()

        config = AppConfig.from_yaml(DEFAULT_CONFIG, profile=args.profile, overrides=overrides)
        settings = Settings.load()
        settings.apply_to(config, output_path)
        # CLI arguments take precedence over persisted settings.
        config.input.excel_path = input_path
        if out_overrides.get("pptx_template_path"):
            config.output.pptx_template_path = out_overrides["pptx_template_path"]
        if args.no_llm:
            config.llm.enabled = False
        config.validate_logical()

        if config.llm.enabled and not config.llm.model:
            try:
                detected = settings.detect_models()
                if detected:
                    config.llm.model = detected[0]
                    logger.info("Auto-detected LLM model", extra={"model": config.llm.model})
            except SettingsError as exc:
                logger.warning("LLM model auto-detection failed", extra={"error": str(exc)})

        run_id = uuid.uuid4().hex[:10]
        token = set_run_id(run_id)
        try:
            with output_lock(config.output.pptx_path):
                logger.info(
                    "Headless export",
                    extra={"input": str(input_path), "output": str(config.output.pptx_path)},
                )
                ingestion = ExcelRepository(config).load()
                tasks = list(ingestion.tasks)
                if not tasks:
                    logger.error("No tasks found in workbook")
                    return 1
                executive = ExecutiveSummary.from_tasks(
                    tasks,
                    config.filters.sprint or "All Sprints",
                    quality=ingestion.quality,
                    generated_at=_generated_at(config),
                )
                llm_service = LLMService(config.llm)
                items = [
                    (rollup.developer, [t for t in tasks if t.developer == rollup.developer], rollup)
                    for rollup in executive.developers
                ]
                insights = llm_service.generate_many(items)
                deck = PPTService(config).build(
                    tasks=tasks,
                    executive=executive,
                    insights=insights,
                    quality=ingestion.quality,
                    output_path=config.output.pptx_path,
                    run_id=run_id,
                    template_path=config.output.pptx_template_path,
                    sprint_summaries=ExecutiveSummary.from_sprints(
                        tasks, quality=ingestion.quality, generated_at=executive.generated_at
                    ),
                )
                if args.json:
                    _emit_json({
                        "status": "generated", "run_id": run_id,
                        "output": str(deck), "tasks": len(tasks),
                        "developers": len(executive.developers),
                    })
            logger.info(
                "Headless export complete",
                extra={"deck": str(deck), "tasks": len(tasks), "developers": len(executive.developers)},
            )
            return 0
        finally:
            reset_run_id(token)
    except OutputLocked as exc:
        print(f"Output locked: {exc}", file=sys.stderr)
        return 3
    except Exception as exc:
        print(f"Export failed: {exc}", file=sys.stderr)
        logger.exception("Headless export failed", extra={"error": str(exc)})
        return 1


def run(args: argparse.Namespace) -> int:
    if args.export:
        return run_export(args)
    if not args.config:
        print("--config is required unless --export is used", file=sys.stderr)
        return 2
    setup_logging(_early_logging(Path(args.config)))
    overrides = _build_overrides(args)
    config = AppConfig.from_yaml(args.config, profile=args.profile, overrides=overrides)
    setup_logging(config.logging)
    run_id = uuid.uuid4().hex[:10]
    token = set_run_id(run_id)

    try:
        if args.validate_config:
            _emit_json(_config_summary(config, run_id))
            return 0

        if config.runtime.as_of and config.filters.end_date is None:
            config.filters.end_date = config.runtime.as_of
        config.validate_logical()

        # Hold the output lock across ingestion, LLM calls and deck writing so
        # concurrent runs fail fast instead of duplicating the entire pipeline.
        with output_lock(config.output.pptx_path):
            logger.info(
                "Starting sprint report generation",
                extra={"dry_run": args.dry_run, "as_of": str(config.runtime.as_of), "run_id": run_id},
            )
            ingestion = ExcelRepository(config).load(as_of=config.runtime.as_of)
            tasks = list(ingestion.tasks)
            if not tasks:
                logger.error("No tasks found; nothing to report")
                return 2

            executive = ExecutiveSummary.from_tasks(
                tasks,
                config.filters.sprint or "All Sprints",
                quality=ingestion.quality,
                generated_at=_generated_at(config),
            )
            logger.info(
                "Aggregated tasks",
                extra={
                    "total": executive.total_tasks,
                    "done": executive.done_tasks,
                    "blocked": executive.blocked_tasks,
                    "developers": len(executive.developers),
                    "issues": len(ingestion.quality.issues),
                },
            )

            violations = evaluate_quality_gate(ingestion.quality, config.quality)
            gate = {
                "passed": not violations,
                "violations": violations,
                "ignored": bool(violations and args.ignore_quality_gate),
            }
            if violations:
                log = logger.warning if args.ignore_quality_gate else logger.error
                log(
                    "Data-quality gate reported violations",
                    extra={"violations": violations, "ignored": gate["ignored"]},
                )
            else:
                logger.debug("Data-quality gate passed")

            if args.dry_run:
                if args.json:
                    _emit_json(
                        _summary_payload(config, executive, ingestion.quality, run_id, {}, gate)
                    )
                else:
                    _print_dry_run(executive, ingestion.quality, violations)
                return 4 if violations and not args.ignore_quality_gate else 0

            if violations and not args.ignore_quality_gate:
                if args.json:
                    _emit_json(
                        _summary_payload(config, executive, ingestion.quality, run_id, {}, gate)
                    )
                return 4

            llm_service = LLMService(config.llm)
            items = [
                (rollup.developer, [t for t in tasks if t.developer == rollup.developer], rollup)
                for rollup in executive.developers
            ]
            insights = llm_service.generate_many(items)

            deck = PPTService(config).build(
                tasks=tasks,
                executive=executive,
                insights=insights,
                quality=ingestion.quality,
                output_path=config.output.pptx_path,
                run_id=run_id,
                template_path=config.output.pptx_template_path,
                sprint_summaries=ExecutiveSummary.from_sprints(
                    tasks, quality=ingestion.quality, generated_at=executive.generated_at
                ),
            )

        payload = _summary_payload(config, executive, ingestion.quality, run_id, insights, gate)
        payload["output"] = str(deck)
        if args.json:
            _emit_json(payload)
        logger.info("Sprint report complete", extra={"output": str(deck), "run_id": run_id})
        return 0
    except (OutputLocked, FileNotFoundError, ValueError, PermissionError, FileExistsError):
        raise
    except Exception as exc:
        logger.exception("Sprint report generation failed", extra={"error": str(exc)})
        if args.json:
            _emit_json({"status": "failed", "run_id": run_id, "error": str(exc)})
        else:
            print(f"Report failed: {exc}", file=sys.stderr)
        return 1
    finally:
        reset_run_id(token)


def _config_summary(config: AppConfig, run_id: str) -> dict[str, Any]:
    return {
        "status": "valid",
        "run_id": run_id,
        "config": {
            "excel_path": str(config.input.excel_path),
            "pptx_path": str(config.output.pptx_path),
            "template": str(config.output.pptx_template_path) if config.output.pptx_template_path else None,
            "overwrite": config.output.overwrite,
            "filters": {
                "sprint": config.filters.sprint,
                "start_date": str(config.filters.start_date) if config.filters.start_date else None,
                "end_date": str(config.filters.end_date) if config.filters.end_date else None,
            },
            "as_of": str(config.runtime.as_of) if config.runtime.as_of else None,
            "profile": config.runtime.profile,
            "timezone": config.runtime.timezone,
            "llm": {
                "enabled": config.llm.enabled,
                "provider": config.llm.provider,
                "model": config.llm.model,
                "response_format": config.llm.response_format,
                "cache_enabled": config.llm.cache_enabled,
                "cache_dir": str(config.llm.cache_dir) if config.llm.cache_dir else None,
                "cache_ttl_seconds": config.llm.cache_ttl_seconds,
                "concurrency": config.llm.concurrency,
            },
            "quality": {
                "gate_enabled": config.quality.gate_enabled,
                "max_error_issues": config.quality.max_error_issues,
                "max_skipped_rows": config.quality.max_skipped_rows,
                "max_warning_issues": config.quality.max_warning_issues,
            },
        },
    }


def _summary_payload(
    config: AppConfig,
    summary: ExecutiveSummary,
    quality: Any,
    run_id: str,
    insights: dict[str, Any],
    gate: dict[str, Any] | None = None,
) -> dict[str, Any]:
    total_prompt = sum((r.usage.prompt_tokens for r in insights.values() if r.usage), 0)
    total_completion = sum((r.usage.completion_tokens for r in insights.values() if r.usage), 0)
    return {
        "run_id": run_id,
        "sprint": summary.sprint,
        "as_of": str(config.runtime.as_of) if config.runtime.as_of else None,
        "generated_at": summary.generated_at.isoformat(),
        "totals": {
            "tasks": summary.total_tasks,
            "done": summary.done_tasks,
            "blocked": summary.blocked_tasks,
            "completion_rate": summary.completion_rate,
            "logged_hours": summary.total_hours,
            "estimated_hours": summary.total_estimate_hours,
            "remaining_hours": summary.total_remaining_hours,
            "average_velocity": summary.average_velocity,
        },
        "developers": [
            {
                "developer": r.developer,
                "tasks": r.total_tasks,
                "done": r.done_tasks,
                "blocked": r.blocked_tasks,
                "completion_rate": r.completion_rate,
                "hours": r.total_hours,
                "estimate_hours": r.estimate_hours,
                "remaining_hours": r.remaining_hours,
                "issues": r.issues,
                "llm_cached": insights[r.developer].cached if r.developer in insights else None,
            }
            for r in summary.developers
        ],
        "data_quality": {
            "source_rows": quality.source_rows,
            "skipped_rows": quality.skipped_rows,
            "issue_count": len(quality.issues),
            "counts_by_code": quality.counts_by_code(),
        },
        "llm_usage": {
            "prompt_tokens": total_prompt,
            "completion_tokens": total_completion,
            "total_tokens": total_prompt + total_completion,
            "cached_results": sum(1 for r in insights.values() if r.cached),
        },
        "quality_gate": gate or {"passed": True, "violations": [], "ignored": False},
    }


def _print_dry_run(
    summary: ExecutiveSummary, quality: DataQualityReport, violations: list[str] | None = None
) -> None:
    print(f"Sprint: {summary.sprint}")
    print(
        f"Tasks: {summary.total_tasks} | Done: {summary.done_tasks} | "
        f"Blocked: {summary.blocked_tasks} | Completion: {summary.completion_rate:.0%}"
    )
    print(
        f"Logged: {summary.total_hours:.1f}h | Estimated: {summary.total_estimate_hours:.1f}h | "
        f"Remaining: {summary.total_remaining_hours:.1f}h"
    )
    print("Per developer:")
    for rollup in summary.developers:
        print(
            f"  - {rollup.developer}: {rollup.done_tasks}/{rollup.total_tasks} done, "
            f"{rollup.blocked_tasks} blocked, {rollup.total_hours:.1f}h, "
            f"{rollup.issues} quality issue(s)"
        )
    if quality.issues:
        print("Data quality:")
        for issue in quality.issues[:10]:
            print(f"  [{issue.severity}] {issue.code}: {issue.developer}/{issue.task}: {issue.message}")
        if len(quality.issues) > 10:
            print(f"  ... {len(quality.issues) - 10} more")
    print("Quality gate: " + ("FAILED — " + "; ".join(violations) if violations else "passed"))


def main(argv: list[str] | None = None) -> int:
    try:
        return run(parse_args(argv))
    except OutputLocked as exc:
        print(f"Output locked: {exc}", file=sys.stderr)
        return 3
    except (FileNotFoundError, ValueError, PermissionError, FileExistsError) as exc:
        print(f"Configuration error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
