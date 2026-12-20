"""Tests for configuration loading, interpolation, validation and DTOs."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
import yaml

from src.models import (
    AppConfig,
    DataQualityIssue,
    DataQualityReport,
    DeveloperRollup,
    ExecutiveSummary,
    LLMConfig,
    LLMInsights,
    QualityConfig,
    SprintStatus,
    Task,
    evaluate_quality_gate,
)


@pytest.fixture
def config_file(tmp_path: Path) -> Path:
    excel = tmp_path / "data.xlsx"
    excel.touch()
    raw = {
        "input": {"excel_path": "data.xlsx"},
        "output": {"pptx_path": "out/report.pptx", "pptx_template_path": None},
        "llm": {
            "provider": "ollama",
            "model": "llama3",
            "api_key_env": "TEST_KEY",
            "response_format": "json_object",
        },
        "logging": {"file_path": None},
    }
    path = tmp_path / "config.yaml"
    path.write_text(yaml.safe_dump(raw), encoding="utf-8")
    return path


def test_from_yaml_resolves_paths(config_file: Path) -> None:
    config = AppConfig.from_yaml(config_file)
    assert config.input.excel_path == config_file.parent / "data.xlsx"
    assert config.output.pptx_path == config_file.parent / "out/report.pptx"
    assert config.llm.base_url == "http://localhost:11434"


def test_env_interpolation_and_override(config_file: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("MODEL_FROM_ENV", "mistral")
    monkeypatch.setenv("SPRINT_LLM__TEMPERATURE", "0.7")
    raw = yaml.safe_load(config_file.read_text())
    raw["llm"]["model"] = "${MODEL_FROM_ENV}"
    config_file.write_text(yaml.safe_dump(raw), encoding="utf-8")
    config = AppConfig.from_yaml(config_file)
    assert config.llm.model == "mistral"
    assert config.llm.temperature == 0.7


def test_profile_overlay(config_file: Path) -> None:
    overlay = config_file.with_name("config.prod.yaml")
    overlay.write_text(yaml.safe_dump({"llm": {"model": "prod-model"}}), encoding="utf-8")
    config = AppConfig.from_yaml(config_file, profile="prod")
    assert config.llm.model == "prod-model"
    assert config.runtime.profile == "prod"


def test_invalid_date_range(config_file: Path) -> None:
    with pytest.raises(ValueError, match="start_date must be"):
        AppConfig.from_yaml(
            config_file,
            overrides={"filters": {"start_date": "2026-06-30", "end_date": "2026-06-01"}},
        )


def test_missing_excel_and_overwrite_guard(config_file: Path) -> None:
    (config_file.parent / "data.xlsx").unlink()
    with pytest.raises(FileNotFoundError):
        AppConfig.from_yaml(config_file)

    (config_file.parent / "data.xlsx").touch()
    report = config_file.parent / "out" / "report.pptx"
    report.parent.mkdir(exist_ok=True)
    report.touch()
    with pytest.raises(FileExistsError):
        AppConfig.from_yaml(config_file, overrides={"output": {"overwrite": False}})


def test_invalid_timezone(config_file: Path) -> None:
    with pytest.raises(ValueError, match="timezone"):
        AppConfig.from_yaml(config_file, overrides={"runtime": {"timezone": "Mars/Olympus"}})


def test_ollama_and_azure_defaults() -> None:
    assert LLMConfig(provider="ollama", model="llama3").base_url == "http://localhost:11434"
    assert LLMConfig(provider="azure", model="dep").api_version == "2024-06-01"


class TestInsightsSchema:
    def test_two_sentence_validation(self) -> None:
        with pytest.raises(ValueError, match="exactly two sentences"):
            LLMInsights(executive_summary="Only one sentence", highlights=[], blockers_risks=[])
        with pytest.raises(ValueError, match="exactly two sentences"):
            LLMInsights(
                executive_summary="First sentence. Second sentence. Third sentence.",
                highlights=[], blockers_risks=[],
            )

    def test_valid_summary(self) -> None:
        insights = LLMInsights(
            executive_summary="Ada completed three tasks. One task remains blocked.",
            highlights=["Shipped schema"],
            blockers_risks=["Waiting on auth"],
        )
        assert len(insights.executive_summary.split(". ")) == 2

    def test_fallback_is_two_sentences(self) -> None:
        rollup = DeveloperRollup("Ada", 3, 1, 1, 0.33, 10.0, 20.0, 4.0, 2.0, 0)
        insights = LLMInsights.fallback("Ada", rollup)
        assert insights.executive_summary.count(". ") == 1
        assert insights.blockers_risks


def test_quality_gate_thresholds() -> None:
    quality = DataQualityReport(source_rows=3, skipped_rows=1)
    quality.add(DataQualityIssue("INVALID_TASK", "error", "Ada", "T", "bad row"))
    quality.add(DataQualityIssue("MISSING_END_DATE", "warning", "Ada", "T", "no end"))

    assert evaluate_quality_gate(quality, QualityConfig()) == [
        "error issues 1 exceed limit 0",
        "skipped rows 1 exceed limit 0",
    ]
    assert evaluate_quality_gate(
        quality, QualityConfig(max_error_issues=1, max_skipped_rows=1)
    ) == []
    assert evaluate_quality_gate(
        quality, QualityConfig(max_warning_issues=0, max_error_issues=1, max_skipped_rows=1)
    ) == ["warning issues 1 exceed limit 0"]
    assert evaluate_quality_gate(quality, QualityConfig(gate_enabled=False)) == []


def test_executive_rollups() -> None:
    tasks = [
        Task("Ada", "A", "S", SprintStatus.DONE, None, date(2026, 6, 1), date(2026, 6, 2),
             8, 3, None, {date(2026, 6, 1): 4.0, date(2026, 6, 2): 4.0}),
        Task("Ada", "B", "S", SprintStatus.BLOCKED, None, date(2026, 6, 2), None,
             4, 2, None, {date(2026, 6, 2): 2.0}),
    ]
    summary = ExecutiveSummary.from_tasks(tasks, "S")
    assert summary.total_tasks == 2
    assert summary.completion_rate == 0.5
    assert summary.total_hours == 10.0
    assert summary.total_estimate_hours == 12.0
    assert summary.developers[0].velocity_hours_per_day == 3.0
