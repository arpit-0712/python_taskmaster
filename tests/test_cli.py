"""End-to-end CLI tests (no network, LLM disabled)."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from collections.abc import Callable
from pathlib import Path

import pytest
import yaml

from src import cli


@pytest.fixture
def cli_config(tmp_path: Path, make_workbook: Callable[..., Path]) -> tuple[Path, Path]:
    excel = make_workbook(
        [
            ("Ada", "T1", "S12", "Done", None, None, None, "2026-06-01: 4h", 8, 3, None),
            ("Grace", "T2", "S12", "In-progress", None, None, None, "", 4, 2, 4),
        ],
        name="cli.xlsx",
    )
    output = tmp_path / "deck.pptx"
    path = tmp_path / "config.yaml"
    path.write_text(
        yaml.safe_dump({
            "input": {"excel_path": str(excel)},
            "output": {"pptx_path": str(output), "pptx_template_path": None},
            "llm": {"enabled": False},
            "logging": {"file_path": None},
        }),
        encoding="utf-8",
    )
    return path, output


def test_validate_config(cli_config: tuple[Path, Path], capsys: pytest.CaptureFixture[str]) -> None:
    config_path, _ = cli_config
    assert cli.main(["--config", str(config_path), "--validate-config", "--json"]) == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["status"] == "valid"
    assert payload["config"]["llm"]["enabled"] is False


def test_dry_run(cli_config: tuple[Path, Path], capsys: pytest.CaptureFixture[str]) -> None:
    config_path, output = cli_config
    assert cli.main(["--config", str(config_path), "--dry-run"]) == 0
    assert not output.exists()
    assert "Sprint:" in capsys.readouterr().out


def test_full_run_json(cli_config: tuple[Path, Path], capsys: pytest.CaptureFixture[str]) -> None:
    config_path, output = cli_config
    assert cli.main(["--config", str(config_path), "--json"]) == 0
    assert output.is_file()
    payload = json.loads(capsys.readouterr().out)
    assert payload["totals"]["tasks"] == 2
    assert payload["data_quality"]["source_rows"] == 2
    assert len(payload["developers"]) == 2
    assert "run_id" in payload


def test_as_of_is_deterministic(cli_config: tuple[Path, Path], capsys: pytest.CaptureFixture[str]) -> None:
    config_path, _ = cli_config
    assert cli.main(["--config", str(config_path), "--as-of", "2026-06-01", "--json"]) == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["generated_at"].startswith("2026-06-01T00:00:00")


def test_output_override(cli_config: tuple[Path, Path], tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    config_path, original = cli_config
    custom = tmp_path / "custom.pptx"
    assert cli.main(["--config", str(config_path), "--output", str(custom), "--json"]) == 0
    assert custom.is_file()
    assert not original.exists()
    capsys.readouterr()


def test_lock_conflict(cli_config: tuple[Path, Path], capsys: pytest.CaptureFixture[str]) -> None:
    config_path, output = cli_config
    lock = output.with_name(output.name + ".lock")
    lock.write_text(str(os.getpid()), encoding="ascii")  # current process is alive
    assert cli.main(["--config", str(config_path)]) == 3
    assert "Output locked" in capsys.readouterr().err


def test_stale_lock_is_recovered(
    cli_config: tuple[Path, Path], capsys: pytest.CaptureFixture[str]
) -> None:
    config_path, output = cli_config
    dead = subprocess.Popen([sys.executable, "-c", "pass"])
    dead.wait()
    lock = output.with_name(output.name + ".lock")
    lock.write_text(str(dead.pid), encoding="ascii")
    assert cli.main(["--config", str(config_path), "--json"]) == 0
    assert not lock.exists()
    assert output.is_file()
    assert "Removing stale lock" in capsys.readouterr().err


def test_quality_gate_blocks_and_can_be_ignored(
    cli_config: tuple[Path, Path], capsys: pytest.CaptureFixture[str]
) -> None:
    config_path, output = cli_config
    raw = yaml.safe_load(config_path.read_text(encoding="utf-8"))
    raw["quality"] = {"max_warning_issues": 0}
    config_path.write_text(yaml.safe_dump(raw), encoding="utf-8")

    assert cli.main(["--config", str(config_path), "--dry-run", "--json"]) == 4
    payload = json.loads(capsys.readouterr().out)
    assert payload["quality_gate"]["passed"] is False
    assert payload["quality_gate"]["violations"]
    assert not output.exists()

    assert cli.main(
        ["--config", str(config_path), "--dry-run", "--json", "--ignore-quality-gate"]
    ) == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["quality_gate"]["ignored"] is True


def test_headless_export(
    cli_config: tuple[Path, Path], tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    excel = tmp_path / "input.xlsx"
    excel.write_bytes((cli_config[0].parent / "cli.xlsx").read_bytes())
    output = tmp_path / "headless.pptx"
    assert cli.main(["--export", str(excel), str(output), "--no-llm"]) == 0
    assert output.is_file()
    capsys.readouterr()


def test_headless_export_requires_input(capsys: pytest.CaptureFixture[str]) -> None:
    assert cli.main(["--export"]) == 2
    assert "Usage: --export" in capsys.readouterr().err


def test_headless_export_bad_input(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    assert cli.main(["--export", str(tmp_path / "missing.xlsx")]) == 1
    assert "Export failed" in capsys.readouterr().err


def test_version() -> None:
    with pytest.raises(SystemExit) as exc:
        cli.main(["--version"])
    assert exc.value.code == 0
