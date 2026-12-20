"""Unit tests for parsing, normalization, data quality and filtering."""

from __future__ import annotations

from collections.abc import Callable
from datetime import date, datetime
from pathlib import Path
from typing import Any

import pytest

from src.excel_repository import (
    ExcelRepository,
    coerce_date,
    is_ambiguous_date,
    normalize_header,
    parse_daily_columns,
    parse_time_spent,
)
from src.models import AppConfig, DataQualityReport, SprintStatus, Task


class TestParseTimeSpent:
    def test_delimited_string(self) -> None:
        assert parse_time_spent("2026-06-01: 4h, 2026-06-02: 2h") == {
            date(2026, 6, 1): 4.0, date(2026, 6, 2): 2.0,
        }

    def test_json_object(self) -> None:
        assert parse_time_spent('{"2026-06-01": 4, "2026-06-02": 2.5}') == {
            date(2026, 6, 1): 4.0, date(2026, 6, 2): 2.5,
        }

    def test_python_dict_with_units(self) -> None:
        assert parse_time_spent({"2026-06-03": "3.5 hrs"}) == {date(2026, 6, 3): 3.5}

    def test_list_of_pairs(self) -> None:
        assert parse_time_spent([("2026-06-01", 1), ("2026-06-01", 2)]) == {
            date(2026, 6, 1): 3.0,
        }

    @pytest.mark.parametrize("blank", [None, "", "   ", float("nan")])
    def test_blank_inputs(self, blank: object) -> None:
        assert parse_time_spent(blank) == {}

    def test_negative_hours_clamped_and_reported(self) -> None:
        issues: list[tuple[str, str]] = []
        result = parse_time_spent("2026-06-01: -4h", lambda code, msg: issues.append((code, msg)))
        assert result == {date(2026, 6, 1): 0.0}
        assert issues[0][0] == "NEGATIVE_HOURS"

    def test_partial_days_aggregated_and_reported(self) -> None:
        issues: list[str] = []
        result = parse_time_spent(
            "2026-06-01: 2h, 2026-06-01: 3h", lambda code, _: issues.append(code)
        )
        assert result == {date(2026, 6, 1): 5.0}
        assert "MERGED_PARTIAL_DAY" in issues

    def test_unrecognized_format_is_safe(self) -> None:
        assert parse_time_spent("just some text") == {}

    def test_multi_column_daily_logs(self) -> None:
        row = {"Developer": "Ada", "2026_06_01": 4, "2026-06-02": "2h", "Status": "Done"}
        assert parse_daily_columns(row) == {date(2026, 6, 1): 4.0, date(2026, 6, 2): 2.0}


class TestCoerceDate:
    def test_datetime_and_date(self) -> None:
        assert coerce_date(datetime(2026, 6, 1, 15, 30)) == date(2026, 6, 1)
        assert coerce_date(date(2026, 6, 2)) == date(2026, 6, 2)

    def test_excel_serial(self) -> None:
        assert coerce_date(46174) == date(2026, 6, 1)

    def test_string_and_unparseable(self) -> None:
        assert coerce_date("2026/06/01") == date(2026, 6, 1)
        assert coerce_date("not a date") is None

    def test_day_first_and_ambiguous_detection(self) -> None:
        assert is_ambiguous_date("03-04-2026")
        assert not is_ambiguous_date("25-04-2026")
        assert not is_ambiguous_date("2026-04-03")
        assert coerce_date("03-04-2026") == date(2026, 4, 3)
        assert coerce_date("03-04-2026", day_first=False) == date(2026, 3, 4)

    def test_header_normalization(self) -> None:
        assert normalize_header("Assigned Date ") == "assigned_date"


class TestTaskModel:
    def test_end_before_start_rejected(self) -> None:
        with pytest.raises(ValueError, match="precedes"):
            Task("Ada", "T", "S", SprintStatus.DONE, None,
                 date(2026, 6, 3), date(2026, 6, 1))

    def test_remaining_effort_fallback(self) -> None:
        task = Task("Ada", "T", "S", SprintStatus.IN_PROGRESS, None, None, None,
                    estimate_hours=10, time_spent={date(2026, 6, 1): 4.0})
        assert task.remaining_effort == 6.0
        assert task.velocity_hours_per_day == 4.0


def build_config(excel_path: Path, **overrides: Any) -> AppConfig:
    raw: dict[str, Any] = {
        "input": {"excel_path": str(excel_path)},
        "output": {"pptx_path": str(excel_path.parent / "out.pptx")},
        "llm": {"enabled": False},
        "logging": {"file_path": None},
    }
    for section, values in overrides.items():
        raw.setdefault(section, {}).update(values)
    return AppConfig.model_validate(raw)


class TestRepository:
    def test_normal_load(
        self, make_workbook: Callable[..., Path], sample_rows: list[tuple[Any, ...]]
    ) -> None:
        path = make_workbook(sample_rows)
        result = ExcelRepository(build_config(path)).load()
        assert len(result.tasks) == 3
        assert result.schema["estimate_hours"] == "estimate_hours"
        assert result.tasks[0].estimate_hours == 8
        assert result.tasks[0].story_points == 3
        assert result.tasks[0].total_hours == 6.0
        assert result.quality.source_rows == 3

    def test_data_quality_issues(self, make_workbook: Callable[..., Path]) -> None:
        rows = [
            ("Ada", "T1", "S", "Weird status", date(2026, 6, 1), date(2026, 6, 1),
             date(2026, 6, 3), "2026-06-01: 2h, 2026-06-05: 1h", 8, 3, None),
            ("Ada", "T2", "S", "Done", date(2026, 6, 1), date(2026, 6, 3),
             date(2026, 6, 1), "", 4, 2, None),
            ("", "Blank dev", "S", "Done", None, None, None, "", 1, 1, None),
            ("Ada", "T1", "S", "Done", date(2026, 6, 1), date(2026, 6, 1),
             date(2026, 6, 2), "", 8, 3, None),
        ]
        result = ExcelRepository(build_config(make_workbook(rows))).load()
        codes = result.quality.counts_by_code()
        assert "UNKNOWN_STATUS" in codes
        assert "HOURS_OUTSIDE_WINDOW" in codes
        assert "MISSING_LOG_DAYS" in codes
        assert "INVALID_TASK" in codes
        assert "MISSING_IDENTITY" in codes
        assert "DUPLICATE_TASK" in codes
        assert result.quality.skipped_rows >= 2
        assert result.tasks[0].status is SprintStatus.TO_DO

    def test_as_of_trims_future_logs(
        self, make_workbook: Callable[..., Path], sample_rows: list[tuple[Any, ...]]
    ) -> None:
        path = make_workbook(sample_rows)
        result = ExcelRepository(build_config(path)).load(as_of=date(2026, 6, 1))
        assert result.tasks
        assert all(day <= date(2026, 6, 1) for task in result.tasks for day in task.time_spent)

    def test_filters(self, make_workbook: Callable[..., Path], sample_rows: list[tuple[Any, ...]]) -> None:
        path = make_workbook(sample_rows)
        config = build_config(path, filters={"sprint": "S12", "start_date": "2026-06-02"})
        result = ExcelRepository(config).load()
        assert result.tasks
        assert all(task.sprint == "S12" for task in result.tasks)

    def test_status_column_is_optional(self, make_workbook: Callable[..., Path]) -> None:
        path = make_workbook([("Ada", "T")], headers=["Developer", "Task"])
        result = ExcelRepository(build_config(path)).load()
        assert len(result.tasks) == 1
        assert result.tasks[0].status is SprintStatus.TO_DO

    def test_ambiguous_date_is_reported(self, make_workbook: Callable[..., Path]) -> None:
        rows = [
            ("Ada", "T1", "S", "Done", None, "03-04-2026", "04-04-2026",
             "04-04-2026: 2h", 4, 2, None),
        ]
        result = ExcelRepository(build_config(make_workbook(rows))).load()
        assert "AMBIGUOUS_DATE" in result.quality.counts_by_code()
        assert result.tasks[0].start_date == date(2026, 4, 3)

    def test_legacy_xls_workbook(self, tmp_path: Path) -> None:
        import xlwt

        path = tmp_path / "legacy.xls"
        book = xlwt.Workbook()
        sheet = book.add_sheet("Sprint")
        headers = [
            "Developer", "Task", "Sprint", "Status", "Assigned Date",
            "Start Date", "End Date", "Time Spent", "2026-06-01",
        ]
        for column, header in enumerate(headers):
            sheet.write(0, column, header)
        sheet.write(1, 0, "Ada")
        sheet.write(1, 1, "Legacy task")
        sheet.write(1, 2, "S1")
        sheet.write(1, 3, "Done")
        sheet.write(1, 8, 3)
        book.save(str(path))

        result = ExcelRepository(build_config(path)).load()
        assert len(result.tasks) == 1
        assert result.tasks[0].time_spent == {date(2026, 6, 1): 3.0}

    def test_missing_required_columns(self, make_workbook: Callable[..., Path]) -> None:
        path = make_workbook([("T",)], headers=["Task"])
        with pytest.raises(ValueError, match="Missing required column"):
            ExcelRepository(build_config(path)).load()


def test_empty_quality_report() -> None:
    report = DataQualityReport()
    assert report.counts_by_code() == {}
    assert report.error_count == 0
