"""Excel ingestion, schema validation and normalization (Repository layer).

Equivalent to a Spring ``@Repository`` backed by Apache POI. ``openpyxl`` reads
cached formula values (``data_only=True``) and ``pandas`` performs DataFrame-based
normalization, type coercion and duplicate detection. Every anomaly is captured
in a :class:`DataQualityReport` instead of being silently swallowed.
"""

from __future__ import annotations

import json
import logging
import math
import re
from collections.abc import Callable, Iterable, Mapping
from dataclasses import replace
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, cast

import pandas as pd
import xlrd
from dateutil import parser as dateutil_parser
from openpyxl import load_workbook

from src.metrics import metrics
from src.models import (
    AppConfig,
    DataQualityIssue,
    DataQualityReport,
    IngestionResult,
    SprintStatus,
    Task,
)
from src.progress import NoopProgress, ProgressListener

logger = logging.getLogger(__name__)

EXCEL_EPOCH = date(1899, 12, 30)

COLUMN_ALIASES: dict[str, tuple[str, ...]] = {
    "developer": ("developer", "dev", "assignee", "owner", "engineer", "member"),
    "task": ("task", "task_name", "title", "ticket", "task_title"),
    "sprint": ("sprint", "sprint_name", "iteration", "sprint_id"),
    "status": ("status", "state", "task_status"),
    "assigned_date": ("assigned_date", "assigned", "assignment_date", "created"),
    "start_date": ("start_date", "started", "start", "begin_date"),
    "end_date": ("end_date", "ended", "end", "completed_date", "finished", "due_date"),
    "time_spent": ("time_spent", "timespent", "effort", "logged_hours", "hours", "spent"),
    "estimate_hours": ("estimate_hours", "estimate", "estimated_hours", "budget_hours"),
    "story_points": ("story_points", "points", "sp"),
    "remaining_hours": ("remaining_hours", "remaining", "remaining_effort", "eta_hours"),
}

# The Java importer only requires Developer and Task; Status is optional.
REQUIRED_FIELDS = ("developer", "task")
_DATE_FIELDS = ("assigned_date", "start_date", "end_date")
_NUMERIC_FIELDS = ("estimate_hours", "story_points", "remaining_hours")

IssueCallback = Callable[[str, str], None]

_PAIR_RE = re.compile(
    r"(?P<date>\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{4})"
    r"\s*:\s*"
    r"(?P<hours>[+-]?\d+(?:\.\d+)?)\s*(?:h|hr|hrs|hour|hours)?",
    re.IGNORECASE,
)
_DATE_TOKEN_RE = re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}$|^\d{1,2}[-/]\d{1,2}[-/]\d{4}$")
_AMBIGUOUS_DATE_RE = re.compile(r"^\s*(\d{1,2})[-/](\d{1,2})[-/]\d{4}\s*$")
_DATE_HEADER_RE = re.compile(r"^\d{4}-\d{1,2}-\d{1,2}$")


# --------------------------------------------------------------------------- #
# Low-level helpers (also exported for unit tests)
# --------------------------------------------------------------------------- #
def normalize_header(value: Any) -> str:
    text = str(value).strip().lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_")


def is_blank(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    return isinstance(value, str) and not value.strip()


def is_ambiguous_date(value: Any) -> bool:
    """True for strings like 03-04-2026 where day/month order is unclear."""
    if not isinstance(value, str):
        return False
    match = _AMBIGUOUS_DATE_RE.match(value)
    if not match:
        return False
    first, second = int(match.group(1)), int(match.group(2))
    return first <= 12 and second <= 12 and first != second


def excel_serial_to_date(serial: float) -> date:
    return EXCEL_EPOCH + timedelta(days=float(serial))


def coerce_date(value: Any, day_first: bool = True) -> date | None:
    """Coerce datetime, date, Excel serial, or string into ``date``.

    Returns ``None`` for blank/unparseable values rather than raising, so a
    single malformed cell cannot abort ingestion.
    """
    if is_blank(value):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        if 1 <= float(value) <= 2958465:
            try:
                return excel_serial_to_date(float(value))
            except (ValueError, OverflowError):
                return None
        return None
    text = str(value).strip()
    if re.match(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}", text):
        # Year-first ISO strings must not be reordered by dayfirst=True.
        try:
            return date.fromisoformat(text.replace("/", "-")[:10])
        except ValueError:
            pass
    try:
        return cast(date, dateutil_parser.parse(text, fuzzy=True, dayfirst=day_first).date())
    except (ValueError, TypeError, OverflowError):
        logger.debug("Could not parse date value", extra={"value": repr(value)})
        return None


def _coerce_hours(value: Any) -> float | None:
    if is_blank(value):
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    match = re.search(r"([+-]?\d+(?:\.\d+)?)", str(value).strip().lower().replace(",", "."))
    return float(match.group(1)) if match else None


def parse_time_spent(
    value: Any, on_issue: IssueCallback | None = None, day_first: bool = True
) -> dict[date, float]:
    """Parse a ``Time Spent`` cell into ``{date: hours}``.

    Supported inputs: delimited pairs (``"2026-06-01: 4h, ..."``), JSON
    objects/arrays, Python dicts/tuples, and blank cells. Partial-day entries
    for the same date are aggregated; negative hours clamp to zero. Anomalies
    are reported through ``on_issue(code, message)`` when supplied.
    """
    result: dict[date, float] = {}

    def report(code: str, message: str) -> None:
        logger.warning(message, extra={"code": code})
        if on_issue is not None:
            on_issue(code, message)

    if is_blank(value):
        return result

    if isinstance(value, str):
        stripped = value.strip()
        if stripped.startswith(("{", "[")):
            try:
                value = json.loads(stripped)
            except json.JSONDecodeError:
                report("UNPARSEABLE_TIME_SPENT", "Malformed JSON in Time Spent cell")
                value = stripped

    def add(entry_date: Any, hours_value: Any) -> None:
        day = coerce_date(entry_date, day_first)
        hours = _coerce_hours(hours_value)
        if day is None or hours is None:
            report("INVALID_TIME_ENTRY", f"Skipping invalid time entry: {entry_date!r}")
            return
        if hours < 0:
            report("NEGATIVE_HOURS", f"Negative hours clamped to zero on {day}")
            hours = 0.0
        if day in result:
            report("MERGED_PARTIAL_DAY", f"Aggregated multiple partial-day entries on {day}")
        result[day] = round(result.get(day, 0.0) + hours, 4)

    if isinstance(value, Mapping):
        for key, hours_value in value.items():
            add(key, hours_value)
    elif isinstance(value, (list, tuple)):
        for item in value:
            if isinstance(item, Mapping):
                add(item.get("date"), item.get("hours", item.get("value")))
            elif isinstance(item, (list, tuple)) and len(item) >= 2:
                add(item[0], item[1])
            else:
                add(item, None)
    elif isinstance(value, str):
        matches = _PAIR_RE.findall(value)
        if matches:
            for day_token, hours_token in matches:
                add(day_token, hours_token)
        elif _DATE_TOKEN_RE.match(value.strip()):
            report("UNPARSEABLE_TIME_SPENT", "Time Spent contains a date but no hours")
        else:
            report("UNPARSEABLE_TIME_SPENT", f"Unrecognized Time Spent format: {value[:80]}")
    else:
        report("UNSUPPORTED_TIME_SPENT", f"Unsupported Time Spent type: {type(value).__name__}")

    return dict(sorted(result.items()))


def parse_daily_columns(
    row: Mapping[str, Any], day_first: bool = True
) -> dict[date, float]:
    """Treat date-named columns (e.g. ``2026-06-01``) as daily hour logs."""
    result: dict[date, float] = {}
    for header, value in row.items():
        candidate = re.sub(r"_", "-", normalize_header(header))
        if _DATE_HEADER_RE.fullmatch(candidate):
            day = coerce_date(candidate, day_first)
            hours = _coerce_hours(value)
            if day is not None and hours is not None and hours > 0:
                result[day] = round(result.get(day, 0.0) + hours, 4)
    return dict(sorted(result.items()))


# --------------------------------------------------------------------------- #
# Repository
# --------------------------------------------------------------------------- #
class ExcelRepository:
    """Read, normalize and audit sprint tasks from an ``.xlsx`` workbook."""

    def __init__(self, config: AppConfig) -> None:
        self.config = config

    def load(
        self, as_of: date | None = None, listener: ProgressListener | None = None
    ) -> IngestionResult:
        progress = listener or NoopProgress()
        path: Path = self.config.input.excel_path
        logger.info("Loading sprint data", extra={"excel_path": str(path)})
        progress.on_progress(0.05, "Reading workbook...")
        raw_rows = self._read_rows(path)
        progress.on_progress(0.15, f"Read {len(raw_rows)} row(s)")
        quality = DataQualityReport(source_rows=len(raw_rows))

        if not raw_rows:
            logger.warning("Workbook contains no data rows", extra={"excel_path": str(path)})
            return IngestionResult(tasks=(), quality=quality, schema={})

        mapping = self._map_columns(raw_rows[0].keys())
        schema = {canonical: str(mapping.get(canonical, "")) for canonical in COLUMN_ALIASES}

        frame = self._normalize_frame(raw_rows, mapping, quality)
        tasks: list[Task] = []
        total_records = len(frame)
        for index, record in enumerate(frame.to_dict("records"), start=1):
            if index % 25 == 0 or index == total_records:
                progress.on_progress(
                    0.15 + 0.55 * index / max(1, total_records), "Parsing rows..."
                )
            if record["_duplicate"]:
                self._issue(quality, "DUPLICATE_TASK", "error", record, "Duplicate developer/task/sprint row")
                quality.skipped_rows += 1
                continue
            try:
                task = self._to_task(record, quality)
            except ValueError as exc:
                self._issue(quality, "INVALID_TASK", "error", record, str(exc))
                quality.skipped_rows += 1
                continue
            if task is not None:
                tasks.append(task)

        tasks = self._apply_filters(tasks, as_of)
        metrics.record("rows_loaded", len(tasks))
        metrics.record("rows_skipped", quality.skipped_rows)
        metrics.record("quality_issues", len(quality.issues))
        progress.on_progress(0.7, "Import complete")
        logger.info(
            "Ingestion complete",
            extra={
                "rows_loaded": len(tasks),
                "rows_skipped": quality.skipped_rows,
                "issues": len(quality.issues),
            },
        )
        return IngestionResult(tasks=tuple(tasks), quality=quality, schema=schema)

    # -- private ------------------------------------------------------------ #
    def _read_rows(self, path: Path) -> list[dict[str, Any]]:
        if path.suffix.lower() == ".xls":
            return self._read_xls_rows(path)
        workbook = load_workbook(
            filename=str(path), data_only=True, read_only=True, keep_links=False
        )
        try:
            sheet = (
                workbook[self.config.input.sheet_name]
                if isinstance(self.config.input.sheet_name, str)
                else workbook.worksheets[self.config.input.sheet_name]
            )
            rows_iter = sheet.iter_rows(values_only=True)
            header: list[str] = []
            for current, row in enumerate(rows_iter):
                if current < self.config.input.header_row:
                    continue
                header = [normalize_header(cell) for cell in row]
                break
            else:
                return []

            records: list[dict[str, Any]] = []
            for row_number, row in enumerate(rows_iter, start=self.config.input.header_row + 2):
                if all(is_blank(cell) for cell in row):
                    continue
                record: dict[str, Any] = {"row_number": row_number}
                for col_name, cell_value in zip(header, row):
                    if col_name:
                        record.setdefault(col_name, cell_value)
                records.append(record)
            return records
        finally:
            workbook.close()

    def _read_xls_rows(self, path: Path) -> list[dict[str, Any]]:
        """Read legacy BIFF ``.xls`` workbooks (Java ``WorkbookFactory`` parity)."""
        book = xlrd.open_workbook(str(path))
        if book.nsheets == 0:
            return []
        sheet = (
            book.sheet_by_name(str(self.config.input.sheet_name))
            if isinstance(self.config.input.sheet_name, str)
            else book.sheet_by_index(min(int(self.config.input.sheet_name), book.nsheets - 1))
        )

        def value(cell: Any) -> Any:
            if cell.ctype == xlrd.XL_CELL_EMPTY:
                return None
            if cell.ctype == xlrd.XL_CELL_DATE:
                return xlrd.xldate_as_datetime(cell.value, book.datemode)
            return cell.value

        header: list[str] = []
        records: list[dict[str, Any]] = []
        for row_index in range(sheet.nrows):
            cells = [value(sheet.cell(row_index, col)) for col in range(sheet.ncols)]
            if row_index == self.config.input.header_row:
                header = [normalize_header(cell) for cell in cells]
                continue
            if row_index < self.config.input.header_row:
                continue
            if all(is_blank(cell) for cell in cells):
                continue
            record: dict[str, Any] = {"row_number": row_index + 1}
            for name, cell_value in zip(header, cells):
                if name:
                    record.setdefault(name, cell_value)
            records.append(record)
        return records

    @staticmethod
    def _map_columns(headers: Iterable[str]) -> dict[str, str]:
        available = set(headers)
        mapping: dict[str, str] = {}
        for canonical, aliases in COLUMN_ALIASES.items():
            for alias in aliases:
                if alias in available:
                    mapping[canonical] = alias
                    break
        missing = [f for f in REQUIRED_FIELDS if f not in mapping]
        if missing:
            raise ValueError(f"Missing required column(s): {missing}. Found: {sorted(available)}")
        if "time_spent" not in mapping and not any(
            _DATE_HEADER_RE.fullmatch(h) for h in available
        ):
            logger.warning("No Time Spent column or daily-log columns detected")
        return mapping

    @staticmethod
    def _issue(
        quality: DataQualityReport,
        code: str,
        severity: str,
        record: Mapping[str, Any],
        message: str,
    ) -> None:
        quality.add(
            DataQualityIssue(
                code=code,
                severity=severity,  # type: ignore[arg-type]
                developer=str(record.get("developer") or "(unknown)"),
                task=str(record.get("task") or "(unknown)"),
                message=message,
                source_row=int(record.get("row_number", 0)) or None,
            )
        )

    def _normalize_frame(
        self,
        raw_rows: list[dict[str, Any]],
        mapping: Mapping[str, str],
        quality: DataQualityReport,
    ) -> pd.DataFrame:
        """Normalize raw cells with pandas Series operations."""
        # dtype=object prevents pandas from inferring datetime columns from mixed
        # Excel cell types (date, datetime, serial, string); we normalize later.
        frame = pd.DataFrame(raw_rows, dtype=object)
        frame.columns = [normalize_header(column) for column in frame.columns]

        # Status: normalize via enum, flag unknown values.
        status_col = mapping.get("status")
        if status_col is None:
            frame["status_normalized"] = SprintStatus.TO_DO
            raw_statuses = [None] * len(frame)
        else:
            frame["status_normalized"] = frame[status_col].map(SprintStatus.normalize)
            raw_statuses = list(frame[status_col])
        for row_number, raw_status, dev_name, task_name in zip(
            frame["row_number"],
            raw_statuses,
            frame[mapping["developer"]],
            frame[mapping["task"]],
        ):
            if not SprintStatus.is_known(raw_status):
                quality.add(
                    DataQualityIssue(
                        code="UNKNOWN_STATUS",
                        severity="warning",
                        developer=str(dev_name),
                        task=str(task_name),
                        message=f"Unknown status {raw_status!r} mapped to To Do",
                        source_row=int(row_number),
                    )
                )

        # Dates: mixed Excel/string/datetime types unified through coerce_date.
        day_first = self.config.input.day_first
        for field in _DATE_FIELDS:
            column = mapping.get(field)
            if column is None:
                frame[f"{field}_parsed"] = None
                continue
            frame[f"{field}_parsed"] = frame[column].map(
                lambda value: coerce_date(value, day_first)
            )
            for row_number, raw in zip(frame["row_number"], frame[column]):
                if is_ambiguous_date(raw):
                    self._issue(
                        quality, "AMBIGUOUS_DATE", "warning",
                        {"row_number": row_number, "developer": "", "task": ""},
                        f"Ambiguous date {raw!r} interpreted as "
                        f"{'day-first' if day_first else 'month-first'}",
                    )

        # Optional numeric fields accept units such as "8h".
        for field in _NUMERIC_FIELDS:
            column = mapping.get(field)
            if column is None:
                frame[field] = None
            else:
                frame[field] = frame[column].map(_coerce_hours)

        duplicate_keys = [mapping["developer"], mapping["task"]]
        if "sprint" in mapping:
            duplicate_keys.append(mapping["sprint"])
        frame["_duplicate"] = frame.duplicated(subset=duplicate_keys, keep="first")
        frame["row_number"] = pd.to_numeric(frame["row_number"], errors="coerce").astype("Int64")
        logger.debug(
            "Normalized ingestion frame",
            extra={"rows": len(frame), "columns": len(frame.columns), "dtypes": str(frame.dtypes.to_dict())},
        )
        return frame

    def _to_task(self, record: Mapping[str, Any], quality: DataQualityReport) -> Task | None:
        developer = str(record.get("developer") or "").strip()
        task_name = str(record.get("task") or "").strip()
        if not developer or not task_name:
            self._issue(quality, "MISSING_IDENTITY", "error", record, "Blank developer or task")
            quality.skipped_rows += 1
            return None

        sprint_value = record.get("sprint")
        sprint = str(sprint_value).strip() if not is_blank(sprint_value) else "Unassigned"
        start = record.get("start_date_parsed")
        end = record.get("end_date_parsed")
        if start is None:
            self._issue(quality, "MISSING_START_DATE", "warning", record, "No start date")
        if end is None:
            self._issue(quality, "MISSING_END_DATE", "warning", record, "No end date")

        def report(code: str, message: str) -> None:
            self._issue(quality, code, "warning", record, message)

        day_first = self.config.input.day_first
        time_spent = parse_time_spent(record.get("time_spent"), report, day_first)
        for day, hours in parse_daily_columns(record, day_first).items():
            time_spent[day] = round(time_spent.get(day, 0.0) + hours, 4)

        for day in time_spent:
            if (start and day < start) or (end and day > end):
                report("HOURS_OUTSIDE_WINDOW", f"Logged hours on {day} fall outside start/end dates")

        if start and end and start <= end:
            missing = [
                start + timedelta(days=offset)
                for offset in range((end - start).days + 1)
                if (start + timedelta(days=offset)) not in time_spent
            ]
            if missing:
                preview = ", ".join(day.isoformat() for day in missing[:5])
                suffix = " ..." if len(missing) > 5 else ""
                report(
                    "MISSING_LOG_DAYS",
                    f"{len(missing)} day(s) without effort logs in {start}..{end}: {preview}{suffix}",
                )

        return Task(
            developer=developer,
            task=task_name,
            sprint=sprint,
            status=record["status_normalized"],
            assigned_date=record.get("assigned_date_parsed"),
            start_date=start,
            end_date=end,
            estimate_hours=record.get("estimate_hours"),
            story_points=record.get("story_points"),
            remaining_hours=record.get("remaining_hours"),
            time_spent=dict(sorted(time_spent.items())),
        )

    def _apply_filters(self, tasks: list[Task], as_of: date | None) -> list[Task]:
        filters = self.config.filters
        end = as_of or filters.end_date
        start = filters.start_date
        filtered = tasks
        if filters.sprint:
            filtered = [t for t in filtered if t.sprint == filters.sprint]
        if start or end:
            lower, upper = start or date.min, end or date.max

            def in_range(task: Task) -> bool:
                dates = [d for d in (task.assigned_date, task.start_date, task.end_date) if d]
                dates.extend(task.time_spent.keys())
                return any(lower <= d <= upper for d in dates) if dates else True

            filtered = [t for t in filtered if in_range(t)]

        if as_of:
            trimmed: list[Task] = []
            for task in filtered:
                entries = {day: hours for day, hours in task.time_spent.items() if day <= as_of}
                trimmed.append(
                    replace(
                        task,
                        assigned_date=task.assigned_date if task.assigned_date and task.assigned_date <= as_of else None,
                        start_date=task.start_date if task.start_date and task.start_date <= as_of else None,
                        end_date=task.end_date if task.end_date and task.end_date <= as_of else None,
                        time_spent=entries,
                    )
                )
            filtered = trimmed

        if len(filtered) != len(tasks):
            logger.info(
                "Filters reduced task set", extra={"before": len(tasks), "after": len(filtered)}
            )
        return filtered
