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

MAX_EXCEL_SERIAL = 2958465  # 9999-12-31 in the 1900 date system
MAX_MISSING_LOG_SCAN_DAYS = 366

_PAIR_RE = re.compile(
    r"(?P<date>\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{4})"
    r"\s*:\s*"
    r"(?P<hours>[+-]?\d+(?:[.,]\d+)?)\s*(?:h|hr|hrs|hour|hours)?",
    re.IGNORECASE,
)
_DATE_TOKEN_RE = re.compile(r"^\d{4}[-/]\d{1,2}[-/]\d{1,2}$|^\d{1,2}[-/]\d{1,2}[-/]\d{4}$")
_AMBIGUOUS_DATE_RE = re.compile(r"^\s*(\d{1,2})[-/](\d{1,2})[-/]\d{4}\s*$")
_DATE_HEADER_RE = re.compile(r"^\d{4}-\d{1,2}-\d{1,2}$|^\d{1,2}-\d{1,2}-\d{2,4}$")
_ISO_DATE_RE = re.compile(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s].*)?$")
_DMY_DATE_RE = re.compile(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$")
_SERIAL_TEXT_RE = re.compile(r"^\d{5,}(?:\.\d+)?$")
_MONTH_NAME_RE = re.compile(
    r"\b(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b", re.IGNORECASE
)
_YEAR4_RE = re.compile(r"\b\d{4}\b")
_DAY_TOKEN_RE = re.compile(r"(?<!\d)\d{1,2}(?!\d)")


# --------------------------------------------------------------------------- #
# Low-level helpers (also exported for unit tests)
# --------------------------------------------------------------------------- #
def normalize_header(value: Any) -> str:
    text = str(value).strip().lower()
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return text.strip("_")


def is_blank(value: Any) -> bool:
    if value is None or value is pd.NA or value is pd.NaT:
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
    days = float(serial)
    if 0 < days < 60:
        # Excel counts a fictitious 1900-02-29, shifting early serials by one day.
        days += 1
    return EXCEL_EPOCH + timedelta(days=days)


def _expand_two_digit_year(year: int) -> int:
    return year + 2000 if year <= 68 else year + 1900


def coerce_date(value: Any, day_first: bool = True) -> date | None:
    """Strictly coerce datetime, date, Excel serial, or string into ``date``.

    Missing date components are never filled from today: arbitrary strings such
    as ``"2026"`` or ``"Task 42"`` return ``None``. Returns ``None`` for
    blank/unparseable values rather than raising, so a single malformed cell
    cannot abort ingestion.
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
        serial = float(value)
        if 1 <= serial <= MAX_EXCEL_SERIAL:
            try:
                return excel_serial_to_date(serial)
            except (ValueError, OverflowError):
                return None
        return None
    text = str(value).strip()
    match = _ISO_DATE_RE.match(text)
    if match:
        # Year-first ISO strings must not be reordered by day_first.
        try:
            return date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        except ValueError:
            return None
    match = _DMY_DATE_RE.match(text)
    if match:
        first, second = int(match.group(1)), int(match.group(2))
        year_text = match.group(3)
        year = int(year_text) if len(year_text) == 4 else _expand_two_digit_year(int(year_text))
        day, month = (first, second) if day_first else (second, first)
        if not 1 <= month <= 12 and first > 12 and second <= 12:
            day, month = first, second  # first > 12 can only be a day
        try:
            return date(year, month, day)
        except ValueError:
            return None
    if _SERIAL_TEXT_RE.match(text):
        serial = float(text)
        if 1 <= serial <= MAX_EXCEL_SERIAL:
            try:
                return excel_serial_to_date(serial)
            except (ValueError, OverflowError):
                return None
        return None
    # Month-name strings require an explicit 4-digit year, month name and day.
    years = _YEAR4_RE.findall(text)
    day_tokens = _DAY_TOKEN_RE.findall(text)
    if _MONTH_NAME_RE.search(text) and len(years) == 1 and day_tokens:
        try:
            parsed = dateutil_parser.parse(text, fuzzy=False, dayfirst=day_first)
        except (ValueError, TypeError, OverflowError):
            return None
        if parsed.year == int(years[0]) and parsed.day in {int(token) for token in day_tokens}:
            return cast(date, parsed.date())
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
    reported_ambiguous: set[str] = set()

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
        if isinstance(entry_date, str) and is_ambiguous_date(entry_date):
            token = entry_date.strip()
            if token not in reported_ambiguous:
                reported_ambiguous.add(token)
                report(
                    "AMBIGUOUS_DATE",
                    f"Ambiguous date {entry_date!r} interpreted as "
                    f"{'day-first' if day_first else 'month-first'}",
                )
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
        lower_keys = {str(key).strip().lower(): key for key in value}
        if "date" in lower_keys:
            # Canonical single-entry object: {"date": ..., "hours": ...}
            hours_key = lower_keys.get("hours", lower_keys.get("value"))
            add(value[lower_keys["date"]], value[hours_key] if hours_key is not None else None)
        else:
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
    row: Mapping[str, Any],
    day_first: bool = True,
    on_issue: IssueCallback | None = None,
) -> dict[date, float]:
    """Treat date-named columns (e.g. ``2026-06-01``) as daily hour logs."""
    result: dict[date, float] = {}
    reported_ambiguous: set[str] = set()

    def report(code: str, message: str) -> None:
        logger.warning(message, extra={"code": code})
        if on_issue is not None:
            on_issue(code, message)

    for header, value in row.items():
        candidate = re.sub(r"_", "-", normalize_header(header))
        if not _DATE_HEADER_RE.fullmatch(candidate):
            continue
        day = coerce_date(candidate, day_first)
        if day is None:
            continue
        if is_ambiguous_date(candidate) and candidate not in reported_ambiguous:
            reported_ambiguous.add(candidate)
            report(
                "AMBIGUOUS_DATE",
                f"Ambiguous date {candidate!r} interpreted as "
                f"{'day-first' if day_first else 'month-first'}",
            )
        if is_blank(value):
            continue
        hours = _coerce_hours(value)
        if hours is None:
            report(
                "INVALID_TIME_ENTRY",
                f"Skipping invalid daily hours in column {header!r}: {value!r}",
            )
            continue
        if hours < 0:
            report("NEGATIVE_HOURS", f"Negative hours clamped to zero on {day}")
            hours = 0.0
        if day in result:
            report("MERGED_PARTIAL_DAY", f"Aggregated multiple partial-day entries on {day}")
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
        source_rows: dict[tuple[str, str, str], int] = {}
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
                source_rows[self._task_key(task)] = int(record["row_number"])

        # Trim to as_of BEFORE auditing date windows and missing log days so the
        # quality report reflects the delivered snapshot, not the raw workbook.
        tasks = self._apply_filters(tasks, as_of)
        self._audit_task_dates(tasks, quality, source_rows)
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
        row_number = record.get("row_number")
        quality.add(
            DataQualityIssue(
                code=code,
                severity=severity,  # type: ignore[arg-type]
                developer=str(record.get("developer") or "(unknown)"),
                task=str(record.get("task") or "(unknown)"),
                message=message,
                source_row=int(row_number) if row_number is not None and not is_blank(row_number) else None,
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
            if not is_blank(raw_status) and not SprintStatus.is_known(raw_status):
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
        dev_col, task_col = mapping["developer"], mapping["task"]
        for field in _DATE_FIELDS:
            column = mapping.get(field)
            if column is None:
                frame[f"{field}_parsed"] = None
                continue
            frame[f"{field}_parsed"] = frame[column].map(
                lambda value: coerce_date(value, day_first)
            )
            for row_number, raw, dev_name, task_name in zip(
                frame["row_number"], frame[column], frame[dev_col], frame[task_col]
            ):
                if is_ambiguous_date(raw):
                    self._issue(
                        quality, "AMBIGUOUS_DATE", "warning",
                        {"row_number": row_number, "developer": dev_name, "task": task_name},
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

        duplicate_keys = [dev_col, task_col]
        if "sprint" in mapping:
            duplicate_keys.append(mapping["sprint"])
        key_frame = pd.DataFrame(
            {
                f"_dup_key_{index}": frame[column].map(self._normalize_dup_key)
                for index, column in enumerate(duplicate_keys)
            }
        )
        frame["_duplicate"] = key_frame.duplicated(keep="first")
        frame["row_number"] = pd.to_numeric(frame["row_number"], errors="coerce").astype("Int64")
        logger.debug(
            "Normalized ingestion frame",
            extra={"rows": len(frame), "columns": len(frame.columns), "dtypes": str(frame.dtypes.to_dict())},
        )
        return frame

    @staticmethod
    def _normalize_dup_key(value: Any) -> str:
        return "" if is_blank(value) else str(value).strip().casefold()

    @staticmethod
    def _task_key(task: Task) -> tuple[str, str, str]:
        return task.developer, task.task, task.sprint

    def _audit_task_dates(
        self,
        tasks: Iterable[Task],
        quality: DataQualityReport,
        source_rows: Mapping[tuple[str, str, str], int],
    ) -> None:
        """Emit date/window/log-gap warnings on the final, filtered task set."""
        for task in tasks:
            record: dict[str, Any] = {
                "developer": task.developer,
                "task": task.task,
                "row_number": source_rows.get(self._task_key(task)),
            }
            start, end = task.start_date, task.end_date
            if start is None:
                self._issue(quality, "MISSING_START_DATE", "warning", record, "No start date")
            if end is None:
                self._issue(quality, "MISSING_END_DATE", "warning", record, "No end date")

            for day in task.time_spent:
                if (start and day < start) or (end and day > end):
                    self._issue(
                        quality, "HOURS_OUTSIDE_WINDOW", "warning", record,
                        f"Logged hours on {day} fall outside start/end dates",
                    )

            if start and end and start <= end:
                span = (end - start).days + 1
                limit = min(span, MAX_MISSING_LOG_SCAN_DAYS)
                missing = [
                    start + timedelta(days=offset)
                    for offset in range(limit)
                    if (start + timedelta(days=offset)) not in task.time_spent
                ]
                if missing:
                    preview = ", ".join(day.isoformat() for day in missing[:5])
                    suffix = " ..." if len(missing) > 5 or span > limit else ""
                    self._issue(
                        quality, "MISSING_LOG_DAYS", "warning", record,
                        f"{len(missing)} day(s) without effort logs in {start}..{end}: {preview}{suffix}",
                    )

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

        def report(code: str, message: str) -> None:
            self._issue(quality, code, "warning", record, message)

        day_first = self.config.input.day_first
        time_spent = parse_time_spent(record.get("time_spent"), report, day_first)
        for day, hours in parse_daily_columns(record, day_first, report).items():
            if day in time_spent:
                report("MERGED_PARTIAL_DAY", f"Aggregated multiple partial-day entries on {day}")
            time_spent[day] = round(time_spent.get(day, 0.0) + hours, 4)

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
        end_candidates = [candidate for candidate in (as_of, filters.end_date) if candidate is not None]
        end = min(end_candidates) if end_candidates else None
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
