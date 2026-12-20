"""Shared fixtures: import path and workbook factory."""

from __future__ import annotations

import sys
from collections.abc import Callable
from datetime import date
from pathlib import Path
from typing import Any

import pytest
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

DEFAULT_HEADERS = [
    "Developer", "Task", "Sprint", "Status", "Assigned Date",
    "Start Date", "End Date", "Time Spent", "Estimate Hours",
    "Story Points", "Remaining Hours",
]


@pytest.fixture
def make_workbook(tmp_path: Path) -> Callable[..., Path]:
    def _make(
        rows: list[tuple[Any, ...]],
        headers: list[str] | None = None,
        name: str = "sprint.xlsx",
    ) -> Path:
        path = tmp_path / name
        book = Workbook()
        sheet = book.active
        sheet.append(headers or DEFAULT_HEADERS)
        for row in rows:
            sheet.append(row)
        book.save(path)
        return path
    return _make


@pytest.fixture
def sample_rows() -> list[tuple[Any, ...]]:
    return [
        ("Ada", "Design", "S12", "Done", date(2026, 6, 1), date(2026, 6, 1),
         date(2026, 6, 2), "2026-06-01: 4h, 2026-06-02: 2h", 8, 3, 0),
        ("Ada", "Build", "S12", "In-progress", date(2026, 6, 2), date(2026, 6, 2),
         None, '{"2026-06-02": 3}', 10, 5, 7),
        ("Grace", "Docs", "S12", "To Do", date(2026, 6, 1), None, None, "", 4, 2, 4),
    ]
