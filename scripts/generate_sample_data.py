"""Generate a sample workbook and a blank branded template for local runs.

Usage:
    python scripts/generate_sample_data.py
"""

from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]


def main() -> None:
    data_dir = ROOT / "data"
    templates_dir = ROOT / "templates"
    data_dir.mkdir(exist_ok=True)
    templates_dir.mkdir(exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Sprint"
    ws.append([
        "Developer",
        "Task",
        "Sprint",
        "Status",
        "Assigned Date",
        "Start Date",
        "End Date",
        "Time Spent",
        "Estimate Hours",
        "Story Points",
        "Remaining Hours",
    ])
    rows = [
        ("Ada Lovelace", "Design schema", "Sprint 12", "Done",
         date(2026, 6, 1), date(2026, 6, 1), date(2026, 6, 3),
         "2026-06-01: 4h, 2026-06-02: 3h, 2026-06-03: 2h", 10, 5, 0),
        ("Ada Lovelace", "Build API", "Sprint 12", "In-progress",
         date(2026, 6, 2), date(2026, 6, 3), None,
         '{"2026-06-03": 5, "2026-06-04": 4}', 16, 8, 7),
        ("Ada Lovelace", "Fix auth bug", "Sprint 12", "Blocked",
         date(2026, 6, 4), date(2026, 6, 4), None, "2026-06-04: 1h", 3, 2, 2),
        ("Grace Hopper", "Compiler pass", "Sprint 12", "Done",
         date(2026, 6, 1), date(2026, 6, 1), date(2026, 6, 2),
         "2026-06-01: 6h, 2026-06-02: 4h", 12, 5, 0),
        ("Grace Hopper", "Write docs", "Sprint 12", "To Do",
         date(2026, 6, 3), None, None, "", 6, 3, 6),
    ]
    for row in rows:
        ws.append(row)
    excel_path = data_dir / "sprint_data.xlsx"
    wb.save(excel_path)

    template_path = templates_dir / "template.pptx"
    Presentation().save(template_path)
    print(f"Created {excel_path}")
    print(f"Created {template_path}")


if __name__ == "__main__":
    main()
