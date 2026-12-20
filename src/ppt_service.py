"""Template-driven PowerPoint assembly (Service / View layer).

Uses ``python-pptx`` to preserve corporate branding: theme colors and fonts are
read from the master, title placeholder formatting is retained, and every
element has manual coordinate fallbacks. Developer task lists paginate across
slides so large datasets never clip. Per-slide failures are isolated.
"""

from __future__ import annotations

import logging
import os
import tempfile
import xml.etree.ElementTree as ET
from copy import deepcopy
from datetime import date, datetime
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.slide import Slide, SlideLayout
from pptx.table import _Cell
from pptx.util import Inches, Pt

from src.models import (
    AppConfig,
    DataQualityReport,
    DeveloperRollup,
    ExecutiveSummary,
    LLMInsights,
    LLMResult,
    SprintStatus,
    Task,
)

logger = logging.getLogger(__name__)

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x29, 0x80, 0xB9)
GREEN = RGBColor(0x27, 0xAE, 0x60)
RED = RGBColor(0xC0, 0x39, 0x2B)
GREY = RGBColor(0x7F, 0x8C, 0x8D)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

STATUS_COLORS: dict[SprintStatus, RGBColor] = {
    SprintStatus.DONE: GREEN,
    SprintStatus.IN_PROGRESS: BLUE,
    SprintStatus.BLOCKED: RED,
    SprintStatus.TO_DO: GREY,
}

_A_NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
MAX_ROWS_PER_SLIDE = 10
MAX_TEMPLATE_TABLE_ROWS = 14


class PPTService:
    """Builds the executive slide followed by one or more slides per developer."""

    def __init__(self, config: AppConfig) -> None:
        self.config = config
        self._slide_no = 0
        self._primary = NAVY
        self._accent = BLUE
        self._font_name: str | None = None
        self._stamp = ""

    # -- public API ---------------------------------------------------------- #
    def build(
        self,
        tasks: list[Task],
        executive: ExecutiveSummary,
        insights: dict[str, LLMResult],
        quality: DataQualityReport,
        output_path: Path,
        run_id: str,
        template_path: Path | None = None,
        sprint_summaries: list[ExecutiveSummary] | None = None,
    ) -> Path:
        prs = self._load_presentation(template_path)
        self._read_theme(prs)
        self._slide_no = 0
        self._stamp = self._format_timestamp(executive.generated_at)
        self._rollups = {r.developer: r for r in executive.developers}
        self._quality = quality

        if self._has_marker_template(prs):
            return self._export_markers(prs, tasks, executive, insights, output_path, run_id)

        for summary in sprint_summaries or [executive]:
            self._add_executive_slide(prs, summary)

        by_developer: dict[str, list[Task]] = {}
        for task in tasks:
            by_developer.setdefault(task.developer, []).append(task)

        for developer in sorted(by_developer):
            try:
                self._add_developer_slides(
                    prs,
                    developer,
                    by_developer[developer],
                    insights.get(developer),
                )
            except Exception as exc:  # isolate per-developer failures
                logger.exception(
                    "Failed to build developer slides; skipping",
                    extra={"developer": developer, "error": str(exc)},
                )

        self._add_footers(prs, run_id)
        self._set_properties(prs, executive, run_id)
        return self._save(prs, output_path, run_id)

    # -- template / theme ---------------------------------------------------- #
    def _load_presentation(self, template_path: Path | None) -> Presentation:
        if template_path is not None and template_path.is_file():
            try:
                prs = Presentation(str(template_path))
                logger.info("Loaded corporate template", extra={"path": str(template_path)})
                return prs
            except Exception as exc:
                logger.warning(
                    "Template invalid; falling back to blank presentation",
                    extra={"path": str(template_path), "error": str(exc)},
                )
        logger.info("Using blank presentation (no template)")
        return Presentation()

    def _read_theme(self, prs: Presentation) -> None:
        """Read accent/dark colors and major font from the template theme."""
        try:
            master = prs.slide_masters[0]
            theme = ET.fromstring(master.part.part_related_by(RT.THEME).blob)
            scheme = theme.find(".//a:clrScheme", _A_NS)
            colors: dict[str, RGBColor] = {}
            if scheme is not None:
                for child in scheme:
                    name = child.tag.split("}")[-1]
                    srgb = child.find("a:srgbClr", _A_NS)
                    sys_clr = child.find("a:sysClr", _A_NS)
                    value = (
                        srgb.get("val")
                        if srgb is not None
                        else (sys_clr.get("lastClr") if sys_clr is not None else None)
                    )
                    if value:
                        colors[name] = RGBColor.from_string(value)
            self._primary = colors.get("dk1", colors.get("accent1", NAVY))
            self._accent = colors.get("accent1", BLUE)
            major_font = theme.find(".//a:majorFont/a:latin", _A_NS)
            if major_font is not None and major_font.get("typeface"):
                self._font_name = major_font.get("typeface")
            logger.debug(
                "Theme applied",
                extra={"primary": str(self._primary), "accent": str(self._accent), "font": self._font_name},
            )
        except Exception as exc:
            logger.warning("Could not read template theme; using fallbacks", extra={"error": str(exc)})

    def _format_timestamp(self, moment: datetime) -> str:
        try:
            zone = ZoneInfo(self.config.runtime.timezone)
            local = moment.astimezone(zone)
        except Exception:
            local = moment
        return local.strftime("%Y-%m-%d %H:%M %Z").strip()

    # -- marker-based templates (Java {{token}} contract) -------------------- #
    @staticmethod
    def _slide_text(slide: Slide) -> str:
        parts = [
            shape.text for shape in slide.shapes
            if getattr(shape, "has_text_frame", False)
        ]
        for shape in slide.shapes:
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    parts.extend(cell.text for cell in row.cells)
        return "\n".join(parts)

    def _marker_slides(
        self, prs: Presentation
    ) -> tuple[Slide | None, Slide | None, Slide | None]:
        title_slide = summary_slide = chart_slide = None
        for slide in prs.slides:
            text = self._slide_text(slide)
            has_table = any(getattr(shape, "has_table", False) for shape in slide.shapes)
            if title_slide is None and "{{title}}" in text:
                title_slide = slide
            elif chart_slide is None and "{{chart}}" in text:
                chart_slide = slide  # kept only for removal; charts are disabled
            elif summary_slide is None and ("{{summary}}" in text or has_table):
                summary_slide = slide
        return title_slide, summary_slide, chart_slide

    def _has_marker_template(self, prs: Presentation) -> bool:
        title_slide, summary_slide, _ = self._marker_slides(prs)
        if title_slide is None or summary_slide is None:
            return False
        logger.info("Using marker-based template export")
        return True

    @staticmethod
    def _replace_tokens(slide: Slide, tokens: dict[str, str]) -> None:
        def apply(text: str) -> str:
            for token, value in tokens.items():
                text = text.replace(token, value)
            return text

        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        updated = apply(run.text)
                        if updated != run.text:
                            run.text = updated
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        for paragraph in cell.text_frame.paragraphs:
                            for run in paragraph.runs:
                                updated = apply(run.text)
                                if updated != run.text:
                                    run.text = updated

    @staticmethod
    def _clone_slide(prs: Presentation, source: Slide) -> Slide:
        destination = prs.slides.add_slide(source.slide_layout)
        for shape in list(destination.shapes):
            destination.shapes._spTree.remove(shape._element)
        for shape in source.shapes:
            destination.shapes._spTree.append(deepcopy(shape._element))
        return destination

    @staticmethod
    def _remove_slide(prs: Presentation, slide: Slide) -> None:
        for index, candidate in enumerate(prs.slides):
            if candidate is slide:
                slide_id = prs.slides._sldIdLst[index]
                prs.part.drop_rel(slide_id.rId)
                prs.slides._sldIdLst.remove(slide_id)
                return

    @staticmethod
    def _find_table(slide: Slide) -> Any:
        for shape in slide.shapes:
            if getattr(shape, "has_table", False):
                return shape.table
        return None

    def _fill_template_table(self, table: Any, tasks: list[Task]) -> None:
        for task in tasks[:MAX_TEMPLATE_TABLE_ROWS]:
            values = [
                task.task,
                task.sprint,
                task.status.value,
                task.start_date.isoformat() if task.start_date else "-",
                task.end_date.isoformat() if task.end_date else "-",
                f"{task.total_hours:.1f}",
            ]
            row = table.add_row()
            for index, value in enumerate(values[: len(table.columns)]):
                row.cells[index].text = value
                for paragraph in row.cells[index].text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(9)
        if len(tasks) > MAX_TEMPLATE_TABLE_ROWS:
            extra = table.add_row()
            extra.cells[0].text = f"... {len(tasks) - MAX_TEMPLATE_TABLE_ROWS} more task(s)"

    def _export_markers(
        self,
        prs: Presentation,
        tasks: list[Task],
        executive: ExecutiveSummary,
        insights: dict[str, LLMResult],
        output_path: Path,
        run_id: str,
    ) -> Path:
        title_slide, summary_slide, chart_slide = self._marker_slides(prs)
        assert summary_slide is not None  # guaranteed by _has_marker_template
        if title_slide is not None:
            self._replace_tokens(
                title_slide,
                {
                    "{{title}}": "Developer Task Report",
                    "{{date}}": executive.generated_at.date().isoformat(),
                },
            )

        by_developer: dict[str, list[Task]] = {}
        for task in tasks:
            by_developer.setdefault(task.developer, []).append(task)

        for developer in sorted(by_developer):
            try:
                clone = self._clone_slide(prs, summary_slide)
                result = insights.get(developer)
                narrative = (
                    result.insights.executive_summary if result
                    else LLMInsights.fallback(
                        developer,
                        self._rollups.get(developer, _empty_rollup(developer)),
                    ).executive_summary
                )
                self._replace_tokens(
                    clone, {"{{developer}}": developer, "{{summary}}": narrative}
                )
                table = self._find_table(clone)
                if table is not None:
                    self._fill_template_table(table, by_developer[developer])
            except Exception as exc:
                logger.exception(
                    "Marker template slide failed; skipping",
                    extra={"developer": developer, "error": str(exc)},
                )

        for slide in (summary_slide, chart_slide):
            if slide is not None:
                self._remove_slide(prs, slide)

        self._set_properties(prs, executive, run_id)
        return self._save(prs, output_path, run_id)

    def _save(self, prs: Presentation, output_path: Path, run_id: str) -> Path:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        descriptor, temp_name = tempfile.mkstemp(
            prefix=f".{output_path.stem}_", suffix=".pptx", dir=str(output_path.parent)
        )
        os.close(descriptor)
        temp_path = Path(temp_name)
        try:
            prs.save(str(temp_path))
            os.replace(temp_path, output_path)
        finally:
            temp_path.unlink(missing_ok=True)
        logger.info(
            "Presentation saved",
            extra={"path": str(output_path), "slides": len(prs.slides), "run_id": run_id},
        )
        return output_path

    # -- scaffolding --------------------------------------------------------- #
    @staticmethod
    def _slide_size(prs: Presentation) -> tuple[float, float]:
        width = prs.slide_width / 914400
        height = prs.slide_height / 914400
        return max(width - 0.8, 4.0), max(height - 1.0, 3.0)

    @staticmethod
    def _pick_layout(prs: Presentation, preferred: tuple[str, ...]) -> SlideLayout:
        for name in preferred:
            for layout in prs.slide_layouts:
                if layout.name.strip().lower() == name.lower():
                    return layout
        for layout in prs.slide_layouts:
            if len(layout.placeholders) == 0:
                return layout
        return prs.slide_layouts[0]

    def _new_slide(self, prs: Presentation) -> Slide:
        slide = prs.slides.add_slide(self._pick_layout(prs, ("Title Only", "Blank", "Title and Content")))
        self._slide_no += 1
        return slide

    def _add_title(self, prs: Presentation, slide: Slide, text: str) -> None:
        """Write into the template placeholder, retaining its run formatting."""
        try:
            title = slide.shapes.title
            if title is not None and title.has_text_frame:
                frame = title.text_frame
                paragraph = frame.paragraphs[0]
                if paragraph.runs:
                    paragraph.runs[0].text = text
                    for run in paragraph.runs[1:]:
                        run.text = ""
                else:
                    paragraph.text = text
                return
        except (AttributeError, IndexError):
            pass
        usable_w, _ = self._slide_size(prs)
        self._textbox(slide, 0.4, 0.3, usable_w, 0.7, text, size=24, bold=True, color=self._primary)

    def _textbox(
        self,
        slide: Slide,
        left: float,
        top: float,
        width: float,
        height: float,
        text: str,
        size: float = 12,
        bold: bool = False,
        color: RGBColor | None = None,
        alignment: object = PP_ALIGN.LEFT,
    ) -> Any:
        box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        frame = box.text_frame
        frame.word_wrap = True
        frame.vertical_anchor = MSO_ANCHOR.TOP
        for index, line in enumerate(str(text).split("\n")):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.text = line
            paragraph.alignment = alignment
            for run in paragraph.runs:
                run.font.size = Pt(size)
                run.font.bold = bold
                if color is not None:
                    run.font.color.rgb = color
                if self._font_name:
                    run.font.name = self._font_name
        return box

    def _add_table(
        self,
        slide: Slide,
        headers: list[str],
        rows: list[list[str]],
        left: float,
        top: float,
        width: float,
        height: float,
        row_colors: list[RGBColor | None] | None = None,
        font_size: float = 10,
    ) -> Any:
        shape = slide.shapes.add_table(
            len(rows) + 1, len(headers), Inches(left), Inches(top), Inches(width), Inches(height)
        )
        table = shape.table
        for col_index, header in enumerate(headers):
            cell = table.cell(0, col_index)
            cell.text = header
            _style_cell(cell, self._primary, WHITE, bold=True, size=font_size, font=self._font_name)
        for row_index, row in enumerate(rows, start=1):
            for col_index, value in enumerate(row):
                cell = table.cell(row_index, col_index)
                cell.text = str(value)
                fill = row_colors[row_index - 1] if row_colors else None
                # White text on saturated status fills for readable contrast.
                text_color = WHITE if fill is not None else self._primary
                _style_cell(cell, fill, text_color, bold=False, size=font_size, font=self._font_name)
        return shape

    # -- slides -------------------------------------------------------------- #
    def _add_executive_slide(self, prs: Presentation, summary: ExecutiveSummary) -> None:
        slide = self._new_slide(prs)
        self._add_title(prs, slide, f"Team Executive Summary — {summary.sprint}")

        usable_w, _ = self._slide_size(prs)
        kpis = (
            f"Tasks: {summary.total_tasks}    |    Completed: {summary.done_tasks} "
            f"({summary.completion_rate:.0%})    |    Blocked: {summary.blocked_tasks}\n"
            f"Logged: {summary.total_hours:.1f}h    |    Estimated: {summary.total_estimate_hours:.1f}h"
            f"    |    Remaining: {summary.total_remaining_hours:.1f}h"
            f"    |    Velocity: {summary.average_velocity:.2f} h/day"
        )
        self._textbox(slide, 0.4, 1.0, usable_w, 0.8, kpis, size=12, bold=True, color=self._accent)

        headers = ["Developer", "Tasks", "Done", "Blocked", "Completion", "Hours", "Est.", "Rem."]
        rows = [
            [
                r.developer, str(r.total_tasks), str(r.done_tasks), str(r.blocked_tasks),
                f"{r.completion_rate:.0%}", f"{r.total_hours:.1f}",
                f"{r.estimate_hours:.1f}", f"{r.remaining_hours:.1f}",
            ]
            for r in summary.developers
        ] or [["(no data)", "0", "0", "0", "0%", "0.0", "0.0", "0.0"]]
        table_height = min(3.0, max(1.2, 0.3 * (len(rows) + 1)))
        self._add_table(slide, headers, rows, 0.4, 1.9, usable_w, table_height)

        quality_counts = self._quality.counts_by_code()
        quality_text = (
            "Data quality: " + (", ".join(f"{k}={v}" for k, v in quality_counts.items()) or "no issues")
            + f" | skipped rows: {self._quality.skipped_rows}"
        )
        self._textbox(slide, 0.4, 1.9 + table_height + 0.15, usable_w, 0.5, quality_text,
                      size=9, color=GREY)

    def _add_developer_slides(
        self,
        prs: Presentation,
        developer: str,
        tasks: list[Task],
        result: LLMResult | None,
    ) -> None:
        sprint = tasks[0].sprint if tasks else "Unknown"
        ordered = sorted(tasks, key=lambda t: (t.end_date or date.max, t.task))
        chunks = [ordered[i : i + MAX_ROWS_PER_SLIDE] for i in range(0, len(ordered), MAX_ROWS_PER_SLIDE)] or [[]]
        dev_issues = [i for i in self._quality.issues if i.developer == developer]

        for index, chunk in enumerate(chunks):
            slide = self._new_slide(prs)
            title = f"{developer} — {sprint} Report" + (" (cont.)" if index else "")
            self._add_title(prs, slide, title)
            usable_w, usable_h = self._slide_size(prs)
            last = index == len(chunks) - 1

            headers = ["Task", "Status", "Hours", "Est.", "Points", "Start", "End"]
            rows = [
                [
                    task.task,
                    task.status.value,
                    f"{task.total_hours:.1f}",
                    f"{task.estimate_hours:g}" if task.estimate_hours is not None else "—",
                    f"{task.story_points:g}" if task.story_points is not None else "—",
                    task.start_date.isoformat() if task.start_date else "—",
                    task.end_date.isoformat() if task.end_date else "—",
                ]
                for task in chunk
            ] or [["(no tasks)", "—", "0", "—", "—", "—", "—"]]
            colors = [STATUS_COLORS.get(task.status) for task in chunk] or [None]
            font_size = 10 if len(rows) <= 8 else 8
            table_height = min(3.4, max(1.0, 0.32 * (len(rows) + 1)))
            self._add_table(
                slide, headers, rows, 0.4, 1.0, usable_w, table_height,
                row_colors=colors, font_size=font_size,
            )

            if last:
                insight = result.insights if result else LLMInsights.fallback(
                    developer, self._rollups.get(developer, _empty_rollup(developer))
                )
                note = ""
                if dev_issues:
                    note = f"\nData-quality notes: {len(dev_issues)} item(s) — " + "; ".join(
                        issue.message[:80] for issue in dev_issues[:3]
                    )
                text = (
                    "Executive Summary:\n" + insight.executive_summary
                    + "\n\nHighlights:\n" + "\n".join(f"• {item}" for item in insight.highlights)
                    + "\n\nBlockers / Risks:\n" + "\n".join(f"• {item}" for item in insight.blockers_risks)
                    + note
                )
                box_top = 1.0 + table_height + 0.2
                box_height = max(1.0, usable_h - (box_top - 0.4))
                self._textbox(slide, 0.4, box_top, usable_w, box_height, text, size=10, color=self._primary)

    def _add_footers(self, prs: Presentation, run_id: str) -> None:
        width = prs.slide_width / 914400
        height = prs.slide_height / 914400
        for number, slide in enumerate(prs.slides, start=1):
            self._textbox(
                slide, 0.4, height - 0.45, width - 1.2, 0.3,
                f"Generated {self._stamp} • run {run_id}",
                size=8, color=GREY,
            )
            self._textbox(
                slide, width - 0.9, height - 0.45, 0.5, 0.3,
                str(number), size=8, color=GREY, alignment=PP_ALIGN.RIGHT,
            )

    def _set_properties(self, prs: Presentation, summary: ExecutiveSummary, run_id: str) -> None:
        props = prs.core_properties
        props.title = f"Sprint Report — {summary.sprint}"
        props.subject = "Sprint executive summary and developer rollups"
        props.author = "Sprint Reporting"
        props.keywords = f"sprint;report;{run_id}"
        props.comments = f"Generated {self._stamp}; {summary.total_tasks} tasks"
        created = summary.generated_at.replace(tzinfo=None)
        props.created = created
        props.modified = created


def _style_cell(
    cell: _Cell,
    fill: RGBColor | None,
    text_color: RGBColor,
    bold: bool,
    size: float,
    font: str | None,
) -> None:
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    for paragraph in cell.text_frame.paragraphs:
        for run in paragraph.runs:
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = text_color
            if font:
                run.font.name = font


def _empty_rollup(developer: str) -> DeveloperRollup:
    return DeveloperRollup(
        developer=developer, total_tasks=0, done_tasks=0, blocked_tasks=0,
        completion_rate=0.0, total_hours=0.0, estimate_hours=0.0,
        remaining_hours=0.0, velocity_hours_per_day=0.0,
    )
