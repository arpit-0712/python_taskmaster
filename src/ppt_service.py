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
from collections.abc import Callable
from copy import deepcopy
from datetime import date, datetime
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.slide import Slide, SlideLayout
from pptx.table import _Cell
from pptx.util import Inches, Pt

from src.models import (
    AppConfig,
    DataQualityIssue,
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
        self._primary = NAVY
        self._accent = BLUE
        self._font_name: str | None = None
        self._stamp = ""
        self._tasks: list[Task] = []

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
        self._stamp = self._format_timestamp(executive.generated_at)
        self._rollups = {r.developer: r for r in executive.developers}
        self._quality = quality
        self._tasks = tasks

        if self._has_marker_template(prs):
            return self._export_markers(
                prs, tasks, executive, insights, output_path, run_id, sprint_summaries
            )

        for summary in sprint_summaries or [executive]:
            sprint_tasks = [t for t in tasks if t.sprint == summary.sprint]
            self._add_executive_slide(prs, summary, sprint_tasks)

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
    def _apply_tokens(frame: Any, apply: Callable[[str], str]) -> None:
        """Replace tokens across whole paragraphs, even when split over multiple runs."""
        for paragraph in frame.paragraphs:
            runs = paragraph.runs
            if not runs:
                continue
            original = "".join(run.text for run in runs)
            updated = apply(original)
            if updated == original:
                continue
            runs[0].text = updated  # preserves first-run formatting
            for run in runs[1:]:
                run.text = ""

    @classmethod
    def _replace_tokens(cls, slide: Slide, tokens: dict[str, str]) -> None:
        def apply(text: str) -> str:
            for token, value in tokens.items():
                text = text.replace(token, value)
            return text

        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                cls._apply_tokens(shape.text_frame, apply)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        cls._apply_tokens(cell.text_frame, apply)

    @staticmethod
    def _clone_slide(prs: Presentation, source: Slide) -> Slide:
        destination = prs.slides.add_slide(source.slide_layout)
        for shape in list(destination.shapes):
            destination.shapes._spTree.remove(shape._element)

        # Copy slide relationships (images, hyperlinks, charts, ...) so the
        # copied XML references resolve in the destination slide. Remap rIds if
        # the destination already uses one of the source's relationship IDs.
        source_rels = source.part.rels
        dest_rels = destination.part.rels
        rel_map: dict[str, str] = {}

        def rel_key(rId: str) -> int:
            return int(rId[3:]) if rId.startswith("rId") and rId[3:].isdigit() else 0

        for rId in sorted(source_rels.keys(), key=rel_key):
            rel = source_rels[rId]
            if rel.reltype in (RT.NOTES_SLIDE, RT.SLIDE_LAYOUT):
                continue
            if rel.is_external:
                new_rId = dest_rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
            else:
                new_rId = dest_rels.get_or_add(rel.reltype, rel.target_part)
            rel_map[rId] = new_rId

        rel_attrs = (qn("r:embed"), qn("r:link"), qn("r:id"))
        for shape in source.shapes:
            element = deepcopy(shape._element)
            if rel_map:
                for node in element.iter():
                    for attr in rel_attrs:
                        old_rId = node.get(attr)
                        if old_rId in rel_map and rel_map[old_rId] != old_rId:
                            node.set(attr, rel_map[old_rId])
            destination.shapes._spTree.append(element)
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
        tbl = table._tbl
        tr_lst = tbl.tr_lst
        if not tr_lst:
            return
        # Retain the header row, use a data row (or the header) as a formatting
        # template, and clear any pre-populated template data rows.
        template_tr = deepcopy(tr_lst[1] if len(tr_lst) > 1 else tr_lst[0])
        for tr in list(tr_lst[1:]):
            tbl.remove(tr)

        col_count = len(table.columns)

        def append_row(values: list[str]) -> None:
            new_tr = deepcopy(template_tr)
            for tc in list(new_tr.tc_lst[col_count:]):
                new_tr.remove(tc)
            while len(new_tr.tc_lst) < col_count:
                new_tr.add_tc()
            tbl.append(new_tr)
            row_index = len(tbl.tr_lst) - 1
            for index in range(col_count):
                cell = table.cell(row_index, index)
                cell.text = values[index] if index < len(values) else "-"
                for paragraph in cell.text_frame.paragraphs:
                    for run in paragraph.runs:
                        run.font.size = Pt(9)

        for task in tasks[:MAX_TEMPLATE_TABLE_ROWS]:
            append_row([
                task.task,
                task.sprint,
                task.status.value,
                task.start_date.isoformat() if task.start_date else "-",
                task.end_date.isoformat() if task.end_date else "-",
                f"{task.total_hours:.1f}",
                task.developer,
                f"{task.estimate_hours:g}" if task.estimate_hours is not None else "-",
                f"{task.story_points:g}" if task.story_points is not None else "-",
                f"{task.remaining_effort:g}" if task.remaining_effort is not None else "-",
            ])
        if len(tasks) > MAX_TEMPLATE_TABLE_ROWS:
            extra = [f"... {len(tasks) - MAX_TEMPLATE_TABLE_ROWS} more task(s)"] + ["-"] * (
                col_count - 1
            )
            append_row(extra)

    @staticmethod
    def _executive_marker_text(summary: ExecutiveSummary) -> str:
        return (
            f"Sprint {summary.sprint}: {summary.total_tasks} task(s), "
            f"{summary.done_tasks} done ({summary.completion_rate:.0%}), "
            f"{summary.blocked_tasks} blocked, {summary.total_hours:.1f}h logged."
        )

    def _emit_marker_developer_slides(
        self,
        prs: Presentation,
        summary_slide: Slide,
        tasks: list[Task],
        insights: dict[str, LLMResult],
        sprint: str | None = None,
    ) -> None:
        by_developer: dict[str, list[Task]] = {}
        for task in tasks:
            by_developer.setdefault(task.developer, []).append(task)

        for developer in sorted(by_developer):
            try:
                clone = self._clone_slide(prs, summary_slide)
                result = insights.get(developer)
                dev_tasks = by_developer[developer]
                rollup = (
                    DeveloperRollup.from_tasks(developer, dev_tasks)
                    if sprint is not None
                    else self._rollups.get(developer, _empty_rollup(developer))
                )
                narrative = (
                    result.insights.executive_summary if result
                    else LLMInsights.fallback(developer, rollup).executive_summary
                )
                self._replace_tokens(
                    clone,
                    {
                        "{{developer}}": developer,
                        "{{summary}}": narrative,
                        "{{sprint}}": sprint or "",
                        "{{title}}": f"{developer} — {sprint} Report" if sprint else f"{developer} Report",
                    },
                )
                table = self._find_table(clone)
                if table is not None:
                    self._fill_template_table(table, dev_tasks)
            except Exception as exc:
                logger.exception(
                    "Marker template slide failed; skipping",
                    extra={"developer": developer, "error": str(exc)},
                )

    def _export_markers(
        self,
        prs: Presentation,
        tasks: list[Task],
        executive: ExecutiveSummary,
        insights: dict[str, LLMResult],
        output_path: Path,
        run_id: str,
        sprint_summaries: list[ExecutiveSummary] | None = None,
    ) -> Path:
        title_slide, summary_slide, chart_slide = self._marker_slides(prs)
        assert summary_slide is not None  # guaranteed by _has_marker_template
        summaries = sprint_summaries or [executive]
        multiple = len(summaries) > 1

        # Clone all title sections before mutating the original title slide.
        title_slides: list[Slide] = []
        if title_slide is not None:
            title_slides = [title_slide] + [
                self._clone_slide(prs, title_slide) for _ in range(len(summaries) - 1)
            ]
        for slide, summary in zip(title_slides, summaries):
            self._replace_tokens(
                slide,
                {
                    "{{title}}": (
                        f"Developer Task Report — {summary.sprint}" if multiple
                        else "Developer Task Report"
                    ),
                    "{{date}}": summary.generated_at.date().isoformat(),
                    "{{sprint}}": summary.sprint,
                    "{{summary}}": self._executive_marker_text(summary),
                },
            )

        if multiple:
            for summary in summaries:
                sprint_tasks = [t for t in tasks if t.sprint == summary.sprint]
                self._emit_marker_developer_slides(
                    prs, summary_slide, sprint_tasks, insights, sprint=summary.sprint
                )
        else:
            self._emit_marker_developer_slides(prs, summary_slide, tasks, insights)

        for slide in (summary_slide, chart_slide):
            if slide is not None:
                self._remove_slide(prs, slide)

        self._add_footers(prs, run_id)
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
        return prs.slides.add_slide(
            self._pick_layout(prs, ("Title Only", "Blank", "Title and Content"))
        )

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
                for extra in frame.paragraphs[1:]:
                    frame._txBody.remove(extra._p)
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
    @staticmethod
    def _source_rows_of(tasks: list[Task]) -> set[int]:
        return {
            int(value) for task in tasks
            if (value := getattr(task, "source_row", None)) is not None
        }

    def _quality_issue_matches(
        self,
        issue: DataQualityIssue,
        keys: set[tuple[str, str]],
        developers: set[str],
        source_rows: set[int],
    ) -> bool:
        return (
            (issue.developer, issue.task) in keys
            or (issue.source_row is not None and issue.source_row in source_rows)
            or (issue.developer in developers and issue.task in ("", "(unknown)"))
        )

    def _quality_counts_for_tasks(self, tasks: list[Task]) -> dict[str, int]:
        """Count issues attributable to *tasks*, falling back to global counts."""
        global_counts = self._quality.counts_by_code()
        issues = self._quality.issues
        if not tasks or not issues:
            return global_counts

        all_tasks = self._tasks or tasks
        all_keys = {(t.developer, t.task) for t in all_tasks}
        all_devs = {t.developer for t in all_tasks}
        all_rows = self._source_rows_of(all_tasks)
        if not any(self._quality_issue_matches(i, all_keys, all_devs, all_rows) for i in issues):
            # Issues cannot be tied to any task (e.g. skipped-row issues).
            return global_counts

        keys = {(t.developer, t.task) for t in tasks}
        developers = {t.developer for t in tasks}
        rows = self._source_rows_of(tasks)
        counts: dict[str, int] = {}
        for issue in issues:
            if self._quality_issue_matches(issue, keys, developers, rows):
                counts[issue.code] = counts.get(issue.code, 0) + 1
        return dict(sorted(counts.items()))

    def _add_executive_slide(
        self, prs: Presentation, summary: ExecutiveSummary, tasks: list[Task] | None = None
    ) -> None:
        usable_w, _ = self._slide_size(prs)
        slide_h = prs.slide_height / 914400
        max_table_h = max(1.2, slide_h - 0.45 - 0.15 - 0.5 - 0.1 - 1.9)
        headers = ["Developer", "Tasks", "Done", "Blocked", "Completion", "Hours", "Est.", "Rem."]
        all_rows = [
            [
                r.developer, str(r.total_tasks), str(r.done_tasks), str(r.blocked_tasks),
                f"{r.completion_rate:.0%}", f"{r.total_hours:.1f}",
                f"{r.estimate_hours:.1f}", f"{r.remaining_hours:.1f}",
            ]
            for r in summary.developers
        ] or [["(no data)", "0", "0", "0", "0%", "0.0", "0.0", "0.0"]]
        chunks = [
            all_rows[i : i + MAX_ROWS_PER_SLIDE]
            for i in range(0, len(all_rows), MAX_ROWS_PER_SLIDE)
        ]
        quality_counts = self._quality_counts_for_tasks(tasks or [])
        quality_text = (
            "Data quality: " + (", ".join(f"{k}={v}" for k, v in quality_counts.items()) or "no issues")
            + f" | skipped rows: {self._quality.skipped_rows}"
        )

        for index, rows in enumerate(chunks):
            slide = self._new_slide(prs)
            self._add_title(
                prs,
                slide,
                f"Team Executive Summary — {summary.sprint}" + (" (cont.)" if index else ""),
            )
            if index == 0:
                kpis = (
                    f"Tasks: {summary.total_tasks}    |    Completed: {summary.done_tasks} "
                    f"({summary.completion_rate:.0%})    |    Blocked: {summary.blocked_tasks}\n"
                    f"Logged: {summary.total_hours:.1f}h    |    Estimated: {summary.total_estimate_hours:.1f}h"
                    f"    |    Remaining: {summary.total_remaining_hours:.1f}h"
                    f"    |    Velocity: {summary.average_velocity:.2f} h/day"
                )
                self._textbox(slide, 0.4, 1.0, usable_w, 0.8, kpis, size=12, bold=True,
                              color=self._accent)
            table_height = min(3.4, max_table_h, max(1.2, 0.3 * (len(rows) + 1)))
            self._add_table(slide, headers, rows, 0.4, 1.9, usable_w, table_height)
            if index == len(chunks) - 1:
                self._textbox(slide, 0.4, 1.9 + table_height + 0.15, usable_w, 0.5, quality_text,
                              size=9, color=GREY)

    def _add_developer_slides(
        self,
        prs: Presentation,
        developer: str,
        tasks: list[Task],
        result: LLMResult | None,
    ) -> None:
        sprints = sorted({t.sprint for t in tasks})
        sprint_label = ", ".join(sprints) if sprints else "Unknown"
        ordered = sorted(tasks, key=lambda t: (t.end_date or date.max, t.task))
        chunks = [ordered[i : i + MAX_ROWS_PER_SLIDE] for i in range(0, len(ordered), MAX_ROWS_PER_SLIDE)] or [[]]
        dev_issues = [i for i in self._quality.issues if i.developer == developer]
        usable_w, _ = self._slide_size(prs)
        footer_top = prs.slide_height / 914400 - 0.45
        max_table_h = max(1.0, footer_top - 0.1 - 1.0 - 0.2 - 1.0)

        for index, chunk in enumerate(chunks):
            slide = self._new_slide(prs)
            title = f"{developer} — {sprint_label} Report" + (" (cont.)" if index else "")
            self._add_title(prs, slide, title)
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
            table_height = min(3.4, max_table_h, max(1.0, 0.32 * (len(rows) + 1)))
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
                box_height = max(0.5, footer_top - 0.1 - box_top)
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
