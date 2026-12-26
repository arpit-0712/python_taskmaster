"""Tests for deck assembly, pagination, footers and template fallbacks."""

from __future__ import annotations

import base64
from datetime import date
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.presentation import Presentation as PresentationObject
from pptx.util import Inches, Pt

from src.models import (
    AppConfig,
    DataQualityIssue,
    DataQualityReport,
    ExecutiveSummary,
    SprintStatus,
    Task,
)
from src.ppt_service import MAX_TEMPLATE_TABLE_ROWS, PPTService

_PNG_1X1 = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO7+j4sAAAAASUVORK5CYII="
)


def _config(tmp_path: Path, name: str = "deck.pptx") -> AppConfig:
    return AppConfig.model_validate({
        "input": {"excel_path": str(tmp_path / "in.xlsx")},
        "output": {"pptx_path": str(tmp_path / name)},
    })


def _marker_template(path: Path, columns: int = 6, data_rows: int = 0) -> Path:
    prs = Presentation()
    title = prs.slides.add_slide(prs.slide_layouts[6])
    title.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1)).text = \
        "{{title}} — {{date}}"
    summary = prs.slides.add_slide(prs.slide_layouts[6])
    summary.shapes.add_textbox(Inches(1), Inches(0.4), Inches(8), Inches(1)).text = \
        "{{developer}}\n{{summary}}\n{{sprint}}"
    table_shape = summary.shapes.add_table(
        1 + data_rows, columns, Inches(1), Inches(2), Inches(8), Inches(1 + 0.3 * data_rows)
    )
    for row in range(1, 1 + data_rows):
        for col in range(columns):
            table_shape.table.cell(row, col).text = f"stale-{row}-{col}"
    chart = prs.slides.add_slide(prs.slide_layouts[6])
    chart.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1)).text = "{{chart}}"
    prs.save(str(path))
    return path


class TestPPTService:
    def test_deck_structure_and_pagination(self, tmp_path: Path) -> None:
        tasks = [
            Task("Ada", f"Task {i}", "S12", SprintStatus.DONE, None,
                 date(2026, 6, 1), date(2026, 6, 2), 4, 2, None,
                 {date(2026, 6, 1): 4.0})
            for i in range(12)
        ] + [
            Task("Grace", "Docs", "S12", SprintStatus.TO_DO, None, None, None,
                 4, 2, 4, {})
        ]
        summary = ExecutiveSummary.from_tasks(tasks, "S12")
        config = AppConfig.model_validate({
            "input": {"excel_path": str(tmp_path / "in.xlsx")},
            "output": {"pptx_path": str(tmp_path / "deck.pptx")},
        })
        output = tmp_path / "deck.pptx"
        service = PPTService(config)
        service.build(
            tasks=tasks,
            executive=summary,
            insights={},
            quality=DataQualityReport(),
            output_path=output,
            run_id="test-run",
            template_path=None,
        )

        prs = Presentation(str(output))
        # 1 executive + 2 Ada pages (10 + 2) + 1 Grace page.
        assert len(prs.slides) == 4
        first_text = " ".join(
            shape.text for shape in prs.slides[0].shapes if shape.has_text_frame
        )
        assert "Team Executive Summary" in first_text
        assert "Data quality" in first_text

        all_pictures = [
            shape for slide in prs.slides for shape in slide.shapes
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE
        ]
        assert all_pictures == []  # charts intentionally removed

        numbered = sum(
            1 for slide in prs.slides for shape in slide.shapes
            if shape.has_text_frame and shape.text.strip() in {"1", "2", "3", "4"}
        )
        assert numbered >= 4
        assert "test-run" in " ".join(
            shape.text for shape in prs.slides[0].shapes if shape.has_text_frame
        )
        assert "Sprint Report" in prs.core_properties.title

    def test_one_executive_slide_per_sprint(self, tmp_path: Path) -> None:
        tasks = [
            Task("Ada", "T1", "Sprint A", SprintStatus.DONE, None, None, None, 1, 1, None, {}),
            Task("Grace", "T2", "Sprint B", SprintStatus.DONE, None, None, None, 1, 1, None, {}),
        ]
        config = AppConfig.model_validate({
            "input": {"excel_path": str(tmp_path / "in.xlsx")},
            "output": {"pptx_path": str(tmp_path / "sprints.pptx")},
        })
        output = tmp_path / "sprints.pptx"
        service = PPTService(config)
        executive = ExecutiveSummary.from_tasks(tasks, "All Sprints")
        service.build(
            tasks=tasks,
            executive=executive,
            insights={},
            quality=DataQualityReport(),
            output_path=output,
            run_id="sprints",
            template_path=None,
            sprint_summaries=ExecutiveSummary.from_sprints(tasks),
        )
        deck = Presentation(str(output))
        titles = [
            shape.text for slide in deck.slides for shape in slide.shapes
            if shape.has_text_frame and "Executive Summary" in shape.text
        ]
        assert len(deck.slides) == 4  # two exec slides + two developer slides
        assert any("Sprint A" in title for title in titles)
        assert any("Sprint B" in title for title in titles)

    def test_atomic_write_leaves_no_temp_files(self, tmp_path: Path) -> None:
        tasks = [
            Task("Ada", "T", "S", SprintStatus.DONE, None, None, None, 1, 1, None, {})
        ]
        config = AppConfig.model_validate({
            "input": {"excel_path": str(tmp_path / "in.xlsx")},
            "output": {"pptx_path": str(tmp_path / "atomic.pptx")},
        })
        output = tmp_path / "atomic.pptx"
        service = PPTService(config)
        build_args = {
            "tasks": tasks,
            "executive": ExecutiveSummary.from_tasks(tasks, "S"),
            "insights": {},
            "quality": DataQualityReport(),
            "output_path": output,
            "run_id": "atomic",
            "template_path": None,
        }
        service.build(**build_args)
        first = output.read_bytes()
        service.build(**build_args)  # overwrite path must still work
        assert output.is_file()
        assert len(output.read_bytes()) > 0
        assert first  # first deck was persisted before replacement
        assert list(tmp_path.glob(".atomic_*.pptx")) == []

    def test_failed_save_keeps_previous_deck(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        tasks = [
            Task("Ada", "T", "S", SprintStatus.DONE, None, None, None, 1, 1, None, {})
        ]
        config = AppConfig.model_validate({
            "input": {"excel_path": str(tmp_path / "in.xlsx")},
            "output": {"pptx_path": str(tmp_path / "atomic.pptx")},
        })
        output = tmp_path / "atomic.pptx"
        service = PPTService(config)
        build_args = {
            "tasks": tasks,
            "executive": ExecutiveSummary.from_tasks(tasks, "S"),
            "insights": {},
            "quality": DataQualityReport(),
            "output_path": output,
            "run_id": "atomic",
            "template_path": None,
        }
        service.build(**build_args)
        original = output.read_bytes()

        def boom(self: PresentationObject, path: str) -> None:
            raise RuntimeError("simulated disk failure")

        monkeypatch.setattr(PresentationObject, "save", boom)
        with pytest.raises(RuntimeError, match="simulated disk failure"):
            service.build(**build_args)

        assert output.read_bytes() == original
        assert list(tmp_path.glob(".atomic_*.pptx")) == []

    def test_marker_template_clones_summary_slides(self, tmp_path: Path) -> None:
        from pptx.util import Inches

        template = tmp_path / "markers.pptx"
        prs = Presentation()
        title = prs.slides.add_slide(prs.slide_layouts[6])
        title.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1)).text = \
            "{{title}} — {{date}}"
        summary = prs.slides.add_slide(prs.slide_layouts[6])
        box = summary.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        box.text = "{{developer}}\n{{summary}}"
        summary.shapes.add_table(1, 6, Inches(1), Inches(2), Inches(8), Inches(1))
        chart = prs.slides.add_slide(prs.slide_layouts[6])
        chart.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1)).text = "{{chart}}"
        prs.save(str(template))

        tasks = [
            Task("Ada", f"T{i}", "S12", SprintStatus.DONE, None, None, None, 1, 1, None, {})
            for i in range(3)
        ] + [
            Task("Grace", "Docs", "S12", SprintStatus.TO_DO, None, None, None, 2, 1, None, {})
        ]
        config = AppConfig.model_validate({
            "input": {"excel_path": str(tmp_path / "in.xlsx")},
            "output": {"pptx_path": str(tmp_path / "marked.pptx")},
        })
        output = tmp_path / "marked.pptx"
        PPTService(config).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "S12"),
            insights={}, quality=DataQualityReport(), output_path=output,
            run_id="marker", template_path=template,
        )
        deck = Presentation(str(output))
        assert len(deck.slides) == 3  # title + two developer slides; template slides removed
        all_text = "\n".join(
            shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame
        )
        assert "Developer Task Report" in all_text
        assert "Ada" in all_text and "Grace" in all_text
        assert "{{developer}}" not in all_text and "{{summary}}" not in all_text
        assert "{{chart}}" not in all_text

    def test_invalid_template_falls_back(self, tmp_path: Path) -> None:
        tasks = [
            Task("Ada", "T", "S", SprintStatus.DONE, None, None, None, 1, 1, None, {})
        ]
        config = AppConfig.model_validate({
            "input": {"excel_path": str(tmp_path / "in.xlsx")},
            "output": {"pptx_path": str(tmp_path / "deck.pptx")},
        })
        output = tmp_path / "deck2.pptx"
        PPTService(config).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "S"),
            insights={},
            quality=DataQualityReport(source_rows=1),
            output_path=output,
            run_id="bad-template",
            template_path=tmp_path / "missing.pptx",
        )
        assert len(Presentation(str(output)).slides) == 2

    def test_marker_template_fills_table_columns_and_clears_stale_rows(self, tmp_path: Path) -> None:
        template = _marker_template(tmp_path / "markers.pptx", columns=8, data_rows=2)
        tasks = [
            Task("Ada", f"Task {i}", "S12", SprintStatus.DONE, None,
                 date(2026, 6, 1), date(2026, 6, 2), 4, 2, None,
                 {date(2026, 6, 1): 3.0})
            for i in range(3)
        ]
        output = tmp_path / "filled.pptx"
        PPTService(_config(tmp_path)).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "S12"),
            insights={},
            quality=DataQualityReport(),
            output_path=output,
            run_id="fill",
            template_path=template,
        )
        deck = Presentation(str(output))
        assert len(deck.slides) == 2  # title + Ada; template slides removed
        tables = [shape.table for shape in deck.slides[1].shapes if shape.has_table]
        assert len(tables) == 1
        table = tables[0]
        assert len(table.columns) == 8
        assert len(table.rows) == 4  # header + 3 task rows, stale rows cleared
        assert [cell.text for cell in table.rows[1].cells] == [
            "Task 0", "S12", "Done", "2026-06-01", "2026-06-02",
            "3.0", "Ada", "4",
        ]
        all_text = "\n".join(
            shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame
        )
        assert "stale-" not in all_text
        assert table.cell(3, 0).text == "Task 2"

    def test_marker_template_table_caps_rows_with_overflow_note(self, tmp_path: Path) -> None:
        template = _marker_template(tmp_path / "markers.pptx", columns=6)
        tasks = [
            Task("Ada", f"Task {i}", "S12", SprintStatus.TO_DO, None, None, None,
                 1, 1, None, {})
            for i in range(MAX_TEMPLATE_TABLE_ROWS + 2)
        ]
        output = tmp_path / "overflow.pptx"
        PPTService(_config(tmp_path)).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "S12"),
            insights={},
            quality=DataQualityReport(),
            output_path=output,
            run_id="overflow",
            template_path=template,
        )
        table = next(shape.table for shape in Presentation(str(output)).slides[1].shapes
                     if shape.has_table)
        assert len(table.rows) == MAX_TEMPLATE_TABLE_ROWS + 2  # header + rows + note
        assert table.cell(MAX_TEMPLATE_TABLE_ROWS + 1, 0).text == "... 2 more task(s)"

    def test_marker_template_clones_picture_and_hyperlink_relationships(self, tmp_path: Path) -> None:
        template = _marker_template(tmp_path / "markers.pptx")
        prs = Presentation(str(template))
        summary = prs.slides[1]
        summary.shapes.add_picture(
            __import__("io").BytesIO(_PNG_1X1), Inches(0.2), Inches(0.2), Inches(0.5), Inches(0.5)
        )
        link_box = summary.shapes.add_textbox(Inches(6), Inches(0.2), Inches(3), Inches(0.5))
        run = link_box.text_frame.paragraphs[0].add_run()
        run.text = "{{developer}} home"
        run.hyperlink.address = "https://example.com/team"
        prs.save(str(template))

        tasks = [Task("Ada", "T1", "S12", SprintStatus.DONE, None, None, None, 1, 1, None, {})]
        output = tmp_path / "rels.pptx"
        PPTService(_config(tmp_path)).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "S12"),
            insights={},
            quality=DataQualityReport(),
            output_path=output,
            run_id="rels",
            template_path=template,
        )
        deck = Presentation(str(output))
        clone = deck.slides[1]
        pictures = [s for s in clone.shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE]
        assert len(pictures) == 1
        assert pictures[0].image.blob == _PNG_1X1
        links = [
            r.hyperlink.address
            for shape in clone.shapes if shape.has_text_frame
            for p in shape.text_frame.paragraphs for r in p.runs
            if r.hyperlink.address
        ]
        assert links == ["https://example.com/team"]
        assert any("Ada home" in shape.text for shape in clone.shapes if shape.has_text_frame)

    def test_replace_tokens_split_across_runs(self, tmp_path: Path) -> None:
        prs = Presentation()
        title = prs.slides.add_slide(prs.slide_layouts[6])
        para = title.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1)).text_frame.paragraphs[0]
        r1 = para.add_run()
        r1.text = "{{ti"
        r1.font.bold = True
        r2 = para.add_run()
        r2.text = "tle}} — {{da"
        r3 = para.add_run()
        r3.text = "te}}"
        summary = prs.slides.add_slide(prs.slide_layouts[6])
        box = summary.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1))
        p = box.text_frame.paragraphs[0]
        p.add_run().text = "{{dev"
        p.add_run().text = "eloper}}: {{sum"
        p.add_run().text = "mary}}"
        summary.shapes.add_table(1, 3, Inches(1), Inches(2), Inches(8), Inches(1))
        chart = prs.slides.add_slide(prs.slide_layouts[6])
        chart.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1)).text = "{{chart}}"
        template = tmp_path / "split.pptx"
        prs.save(str(template))

        tasks = [Task("Ada", "T1", "S12", SprintStatus.DONE, None, None, None, 1, 1, None, {})]
        output = tmp_path / "split_out.pptx"
        PPTService(_config(tmp_path)).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "S12"),
            insights={},
            quality=DataQualityReport(),
            output_path=output,
            run_id="split",
            template_path=template,
        )
        deck = Presentation(str(output))
        assert deck.slides[0].shapes[0].text.startswith("Developer Task Report — ")
        assert deck.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].font.bold is True
        assert "Ada:" in deck.slides[1].shapes[0].text
        assert "{{" not in "\n".join(
            shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame
        )

    def test_marker_template_uses_sprint_summaries_and_footers(self, tmp_path: Path) -> None:
        template = _marker_template(tmp_path / "markers.pptx")
        tasks = [
            Task("Ada", "A1", "Sprint A", SprintStatus.DONE, None, None, None, 1, 1, None, {}),
            Task("Grace", "B1", "Sprint B", SprintStatus.BLOCKED, None, None, None, 1, 1, None, {}),
        ]
        quality = DataQualityReport()
        output = tmp_path / "marker_sprints.pptx"
        PPTService(_config(tmp_path)).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "All Sprints", quality),
            insights={},
            quality=quality,
            output_path=output,
            run_id="marker-sprints",
            template_path=template,
            sprint_summaries=ExecutiveSummary.from_sprints(tasks, quality),
        )
        deck = Presentation(str(output))
        assert len(deck.slides) == 4  # two title sections + two developer slides
        all_text = "\n".join(
            shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame
        )
        assert all_text.count("Developer Task Report") == 2
        assert "Sprint A" in all_text and "Sprint B" in all_text
        assert "{{" not in all_text
        for slide in deck.slides:
            text = " ".join(shape.text for shape in slide.shapes if shape.has_text_frame)
            assert "marker-sprints" in text

    def test_per_sprint_quality_counts_with_global_fallback(self, tmp_path: Path) -> None:
        tasks = [
            Task("Ada", "A1", "Sprint A", SprintStatus.DONE, None, None, None, 1, 1, None, {}),
            Task("Grace", "B1", "Sprint B", SprintStatus.BLOCKED, None, None, None, 1, 1, None, {}),
        ]
        quality = DataQualityReport(issues=[
            DataQualityIssue("UNKNOWN_STATUS", "warning", "Ada", "A1", "bad status", 2),
            DataQualityIssue("MISSING_LOG_DAYS", "warning", "Grace", "B1", "no logs", 3),
        ])
        output = tmp_path / "quality_sprints.pptx"
        PPTService(_config(tmp_path)).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "All Sprints", quality),
            insights={},
            quality=quality,
            output_path=output,
            run_id="quality",
            sprint_summaries=ExecutiveSummary.from_sprints(tasks, quality),
        )
        slides = list(Presentation(str(output)).slides)
        exec_slides = [
            " ".join(shape.text for shape in slide.shapes if shape.has_text_frame)
            for slide in slides[:2]
        ]
        assert "UNKNOWN_STATUS=1" in exec_slides[0]
        assert "MISSING_LOG_DAYS" not in exec_slides[0]
        assert "MISSING_LOG_DAYS=1" in exec_slides[1]
        assert "UNKNOWN_STATUS" not in exec_slides[1]

        # Unattributable issues fall back to global counts on every sprint slide.
        unattributed = DataQualityReport(issues=[
            DataQualityIssue("SKIPPED_ROW", "error", "(unknown)", "(unknown)", "bad row", None)
        ], skipped_rows=1)
        output2 = tmp_path / "quality_fallback.pptx"
        PPTService(_config(tmp_path)).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "All Sprints", unattributed),
            insights={},
            quality=unattributed,
            output_path=output2,
            run_id="quality-fallback",
            sprint_summaries=ExecutiveSummary.from_sprints(tasks, unattributed),
        )
        texts = [
            " ".join(shape.text for shape in slide.shapes if shape.has_text_frame)
            for slide in list(Presentation(str(output2)).slides)[:2]
        ]
        assert all("SKIPPED_ROW=1" in text and "skipped rows: 1" in text for text in texts)

    def test_executive_table_paginates_many_developers(self, tmp_path: Path) -> None:
        tasks = [
            Task(f"Dev {i:02d}", "T", "S12", SprintStatus.DONE, None, None, None, 1, 1, None, {})
            for i in range(12)
        ]
        output = tmp_path / "many_devs.pptx"
        PPTService(_config(tmp_path)).build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "S12"),
            insights={},
            quality=DataQualityReport(),
            output_path=output,
            run_id="many",
        )
        deck = Presentation(str(output))
        assert len(deck.slides) == 14  # 2 executive pages + 12 developer pages
        exec_slides = list(deck.slides)[:2]
        exec_texts = [
            "\n".join(shape.text for shape in slide.shapes if shape.has_text_frame)
            for slide in exec_slides
        ]
        assert "Team Executive Summary — S12" in exec_texts[0]
        assert "Team Executive Summary — S12 (cont.)" in exec_texts[1]
        assert "Data quality" in exec_texts[1]
        exec_tables = [
            shape.table for slide in exec_slides for shape in slide.shapes if shape.has_table
        ]
        assert [len(t.rows) for t in exec_tables] == [11, 3]

    def test_developer_title_spans_sprints_and_narrative_clears_footer(self, tmp_path: Path) -> None:
        tasks = [
            Task("Ada", f"T{i}", "Sprint A" if i < 5 else "Sprint B", SprintStatus.DONE,
                 None, None, None, 1, 1, None, {})
            for i in range(10)
        ]
        service = PPTService(_config(tmp_path))
        original_load = service._load_presentation

        def compact_template(path: Path | None) -> Presentation:
            prs = original_load(path)
            prs.slide_height = Inches(5.0)
            return prs

        service._load_presentation = compact_template  # type: ignore[method-assign]
        output = tmp_path / "compact.pptx"
        service.build(
            tasks=tasks,
            executive=ExecutiveSummary.from_tasks(tasks, "All Sprints"),
            insights={},
            quality=DataQualityReport(),
            output_path=output,
            run_id="compact",
        )
        slide = Presentation(str(output)).slides[1]
        title = slide.shapes.title
        assert title is not None
        assert "Sprint A" in title.text and "Sprint B" in title.text
        narrative = next(s for s in slide.shapes if s.has_text_frame
                         and s.text.startswith("Executive Summary:"))
        footer = next(s for s in slide.shapes if s.has_text_frame and "compact" in s.text)
        assert narrative.top + narrative.height <= footer.top

    def test_add_title_clears_extra_template_paragraphs(self, tmp_path: Path) -> None:
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[0])
        frame = slide.shapes.title.text_frame
        frame.text = "Old Title\nStale line 1\nStale line 2"
        frame.paragraphs[0].runs[0].font.size = Pt(31)
        service = PPTService(_config(tmp_path))
        service._add_title(prs, slide, "Fresh Title")
        assert len(frame.paragraphs) == 1
        assert frame.text == "Fresh Title"
        assert frame.paragraphs[0].runs[0].font.size == Pt(31)
