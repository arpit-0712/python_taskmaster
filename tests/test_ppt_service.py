"""Tests for deck assembly, pagination, footers and template fallbacks."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.presentation import Presentation as PresentationObject

from src.models import (
    AppConfig,
    DataQualityReport,
    ExecutiveSummary,
    SprintStatus,
    Task,
)
from src.ppt_service import PPTService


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
