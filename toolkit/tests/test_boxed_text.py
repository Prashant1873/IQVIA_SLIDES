"""Regression checks for editable, shape-owned PowerPoint text."""

import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
from generate_from_json import build_deck_from_spec
from iqvia_deck_builder import IQVIADeckBuilder
from iqvia_deck_linter import lint_deck


class BoxedTextTests(unittest.TestCase):
    def test_json_keeps_related_paragraphs_in_one_editable_shape(self):
        slides = [
            {"type": "columns", "item_style": "numbered", "columns": [
                {"header": "Scope", "intro": "Two priorities", "bullets": [["Size ", "demand"], "Validate access"]},
                {"header": "Output", "bullets": ["Report"]},
            ]},
            {"type": "kpi_strip", "kpis": [{"value": "75%", "label": "Coverage", "sublabel": "Target accounts"}]},
            {"type": "action_rows", "style": "tiles", "items": [{"headline": "Delivery", "text": "Publish results"}]},
            {"type": "process_steps", "direction": "horizontal", "steps": [{"title": "Review", "text": "Assess evidence"}]},
        ]
        for slide in slides:
            slide.update(eyebrow="Scope", takeaway="Focus delivery on two priorities")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "ownership.pptx"
            report = build_deck_from_spec({"slides": slides}, path)
            self.assertTrue(report["passed"], report["errors"])
            prs = Presentation(path)
            for slide, expected in zip(prs.slides, [
                "Two priorities\nSize demand\nValidate access", "75%\nCoverage\nTarget accounts",
                "Delivery\nPublish results", "Review\nAssess evidence",
            ]):
                owners = [s for s in slide.shapes if s.has_text_frame and s.text == expected]
                self.assertEqual(len(owners), 1, expected)
                self.assertEqual(owners[0].shape_type, MSO_SHAPE_TYPE.AUTO_SHAPE)
                self.assertEqual(owners[0].text_frame.auto_size, MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE)
            card = next(s for s in prs.slides[0].shapes if s.has_text_frame and s.text.startswith("Two priorities"))
            self.assertEqual(len(card._element.xpath(".//a:buAutoNum")), 2)
            self.assertTrue(card.text_frame.paragraphs[1].runs[0].font.bold)

    def test_detached_label_is_reported_on_special_and_grouped_content(self):
        builder = IQVIADeckBuilder()
        slide = builder.prs.slides.add_slide(builder.layout("Cover 2026-08 - IQVIA"))
        for shapes in (slide.shapes, slide.shapes.add_group_shape().shapes):
            box = shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(2), Inches(4), Inches(1))
            box.text = "Native label"
            label = shapes.add_textbox(Inches(1.1), Inches(2.2), Inches(3), Inches(0.4))
            label.text = "Detached label"
            caption = shapes.add_textbox(Inches(5.3), Inches(2.2), Inches(1), Inches(0.4))
            caption.text = "Adjacent"
        with tempfile.TemporaryDirectory() as tmp:
            report = lint_deck(builder.save(Path(tmp) / "detached.pptx"))
        issues = [e for e in report["errors"] if e["rule"] == "B-16"]
        self.assertEqual(len(issues), 2, issues)

    def test_doughnut_center_text_belongs_to_chart(self):
        data = {"categories": ["A", "B"], "series": [["Share", [75, 25]]]}
        slides = [{"type": "small_multiples", "eyebrow": "Share", "takeaway": "Segment A leads in both markets",
                   "charts": [dict(data, kind="doughnut", center_kpi="75%", title="Market A"), dict(data, title="Market B")]}]
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "charts.pptx"
            report = build_deck_from_spec({"slides": slides}, path)
            self.assertTrue(report["passed"], report["errors"])
            slide = Presentation(path).slides[0]
            chart = next(s.chart for s in slide.shapes if s.has_chart)
            self.assertEqual(chart.chart_title.text_frame.text, "75%")
            self.assertFalse(any(s.has_text_frame and s.text == "75%" for s in slide.shapes))


if __name__ == "__main__":
    unittest.main()
