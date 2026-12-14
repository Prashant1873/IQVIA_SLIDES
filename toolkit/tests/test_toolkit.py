"""Smoke and compliance tests for the IQVIA 2026 Pitch Deck Toolkit."""

from __future__ import annotations

import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

SCRIPTS_DIR = Path(__file__).resolve().parent.parent / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

from iqvia_deck_builder import IQVIADeckBuilder, _resolve_asset  # noqa: E402
from iqvia_deck_linter import _resolve_spec, lint_deck  # noqa: E402


def test_build_full_iqvia_2026_pitch_deck() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        out_pptx = Path(tmp) / "synthetic_iqvia_2026_pitch.pptx"
        b = IQVIADeckBuilder(footer_text="IQVIA Proposal | Oncology Commercial Strategy | December 2026")

        b.add_cover_slide(
            eyebrow="Approach note",
            title="Commercial Launch Strategy & Market Assessment",
            client_line="Prepared for [Client Leadership]",
            date_text="December 2026",
        )
        b.add_toc_slide(
            [
                "Background & Project Objectives",
                "Structured 4-Phase Approach & Methodology",
                "Market Opportunity & Competitive Landscape",
                "Project Timelines, Governance & Team",
                "Relevant IQVIA Credentials",
            ],
            active_index=0,
        )
        b.add_divider_slide(eyebrow="SECTION 01", title="Background & Project Objectives")
        b.add_objectives_slide(
            eyebrow="Project Objectives",
            takeaway="IQVIA will define an evidence-backed launch roadmap across 3 priority segments",
            top_header="Primary Engagement Objective",
            top_bullets=[("Core Mandate: ", "Quantify addressable patient pool, stakeholder dynamics, and optimal GTM sequence.")],
            bottom_header="Key Business Questions",
            bottom_bullets=[
                ("Market Sizing: ", "What is the 5-year revenue trajectory across Tier-1 and Tier-2 specialty centers?"),
                ("Competitive Positioning: ", "Where do existing therapies leave unmet clinical and access gaps?"),
                ("Launch Sequence: ", "Which account archetypes offer the fastest early adoption velocity?"),
            ],
        )
        b.add_chevron_approach_slide(
            eyebrow="Project Approach",
            takeaway="Structured four-phase methodology combining secondary claims with primary stakeholder insights",
            phases=[
                {
                    "title": "Phase 1\nLandscape Audit",
                    "activities": [("Secondary Data: ", "Synthesize IQVIA MIDAS & epidemiology feeds"), "Map patient journey"],
                    "deliverables": ["Epidemiology baseline", "Patient funnel model"],
                },
                {
                    "title": "Phase 2\nPrimary Research",
                    "activities": [("IDIs (n=40): ", "Specialists, payers & hospital pharmacists"), "Validate unmet needs"],
                    "deliverables": ["Stakeholder readout", "WTP & access drivers"],
                },
                {
                    "title": "Phase 3\nGTM & Sizing",
                    "activities": [("Forecasting: ", "Bottom-up segment & share model"), "Field-force sizing"],
                    "deliverables": ["5-year forecast model", "Account segmentation"],
                },
                {
                    "title": "Phase 4\nRoadmap & Playbook",
                    "activities": [("Workshops: ", "Align cross-functional launch owners"), "Finalize KPI dashboard"],
                    "deliverables": ["Executive pitch deck", "90-day launch plan"],
                },
            ],
        )
        b.add_kpi_strip_slide(
            eyebrow="Executive Summary",
            takeaway="Target market reaches $1.4B by 2030 driven by biologic expansion in Tier-1 accounts",
            kpis=[
                {"value": "$1.4B", "label": "2030 Addressable Market", "sublabel": "14.2% CAGR (2025–2030)"},
                {"value": "~38%", "label": "Biologic Share", "sublabel": "+12 pts vs. 2024 baseline"},
                {"value": "420", "label": "Priority Tier-1 Accounts", "sublabel": "Covering ~74% of volume"},
                {"value": "12 Wks", "label": "End-to-End Delivery", "sublabel": "4 gated client milestones"},
            ],
            pillars=[
                {"header": "Growth Headroom", "bullets": [("Volume Expansion: ", "Earlier diagnosis lifts treated share by +18%.")]},
                {"header": "Access Levers", "bullets": [("Hospital Formulary: ", "Streamlined P&T dossier cuts lag by 4 months.")]},
                {"header": "Execution Focus", "bullets": [("Targeted Reach: ", "Top 25% of institutions drive 74% of biologic starts.")]},
            ],
        )
        b.add_chart_table_split_slide(
            eyebrow="Market Sizing",
            takeaway="Specialty biologics account for 68% of incremental value growth through 2030",
            chart_spec={
                "title": "Market Revenue by Therapy Class ($M)",
                "kind": "column_stacked",
                "categories": ["2024", "2026", "2028", "2030"],
                "series": [
                    ("Small Molecules", [420, 445, 460, 470]),
                    ("1st-Gen Biologics", [210, 265, 310, 340]),
                    ("Next-Gen Targeted", [80, 190, 360, 590]),
                ],
            },
            table_spec={
                "headers": ["Segment", "2024 ($M)", "2030 ($M)", "CAGR"],
                "rows": [
                    ["Small Molecules", "420", "470", "1.9%"],
                    ["1st-Gen Biologics", "210", "340", "8.4%"],
                    ["Next-Gen Targeted", "80", "590", "39.5%"],
                    ["Total Market", "710", "1,400", "12.0%"],
                ],
                "col_widths": [2.2, 1.1, 1.1, 1.0],
            },
            callout=("Key Takeaway:", "Next-Gen Targeted therapies generate >70% of net new market value by 2030."),
        )
        b.add_matrix_table_slide(
            eyebrow="Competitive Benchmarking",
            takeaway="Client asset leads on efficacy and dosing convenience while lagging on payer coverage",
            headers=["Competitor", "Efficacy Profile", "Dosing Convenience", "Payer Access", "Access Tier"],
            rows=[
                ["Client Asset", 100, 75, 50, "Tier 2 (Pending)"],
                ["Competitor A", 75, 50, 100, "Tier 1 (Preferred)"],
                ["Competitor B", 50, 25, 75, "Tier 1 (Restricted)"],
                ["Standard of Care", 25, 100, 100, "Generic / Unrestricted"],
            ],
            col_widths=[2.8, 2.0, 2.0, 2.0, 3.6],
            harvey_cols=[1, 2, 3],
            rag_cells={(0, 4): "amber", (1, 4): "green", (2, 4): "amber", (3, 4): "green"},
            takeaway_strip=("Strategic Implication:", "Closing the payer coverage gap prior to Q3 contracting unlocks Tier-1 parity."),
        )
        b.add_2x2_matrix_slide(
            eyebrow="Strategic Priorities",
            takeaway="Near-term wins center on Tier-1 formulary pull-through and diagnostic testing partnerships",
            quadrants=[
                {"header": "1. Quick Wins (High Impact / Low Effort)", "bullets": ["Deploy HEOR value deck to top 50 IDNs", "Align MSL scientific exchange cadence"]},
                {"header": "2. Strategic Bets (High Impact / High Effort)", "bullets": ["Launch biomarker testing hub", "Negotiate outcomes-based payer contracts"]},
                {"header": "3. Tactical Enablers (Mod. Impact / Low Effort)", "bullets": ["Refresh digital speaker-program assets", "Automate weekly Rx territory alerts"]},
                {"header": "4. Deprioritize (Low Impact / High Effort)", "bullets": ["Broad non-specialist DTC campaigns", "Low-volume rural hospital contracting"]},
            ],
        )
        b.add_gantt_timeline_slide(
            eyebrow="Project Timelines",
            takeaway="Overall delivery spans 12 weeks with three structured steering checkpoints",
            num_weeks=12,
            phases=[
                {"name": "Phase 1: Landscape & Data Audit", "subtitle": "Secondary + Epidemiology", "start_week": 1, "end_week": 3},
                {"name": "Phase 2: Primary Stakeholder Research", "subtitle": "n=40 Qualitative IDIs", "start_week": 3, "end_week": 7},
                {"name": "Phase 3: Commercial Sizing & GTM", "subtitle": "Forecast + Segmentation", "start_week": 6, "end_week": 10},
                {"name": "Phase 4: Executive Playbook", "subtitle": "Readout & Launch Plan", "start_week": 10, "end_week": 12},
            ],
            milestones=[
                {"week": 1, "label": "Kick-off"},
                {"week": 6, "label": "Interim Readout"},
                {"week": 12, "label": "Final Delivery"},
            ],
            phase_gates=[3, 7, 12],
        )
        b.add_case_study_slide(
            eyebrow="Credentials",
            takeaway="Delivered a specialty launch GTM blueprint across 5 major markets in 10 weeks",
            case_number=1,
            summary_label="Specialty Launch GTM\nTop-10 Biopharma",
            summary_text="Evaluated competitive access barriers and sequenced launch archetypes across 5 priority geographies.",
            left_title="Our Work:",
            left_bullets=[("Claims & Formulary Audit: ", "Mapped 18 months of hospital adoption lags."), ("Primary Research: ", "Conducted 50+ payer and KOL interviews.")],
            right_title="Our Impact:",
            right_bullets=[("Faster Peak Share: ", "Accelerated Tier-1 formulary wins by 4 months."), ("Field Optimization: ", "Reallocated 30% of FTE effort to top-decile centers.")],
        )
        b.add_team_bio_table_slide(
            eyebrow="Governance & Team",
            takeaway="Dedicated IQVIA leadership team combining therapy-area depth and commercial analytics",
            members=[
                {"role": "Project Sponsor", "name_title": "Managing Principal, Commercial Strategy", "expertise": "18+ years advising global biopharma launches and portfolio strategy."},
                {"role": "Engagement Lead", "name_title": "Engagement Manager, Consulting Services", "expertise": "Led 20+ market access, pricing, and launch readiness engagements."},
                {"role": "Analytics Lead", "name_title": "Senior Consultant, Data & Forecasting", "expertise": "Specialist in patient-level longitudinal claims and segment sizing."},
            ],
        )
        b.add_columns_slide(
            eyebrow="Workstreams",
            takeaway="Two parallel workstreams execute field readiness and launch analytics",
            columns=[
                {
                    "header": "Field Readiness",
                    "bullets": [("Territory Design: ", "Rebalance oncology rep coverage."), "  - Focus on top-decile centers"],
                    "bottom_callout": ("Impact:", "15% faster reach to top decile centers."),
                },
                {
                    "header": "Launch Analytics",
                    "bullets": [("Weekly Alerts: ", "Automate specialty Rx pull-through KPIs.")],
                    "bottom_callout": ("Impact:", "Real-time visibility on early adoption."),
                },
            ],
        )
        b.add_chart_table_split_slide(
            eyebrow="Regional Mix",
            takeaway="Market B drives half of Product Y sales while Product X leads in Market C",
            chart_spec={
                "title": "Product Y Regional Mix (%)",
                "kind": "pie",
                "categories": ["Market A", "Market B", "Market C", "Market D"],
                "series": [("Share", [15, 50, 25, 10])],
                "colors": ["#00A3E0", "#005587", "#008F86", "#43B02A"],
            },
            callout=("Chart Rule:", "Pie charts highlight relativity; use 100% stacked columns for comparability."),
        )
        b.add_action_rows_slide(
            eyebrow="Deliverables",
            takeaway="Four core deliverables anchor the engagement across commercial functions",
            style="tiles",
            items=[
                {"headline": "Patient Funnel", "text": "Epidemiology and treatment line sizing."},
                {"headline": "Payer Dossier", "text": "Value story and contracting roadmap."},
                {"headline": "GTM Playbook", "text": "Account segmentation and launch sequencing."},
                {"headline": "KPI Dashboard", "text": "Weekly launch performance tracker."},
            ],
        )
        b.add_closing_slide(
            title="Thank you",
            contacts=[
                ("Engagement Sponsor", "sponsor@iqvia.com | Managing Principal, Commercial Strategy"),
                ("Engagement Lead", "lead@iqvia.com | Engagement Manager, Consulting Services"),
            ],
        )

        b.save(out_pptx)
        res = lint_deck(out_pptx)
        assert res["slides"] == 16, f"Expected 16 slides, got {res['slides']}"
        assert res["passed"], f"Linter failed on synthetic IQVIA 2026 deck: {res}"
        assert res["warning_count"] == 0, f"Unexpected warnings: {res['warnings']}"
        print(f"SYNTHETIC DECK LINT PASSED: {res['slides']} slides, 0 errors, 0 warnings")


def test_linter_catches_ai_slop() -> None:
    with tempfile.TemporaryDirectory() as tmp:
        bad_pptx = Path(tmp) / "bad_ai_slop.pptx"
        b = IQVIADeckBuilder()
        slide = b.prs.slides.add_slide(b.layout("Title Only - IQVIA"))
        # Violate B-05 (topic-only title), B-04 (emoji), B-11 (Arial), B-06 (chart legend), B-10 (no footer)
        title_ph = next(p for p in slide.placeholders if p.placeholder_format.idx == 0)
        r = title_ph.text_frame.paragraphs[0].add_run()
        r.text = "Market Overview 🚀"
        r.font.name = "Arial"
        r.font.size = Pt(28)

        cd = CategoryChartData()
        cd.categories = ["A", "B"]
        cd.add_series("S1", [10, 20])
        ch = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(5), Inches(3), cd).chart
        ch.has_legend = True

        # Violate B-14 (single-side left accent stripe) and B-15 (nested card inside outer card)
        outer = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.5), Inches(2.0), Inches(5.8), Inches(4.2))
        outer.fill.solid()
        outer.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        outer.line.color.rgb = RGBColor(0xCA, 0xCE, 0xD0)

        inner = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.8), Inches(2.6), Inches(2.5), Inches(3.2))
        inner.fill.solid()
        inner.fill.fore_color.rgb = RGBColor(0xE1, 0xEE, 0xF9)
        inner.line.fill.background()

        stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.8), Inches(2.6), Inches(0.06), Inches(3.2))
        stripe.fill.solid()
        stripe.fill.fore_color.rgb = RGBColor(0x00, 0xA3, 0xE0)
        stripe.line.fill.background()

        # Violate B-17 (anti-competitive term + contraction + ordinal date)
        word_box = slide.shapes.add_textbox(Inches(1.0), Inches(5.3), Inches(4.5), Inches(0.8))
        word_box.text_frame.text = "Competitors don't avoid gouging before 29th June."

        b.prs.save(str(bad_pptx))
        res = lint_deck(bad_pptx)
        rules_hit = {e["rule"] for e in res["errors"]} | {w["rule"] for w in res["warnings"]}
        assert not res["passed"], "Expected linter to fail on AI-slop deck"
        for expected in ("B-04", "B-05", "B-06", "B-10", "B-11", "B-14", "B-15", "B-17"):
            assert expected in rules_hit, f"Expected linter to flag {expected}, got {rules_hit}"
        print(f"ANTI-AI-SLOP LINTER TEST PASSED: caught {sorted(rules_hit)}")


def test_copilot_sandbox_resolution_and_instructions() -> None:
    repo_root = Path(__file__).resolve().parent.parent.parent
    copilot_doc = repo_root / "platforms" / "microsoft-copilot.md"
    assert copilot_doc.exists(), f"Missing {copilot_doc}"
    m = re.search(r"```text\r?\n(.*?)\r?\n```", copilot_doc.read_text(encoding="utf-8"), flags=re.DOTALL)
    assert m is not None, "Missing ```text``` instructions block in platforms/microsoft-copilot.md"
    assert len(m.group(1)) <= 8000, f"Copilot instructions exceed 8,000 chars: {len(m.group(1))}"

    with tempfile.TemporaryDirectory() as tmp:
        sandbox_dir = Path(tmp) / "copilot_sandbox"
        sandbox_dir.mkdir()
        assets_dir = repo_root / "toolkit" / "assets"
        shutil.copy2(assets_dir / "iqvia_2026_master.pptx", sandbox_dir / "iqvia_2026_master.pptx")
        shutil.copy2(assets_dir / "design-spec.json", sandbox_dir / "design-spec.json")
        prev = os.environ.get("IQVIA_ASSETS_DIR")
        os.environ["IQVIA_ASSETS_DIR"] = str(sandbox_dir)
        try:
            assert _resolve_asset("iqvia_2026_master.pptx").resolve() == (sandbox_dir / "iqvia_2026_master.pptx").resolve()
            assert _resolve_spec().resolve() == (sandbox_dir / "design-spec.json").resolve()
        finally:
            if prev is None:
                os.environ.pop("IQVIA_ASSETS_DIR", None)
            else:
                os.environ["IQVIA_ASSETS_DIR"] = prev
    print("MICROSOFT COPILOT SANDBOX & INSTRUCTIONS TEST PASSED")


if __name__ == "__main__":
    test_build_full_iqvia_2026_pitch_deck()
    test_linter_catches_ai_slop()
    test_copilot_sandbox_resolution_and_instructions()
