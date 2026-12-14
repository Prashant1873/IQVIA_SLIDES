"""Declarative JSON-to-PPTX generator and automatic compliance linter for IQVIA 2026 decks.

Usage:
    python generate_from_json.py <deck_spec.json> <output.pptx>
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from iqvia_deck_builder import IQVIADeckBuilder
from iqvia_deck_linter import lint_deck


DISPATCH_MAP = {
    "cover": "add_cover_slide",
    "toc": "add_toc_slide",
    "divider": "add_divider_slide",
    "closing": "add_closing_slide",
    "background_questions": "add_background_questions_slide",
    "objectives": "add_objectives_slide",
    "chevron_approach": "add_chevron_approach_slide",
    "columns": "add_columns_slide",
    "kpi_strip": "add_kpi_strip_slide",
    "chart_table_split": "add_chart_table_split_slide",
    "matrix_table": "add_matrix_table_slide",
    "matrix_2x2": "add_2x2_matrix_slide",
    "process_steps": "add_process_steps_slide",
    "action_rows": "add_action_rows_slide",
    "bubble_quadrant": "add_bubble_quadrant_slide",
    "line_chart": "add_line_chart_slide",
    "bar_chart": "add_bar_chart_slide",
    "small_multiples": "add_small_multiples_slide",
    "gantt_timeline": "add_gantt_timeline_slide",
    "case_study": "add_case_study_slide",
    "team_bio_table": "add_team_bio_table_slide",
}


def _fix_rag_keys(rag: Any) -> Any:
    if not isinstance(rag, dict):
        return rag
    fixed = {}
    for k, v in rag.items():
        if isinstance(k, str) and "," in k:
            r_s, c_s = k.split(",", 1)
            fixed[(int(r_s.strip()), int(c_s.strip()))] = v
        else:
            fixed[k] = v
    return fixed


def build_deck_from_spec(spec: dict[str, Any], out_path: str | Path) -> dict[str, Any]:
    footer = spec.get("footer_text", "IQVIA Consulting | Pitch Presentation | 2026")
    builder = IQVIADeckBuilder(footer_text=footer)

    for idx, slide_cfg in enumerate(spec.get("slides", []), start=1):
        stype = slide_cfg.get("type")
        if stype not in DISPATCH_MAP:
            raise ValueError(f"Slide {idx}: unknown type {stype!r}. Supported: {sorted(DISPATCH_MAP)}")
        method = getattr(builder, DISPATCH_MAP[stype])
        kwargs = {k: v for k, v in slide_cfg.items() if k != "type"}
        if "rag_cells" in kwargs:
            kwargs["rag_cells"] = _fix_rag_keys(kwargs["rag_cells"])
        for tbl_key in ("table_spec", "bottom_table"):
            if isinstance(kwargs.get(tbl_key), dict):
                if "rag_cells" in kwargs[tbl_key]:
                    kwargs[tbl_key]["rag_cells"] = _fix_rag_keys(kwargs[tbl_key]["rag_cells"])
                if isinstance(kwargs[tbl_key].get("merge_spans"), list):
                    kwargs[tbl_key]["merge_spans"] = [tuple(c) for c in kwargs[tbl_key]["merge_spans"]]
        for tkey in ("callout", "takeaway_strip", "corner_tag", "breadcrumb_tabs"):
            if isinstance(kwargs.get(tkey), list) and tkey != "callout":
                kwargs[tkey] = tuple(kwargs[tkey])
            elif tkey == "callout" and isinstance(kwargs.get(tkey), list) and len(kwargs[tkey]) == 2 and all(isinstance(x, str) for x in kwargs[tkey]):
                kwargs[tkey] = tuple(kwargs[tkey])
        for lkey in ("contacts", "legend_groups", "shared_legend", "merge_spans"):
            if isinstance(kwargs.get(lkey), list):
                kwargs[lkey] = [tuple(c) for c in kwargs[lkey]]
        method(**kwargs)

    saved = builder.save(out_path)
    return lint_deck(saved)


def main(argv: list[str] | None = None) -> int:
    args = argv if argv is not None else sys.argv[1:]
    if len(args) < 2:
        print("Usage: python generate_from_json.py <deck_spec.json> <output.pptx>")
        return 2
    spec_path = Path(args[0])
    out_path = Path(args[1])
    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    report = build_deck_from_spec(spec, out_path)
    print(json.dumps(report, indent=2))
    return 0 if report["passed"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
