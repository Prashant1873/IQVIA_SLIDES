"""Declarative JSON-to-PPTX generator and automatic compliance linter for IQVIA 2026 decks.

Usage:
    python generate_from_json.py <deck_spec.json> <output.pptx>
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from iqvia_deck_builder import IQVIADeckBuilder
from iqvia_deck_linter import lint_deck


DISPATCH_MAP = {
    "cover": "add_cover_slide",
    "toc": "add_toc_slide",
    "divider": "add_divider_slide",
    "closing": "add_closing_slide",
    "objectives": "add_objectives_slide",
    "chevron_approach": "add_chevron_approach_slide",
    "columns": "add_columns_slide",
    "kpi_strip": "add_kpi_strip_slide",
    "chart_table_split": "add_chart_table_split_slide",
    "matrix_table": "add_matrix_table_slide",
    "matrix_2x2": "add_2x2_matrix_slide",
    "gantt_timeline": "add_gantt_timeline_slide",
    "case_study": "add_case_study_slide",
    "team_bio_table": "add_team_bio_table_slide",
}


def build_deck_from_spec(spec: dict[str, Any], out_path: str | Path) -> dict[str, Any]:
    footer = spec.get("footer_text", "IQVIA Consulting | Pitch Presentation | 2026")
    builder = IQVIADeckBuilder(footer_text=footer)

    for idx, slide_cfg in enumerate(spec.get("slides", []), start=1):
        stype = slide_cfg.get("type")
        if stype not in DISPATCH_MAP:
            raise ValueError(f"Slide {idx}: unknown type {stype!r}. Supported: {sorted(DISPATCH_MAP)}")
        method = getattr(builder, DISPATCH_MAP[stype])
        kwargs = {k: v for k, v in slide_cfg.items() if k != "type"}
        # Convert string "r,c" keys in rag_cells JSON back to (int, int) tuples
        if "rag_cells" in kwargs and isinstance(kwargs["rag_cells"], dict):
            fixed_rag = {}
            for k, v in kwargs["rag_cells"].items():
                if isinstance(k, str) and "," in k:
                    r_s, c_s = k.split(",", 1)
                    fixed_rag[(int(r_s.strip()), int(c_s.strip()))] = v
                else:
                    fixed_rag[k] = v
            kwargs["rag_cells"] = fixed_rag
        if "callout" in kwargs and isinstance(kwargs["callout"], list):
            kwargs["callout"] = tuple(kwargs["callout"])
        if "takeaway_strip" in kwargs and isinstance(kwargs["takeaway_strip"], list):
            kwargs["takeaway_strip"] = tuple(kwargs["takeaway_strip"])
        if "corner_tag" in kwargs and isinstance(kwargs["corner_tag"], list):
            kwargs["corner_tag"] = tuple(kwargs["corner_tag"])
        if "contacts" in kwargs and isinstance(kwargs["contacts"], list):
            kwargs["contacts"] = [tuple(c) for c in kwargs["contacts"]]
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
