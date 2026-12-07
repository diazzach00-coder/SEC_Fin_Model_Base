"""Digest of the annual-only workbook for the golden snapshot test.

``python tests/golden_digest.py OUT.json`` writes the digest of the OKE fixture workbook
built by ``build_workbook`` WITHOUT ``periods`` (the annual path) with whatever
``sec_model`` is first on ``sys.path``. The golden file was generated this way from a
worktree of commit 28d5f29 (before period-aware sheets), with this checkout's
``tests/oke_build.py`` (so ``oke_build.golden_facts`` -- the one companyfacts fact that
flips IncomeTax -- is injected on both sides; regenerated 2026-12-07 when that fact was
added, which changed only the two IncomeTax Mapping formulas):

    git worktree add --detach <scratch> 28d5f29
    PYTHONPATH=<scratch> python tests/golden_digest.py tests/fixtures/golden/oke_annual_28d5f29.json
"""
import json
import sys
from datetime import date, datetime
from io import BytesIO
from pathlib import Path

# Sheets that existed before the AI sheets, minus the Cover (its index and filings table
# change by design).
GOLDEN_SHEETS = ["Checks", "Model", "Revenue Streams", "Drivers", "WACC", "DCF", "Mapping",
                 "IS (As Reported)", "BS (As Reported)", "CF (As Reported)", "Sources"]


def _value(v):
    return v.isoformat() if isinstance(v, (date, datetime)) else v


def digest(xlsx: bytes) -> dict:
    """sheet -> {"cells": sorted [coordinate, value-or-formula, number format, bold, italic,
    font colour], "widths": {column: width}, "hidden": [hidden columns], "freeze": pane}."""
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(xlsx))
    out = {"sheet_order": [n for n in wb.sheetnames if n in GOLDEN_SHEETS]}
    for name in GOLDEN_SHEETS:
        ws = wb[name]
        cells = [[c.coordinate, _value(c.value), c.number_format, bool(c.font.b),
                  bool(c.font.i), c.font.color.rgb if c.font.color is not None else None]
                 for row in ws.iter_rows() for c in row if c.value is not None]
        out[name] = {
            "cells": sorted(cells, key=lambda x: x[0]),
            "widths": {k: d.width for k, d in sorted(ws.column_dimensions.items())},
            "hidden": sorted(k for k, d in ws.column_dimensions.items() if d.hidden),
            "freeze": ws.freeze_panes}
    return json.loads(json.dumps(out))          # tuples -> lists, as the JSON file holds


def annual_xlsx() -> bytes:
    sys.path.insert(0, str(Path(__file__).parent))
    from oke_build import annual_only
    from sec_model.workbook.build import build_workbook
    return build_workbook(**annual_only().kwargs)


if __name__ == "__main__":
    Path(sys.argv[1]).parent.mkdir(parents=True, exist_ok=True)
    Path(sys.argv[1]).write_text(json.dumps(digest(annual_xlsx()), indent=0) + "\n",
                                 encoding="utf-8")
