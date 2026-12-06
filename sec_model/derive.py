"""Fill the derived periods of a merged statement (spec 5.3 and 7a).

- ``derived_q`` (Q4*): recipe ``("minus", "FY2025", "FY2025 9M")`` -> FY - 9M.
- ``ltm``: recipe ``("ltm", "FY2025", "FY2026 9M", "FY2025 9M")`` -> FY + YTD - prior YTD.
- ``quarter``: a cell the merge left None (no 3-month column: every 10-Q cash flow, and an
  income statement filed without one) uses the period's ``fallback_recipe``
  (Q3 = 9M - 6M); Q1 has none and copies the 3M year-to-date (Q1 == 3M).
- Balance sheets are instants: Q4* copies the 10-K balance sheet (the recipe's first
  label) and the LTM copies the latest quarter's; quarters already have theirs.

A subtraction or LTM needs every component (else None) and applies to ``money`` rows only:
a weighted-average unit count or a per-unit figure is not additive (FY - 9M of diluted
units is not the Q4 count), so those cells stay None; copies apply to every row. Abstract
rows stay None. Provenance is per period: ``sources[label]`` becomes a ``SourceRec`` with
form ``"derived"`` and the component periods' accessions joined by ``+`` (recipe order,
duplicates dropped), set only when every component period has a source.
"""
from dataclasses import replace

from .types import MergedStatement, Period, SourceRec

_ADDITIVE_UNITS = ("money",)


def _parts(recipe: tuple) -> tuple[str, list[str]]:
    """(operation, component labels) of a recipe; ValueError when malformed."""
    if recipe and recipe[0] == "minus" and len(recipe) == 3:
        return "minus", list(recipe[1:])
    if recipe and recipe[0] == "ltm" and len(recipe) == 4:
        return "ltm", list(recipe[1:])
    if recipe and recipe[0] == "copy" and len(recipe) == 2:
        return "copy", list(recipe[1:])
    raise ValueError(f"unknown derivation recipe: {recipe!r}")


def _describe(op: str, labels: list[str]) -> str:
    if op == "minus":
        return f"derived: {labels[0]} − {labels[1]}"
    if op == "ltm":
        return f"derived: {labels[0]} + {labels[1]} − {labels[2]}"
    return f"derived: = {labels[0]}"


def _compute(op: str, labels: list[str], values: dict, unit: str) -> float | None:
    vals = [values.get(lb) for lb in labels]
    if any(v is None for v in vals):
        return None
    if op == "copy":
        return vals[0]
    if unit not in _ADDITIVE_UNITS:
        return None
    if op == "minus":
        return vals[0] - vals[1]
    return vals[0] + vals[1] - vals[2]


def _source(stmt: MergedStatement, op: str, labels: list[str]) -> SourceRec | None:
    recs = [stmt.sources.get(lb) for lb in labels]
    if any(r is None for r in recs):
        return None
    accessions = list(dict.fromkeys(r.accession for r in recs))
    return SourceRec(accession="+".join(accessions), form="derived",
                     filing_date=max(r.filing_date for r in recs), r_url="",
                     scale_text=_describe(op, labels))


def _plan(stmt: MergedStatement, period: Period, labels: set[str]) -> tuple | None:
    """The recipe a period is filled with in this statement, and whether it fills every
    cell (True) or only the cells the merge left None (False); None when nothing applies."""
    if stmt.stype == "BS":
        if period.kind == "derived_q" and period.recipe:
            return ("copy", period.recipe[1]), True
        if period.kind == "ltm":
            twin = f"FY{period.fy} Q{period.q}"
            if twin not in labels and period.recipe:
                twin = period.recipe[2]          # the ytd ending on the same date
            return ("copy", twin), True
        return None
    if period.kind in ("derived_q", "ltm") and period.recipe:
        return period.recipe, True
    if period.kind == "quarter":
        if period.fallback_recipe:
            return period.fallback_recipe, False
        if period.q == 1:
            return ("copy", f"FY{period.fy} 3M"), False
    return None


def fill_derived(stmt: MergedStatement) -> MergedStatement:
    """A copy of ``stmt`` with its derived cells (Q4*, LTM, discrete quarters) filled and a
    ``"derived"`` source recorded for each period filled. The input is not modified."""
    labels = {p.label for p in stmt.periods}
    rows = [replace(r, values=dict(r.values)) for r in stmt.rows]
    sources = dict(stmt.sources)
    for period in stmt.periods:
        plan = _plan(stmt, period, labels)
        if plan is None:
            continue
        recipe, every_cell = plan
        op, parts = _parts(recipe)
        filled = False
        for src_row, row in zip(stmt.rows, rows):
            if row.is_abstract:
                continue
            if not every_cell and src_row.values.get(period.label) is not None:
                continue                         # a reported value is never overwritten
            v = _compute(op, parts, src_row.values, row.unit)
            row.values[period.label] = v
            filled = filled or v is not None
        # A quarter that had a reported 3-month column keeps that filing as its source.
        if every_cell or (filled and period.label not in stmt.sources):
            rec = _source(stmt, op, parts)
            if rec is not None:
                sources[period.label] = rec
    return replace(stmt, rows=rows, sources=sources)
