"""Fill the derived periods of a merged statement (spec 5.3 and 7a).

- ``derived_q`` (Q4*): recipe ``("minus", "FY2025", "FY2025 9M")`` -> FY - 9M.
- ``ltm``: recipe ``("ltm", "FY2025", "FY2026 9M", "FY2025 9M")`` -> FY + YTD - prior YTD.
- ``quarter``: a cell the merge left None (no 3-month column: every 10-Q cash flow, and an
  income statement filed without one) uses the period's ``fallback_recipe``
  (Q3 = 9M - 6M; Q1's is ``("copy", "FY2026 3M")``: value and source copied verbatim).
- Balance sheets are instants: Q4* copies the 10-K balance sheet (the recipe's first
  label) and the LTM copies the latest quarter's; quarters already have theirs.

A subtraction or LTM needs every component (else None) and applies to ``money`` rows only:
a weighted-average unit count or a per-unit figure is not additive (FY - 9M of diluted
units is not the Q4 count), so those cells stay None; copies apply to every row. Abstract
rows stay None. Cash BALANCE rows on the cash flow statement (beginning / ending cash) are
copied, not differenced: for ``minus(a, b)`` ending = a's ending cash and beginning = b's
ending cash (Q4*: FY ending / 9M ending); for ``ltm(fy, ytd, prior)`` ending = ytd's ending
and beginning = prior's ending. They are the rows the ``CFBeginningCash`` /
``CFEndingCash`` concepts resolve to when a mapping is passed, else the rows with a cash
tag whose label reads "beginning" / "end of (the) period|year"; like every derived cell they
are filled only when each component period has a source. Provenance is per period:
``sources[label]`` becomes a ``SourceRec`` with form ``"derived"``, the component periods'
accessions joined by ``+`` (recipe order, duplicates dropped) and an ASCII ``scale_text``
("derived: FY2025 - FY2025 9M"), set only when every component period has a source; a
``("copy", label)`` recipe of the period itself copies that period's source verbatim.
"""
import re
from dataclasses import replace

from .types import MergedStatement, Period, SourceRec

_ADDITIVE_UNITS = ("money",)
_CASH_TAGS = ("CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents",
              "CashAndCashEquivalentsAtCarryingValue", "Cash")
_CASH_LABEL = re.compile(r"beginning|end of (the )?(period|year)", re.IGNORECASE)


def _cash_rows(stmt: MergedStatement, mapping: dict | None) -> tuple[set, set]:
    """(beginning-cash row keys, ending-cash row keys) of a cash flow statement."""
    if stmt.stype != "CF":
        return set(), set()
    keys = {c: {cv.row_key for cv in ((mapping or {}).get(c) or {}).values() if cv.row_key}
            for c in ("CFBeginningCash", "CFEndingCash")}
    if keys["CFBeginningCash"] or keys["CFEndingCash"]:
        # A row both concepts claim is the ending balance (as in mapping._separate_cash_ends).
        return keys["CFBeginningCash"] - keys["CFEndingCash"], keys["CFEndingCash"]
    begin, end = set(), set()
    for r in stmt.rows:
        if r.is_abstract or r.tag.split("_", 1)[-1] not in _CASH_TAGS:
            continue
        m = _CASH_LABEL.search(r.label)
        if m:
            (begin if m.group(0).lower() == "beginning" else end).add(r.key)
    return begin, end


def _balance_labels(op: str, labels: list[str]) -> tuple[str, str] | None:
    """(period whose ending cash closes, period whose ending cash opens) the derived one."""
    if op == "minus":
        return labels[0], labels[1]
    if op == "ltm":
        return labels[1], labels[2]
    return None


def _ending_cash(stmt: MergedStatement, end_keys: set, label: str) -> float | None:
    """The period's ending cash: the first ending-cash row with a value for it."""
    return next((r.values[label] for r in stmt.rows
                 if r.key in end_keys and r.values.get(label) is not None), None)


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
        return f"derived: {labels[0]} - {labels[1]}"
    if op == "ltm":
        return f"derived: {labels[0]} + {labels[1]} - {labels[2]}"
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
    if period.kind == "quarter" and period.fallback_recipe:
        return period.fallback_recipe, False
    return None


def fill_derived(stmt: MergedStatement, *, mapping: dict | None = None) -> MergedStatement:
    """A copy of ``stmt`` with its derived cells (Q4*, LTM, discrete quarters) filled and a
    ``"derived"`` source recorded for each period filled. The input is not modified.
    ``mapping`` (``resolve`` output, optional) identifies the cash balance rows."""
    labels = {p.label for p in stmt.periods}
    begin_keys, end_keys = _cash_rows(stmt, mapping)
    balance_keys = begin_keys | end_keys
    rows = [replace(r, values=dict(r.values)) for r in stmt.rows]
    sources = dict(stmt.sources)
    for period in stmt.periods:
        plan = _plan(stmt, period, labels)
        if plan is None:
            continue
        recipe, every_cell = plan
        op, parts = _parts(recipe)
        filled = False
        # Balance rows copy one component, but only when the whole recipe is computable.
        closes_opens = (_balance_labels(op, parts)
                        if all(lb in stmt.sources for lb in parts) else None)
        for src_row, row in zip(stmt.rows, rows):
            if row.is_abstract:
                continue
            if not every_cell and src_row.values.get(period.label) is not None:
                continue                         # a reported value is never overwritten
            if row.key in balance_keys and op != "copy":
                v = (None if closes_opens is None
                     else src_row.values.get(closes_opens[0]) if row.key in end_keys
                     else _ending_cash(stmt, end_keys, closes_opens[1]))
            else:
                v = _compute(op, parts, src_row.values, row.unit)
            row.values[period.label] = v
            filled = filled or v is not None
        # A quarter that had a reported 3-month column keeps that filing as its source.
        if every_cell or (filled and period.label not in stmt.sources):
            own = recipe is period.recipe or recipe is period.fallback_recipe
            rec = (stmt.sources.get(parts[0]) if op == "copy" and own
                   else _source(stmt, op, parts))
            if rec is not None:
                sources[period.label] = rec
    return replace(stmt, rows=rows, sources=sources)
