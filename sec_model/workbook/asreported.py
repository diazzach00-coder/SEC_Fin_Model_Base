"""As-Reported statement sheets: every merged row, hard-coded SEC values in blue.

Columns: the annual periods from D (as before quarterly history existed), then -- when the
statement has quarterly periods -- a narrow divider column and the quarterly periods in
``stmt.periods`` order (Q1, 3M, Q2, 6M, Q3, 9M, Q4*, ..., LTM). Reported cells are numbers.
Derived cells (Q4*, LTM, and discrete quarters the filing did not report) are live
formulas over this sheet's own cells that mirror ``derive.fill_derived`` exactly:
``minus(a, b)`` -> ``=IF(OR(a="",b=""),"",N(a)-N(b))``; ``ltm(f, y, p)`` -> ``N(f)+N(y)-N(p)``
under the same blank guard; ``copy(x)`` -> ``=IF(x="","",x)``. Share and per-share rows
are blank in subtracted / LTM columns; cash BALANCE rows of the cash flow statement are
copies (ending <- the closing period's ending cell, beginning <- the opening period's
ending cell); balance sheet Q4* / LTM columns copy the FY / latest-quarter column.
"""
from openpyxl.styles import Alignment, Font

from sec_model.derive import (_ADDITIVE_UNITS, _balance_labels, _cash_rows, _parts,
                              _plan)
from sec_model.labels import label, unit_noun
from sec_model.types import MergedRow, MergedStatement, Period
from . import styles as S

SHEET_NAMES = {"IS": "IS (As Reported)", "BS": "BS (As Reported)", "CF": "CF (As Reported)"}
STATEMENT_TITLES = {"IS": "Income Statement", "BS": "Balance Sheet", "CF": "Cash Flow Statement"}
_FORMATS = {"money": S.FMT_MONEY, "shares": S.FMT_UNITS, "perunit": S.FMT_PERUNIT}
LEGEND = ("* derived: Q4 = FY − 9M; discrete quarters = YTD differences; "
          "LTM = FY + YTD − prior YTD")
DIVIDER_WIDTH = 2
_FONT_LEGEND = Font(name=S.FONT_NAME, size=9, italic=True, color="404040")
_FONT_HEADER_DERIVED = Font(name=S.FONT_NAME, size=10, bold=True, italic=True)
_FONT_DERIVED_BOLD = Font(name=S.FONT_NAME, size=10, bold=True, color="000000")


def unit_note(unit: str, currency: str, entity_type: str = "corporation") -> str:
    """Unit-column text for every sheet: "money" -> "$MM" / "CAD MM"; "shares" -> "MM shares"
    / "MM units" and "perunit" -> "per share" / "per unit" by entity type (`labels`)."""
    if unit == "money":
        return "$MM" if currency == "USD" else f"{currency} MM"
    if unit == "shares":
        return f"MM {unit_noun(entity_type)}s"
    if unit == "perunit":
        return label("per_unit", entity_type)
    return ""


# ---- layout -----------------------------------------------------------------------------
def sheet_periods(stmt: MergedStatement) -> list[Period]:
    """The statement's periods, annual first then the rest in ``stmt.periods`` order. A
    statement without periods (labels that are not ``FYdddd``) gets annual stand-ins."""
    if stmt.periods:
        return ([p for p in stmt.periods if p.kind == "annual"]
                + [p for p in stmt.periods if p.kind != "annual"])
    end = next(iter(stmt.fy_ends.values()), None)
    return [Period(end=stmt.fy_ends.get(lb, end), months=12, label=lb, kind="annual", fy=0,
                   q=None) for lb in stmt.fy_labels]


def period_columns(stmt: MergedStatement) -> dict[str, int]:
    """Sheet column (1-based) of every period label: annual from D, then -- after one
    divider column -- the quarterly periods. Deterministic from ``stmt.periods``; the
    Mapping writer uses it to point at the same columns."""
    periods = sheet_periods(stmt)
    annual = [p.label for p in periods if p.kind == "annual"]
    other = [p.label for p in periods if p.kind != "annual"]
    cols = {lb: S.DSC + i for i, lb in enumerate(annual)}
    first_q = S.DSC + len(annual) + 1
    cols.update({lb: first_q + i for i, lb in enumerate(other)})
    return cols


def has_quarters(stmt: MergedStatement) -> bool:
    return any(p.kind != "annual" for p in stmt.periods)


def header_row(stmt: MergedStatement) -> int:
    """Row of the period headers: 4, or 5 when the legend line sits under the title."""
    return 5 if has_quarters(stmt) else 4


# ---- derived cells ----------------------------------------------------------------------
def is_derived_cell(stmt: MergedStatement, row: MergedRow, period: Period) -> bool:
    """True when ``derive.fill_derived`` produced this cell: Q4* and LTM columns, quarters
    no filing reported (source missing or ``"derived"``), and a reported quarter's cell
    that no filing supplied (the merge recorded no supplier for the row) but has a value."""
    if period.kind in ("derived_q", "ltm"):
        return True
    if period.kind != "quarter":
        return False
    src = stmt.sources.get(period.label)
    if src is None or src.form == "derived":
        return True
    return (bool(row.value_src) and period.label not in row.value_src
            and row.values.get(period.label) is not None)


def _copy(ref: str) -> str:
    return f'=IF({ref}="","",{ref})'


def _minus(a: str, b: str) -> str:
    return f'=IF(OR({a}="",{b}=""),"",N({a})-N({b}))'


def _ltm(f: str, y: str, p: str) -> str:
    return f'=IF(OR({f}="",{y}="",{p}=""),"",N({f})+N({y})-N({p}))'


def derived_formula(stmt: MergedStatement, row: MergedRow, period: Period,
                    cols: dict[str, int], row_nums: dict[str, int],
                    cash: tuple[set, set]) -> str | None:
    """The formula for a derived cell (``is_derived_cell``), or None for a blank cell.
    Mirrors ``derive.fill_derived``: same plan, same components, same row rules."""
    if row.is_abstract:
        return None
    plan = _plan(stmt, period, {p.label for p in stmt.periods})
    if plan is None:
        return None
    op, parts = _parts(plan[0])
    if any(lb not in cols for lb in parts):
        return None                         # a component period is absent (e.g. no 6M)

    def ref(lb: str, key: str = row.key) -> str:
        return f"{S.col(cols[lb])}{row_nums[key]}"

    begin_keys, end_keys = cash
    if row.key in (begin_keys | end_keys) and op != "copy":
        if not all(lb in stmt.sources for lb in parts):
            return None
        closes, opens = _balance_labels(op, parts)
        if row.key in end_keys:
            return _copy(ref(closes))
        src = next((r.key for r in stmt.rows
                    if r.key in end_keys and r.values.get(opens) is not None), None)
        return None if src is None else _copy(ref(opens, src))
    if op == "copy":
        return _copy(ref(parts[0]))
    if row.unit not in _ADDITIVE_UNITS:
        return None
    if op == "minus":
        return _minus(ref(parts[0]), ref(parts[1]))
    return _ltm(ref(parts[0]), ref(parts[1]), ref(parts[2]))


# ---- writer -----------------------------------------------------------------------------
def write_as_reported(wb, stmt: MergedStatement, sheet_name: str,
                      entity_type: str = "corporation", mapping: dict | None = None
                      ) -> dict[str, int]:
    """Write one statement; returns the sheet row of every ``MergedRow.key``. Share-count
    and per-share rows are labelled shares or units by ``entity_type``. ``mapping``
    (``resolve`` output) identifies the cash balance rows of a cash flow statement, as it
    does for ``derive.fill_derived``; without it the label rule applies."""
    ws = S.get_sheet(wb, sheet_name)
    periods = sheet_periods(stmt)
    cols = period_columns(stmt)
    quarterly = has_quarters(stmt)
    last_col = max(cols.values(), default=S.DSC - 1)
    S.title_bar(ws, 2, f"{STATEMENT_TITLES.get(stmt.stype, stmt.stype)} (As Reported)", last_col,
                subtitle=f"{stmt.currency} in millions except per-{unit_noun(entity_type)}; "
                         "blue = SEC-reported value")
    hdr = header_row(stmt)
    if quarterly:
        ws.cell(4, 2, LEGEND).font = _FONT_LEGEND
    S.header_row(ws, hdr, ["Key", "Line item", "Unit"], 1)
    for p in periods:
        c = ws.cell(hdr, cols[p.label], p.label)
        c.font = _FONT_HEADER_DERIVED if p.kind in ("derived_q", "ltm") else S.FONT_BOLD
        c.fill = S.FILL_HEADER
        c.alignment = Alignment(horizontal="center")
    ws.cell(hdr, 2).alignment = Alignment(horizontal="left")
    S.set_widths(ws, {"A": 30, "B": 48, "C": 10})
    for c in cols.values():
        S.set_widths(ws, {c: 13})
    if quarterly:
        S.set_widths(ws, {S.DSC + sum(p.kind == "annual" for p in periods): DIVIDER_WIDTH})
    ws.column_dimensions["A"].hidden = True
    ws.freeze_panes = f"D{hdr + 1}"

    first = hdr + 1
    rows: dict[str, int] = {row.key: r for r, row in enumerate(stmt.rows, start=first)}
    cash = _cash_rows(stmt, mapping)
    for r, row in enumerate(stmt.rows, start=first):
        text = row.label + ("" if row.still_reported else " (no longer reported)")
        total = (not row.is_abstract) and row.label.strip().lower().startswith("total")
        base = S.FONT_BOLD if (row.is_abstract or total) else S.FONT_BASE
        ws.cell(r, 1, row.key).font = S.FONT_BASE
        lab = ws.cell(r, 2, text)
        lab.font = S.FONT_DROPPED if not row.still_reported else base
        lab.alignment = Alignment(indent=row.indent)
        ws.cell(r, 3, unit_note(row.unit, stmt.currency, entity_type)).font = S.FONT_BASE
        fmt = _FORMATS.get(row.unit, S.FMT_MONEY)
        for p in periods:
            c = ws.cell(r, cols[p.label])
            derived = is_derived_cell(stmt, row, p)
            if derived:
                f = derived_formula(stmt, row, p, cols, rows, cash)
                if f is not None:
                    c.value = f
                    c.number_format = fmt
            else:
                v = row.values.get(p.label)
                if v is not None and not row.is_abstract:
                    c.value = v
                    c.number_format = fmt
            if not row.still_reported:
                c.font = S.FONT_DROPPED
            elif derived:
                c.font = _FONT_DERIVED_BOLD if total else S.FONT_FORMULA
            else:
                c.font = S.FONT_INPUT_BOLD if total else S.FONT_INPUT
        for c_i in range(1, last_col + 1):
            cell = ws.cell(r, c_i)
            if row.is_abstract:
                cell.fill = S.FILL_SECTION
            elif total:
                cell.fill = S.FILL_SUBTOTAL
                cell.border = S.BORDER_TOP
    return rows
