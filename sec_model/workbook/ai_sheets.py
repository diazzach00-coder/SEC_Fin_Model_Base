"""Flat sheets for an AI reader (spec 5.7): ``Facts``, ``Notes``, ``Filings`` and ``AI Guide``.

``Facts`` holds every number in the workbook as one row per (statement, line, period),
values snapshotted at build time; ``Notes`` the filings' notes (and MD&A / risk factors)
as text, chunked under Excel's cell limit; ``Filings`` one row per filing used. All three
are Excel tables with a frozen header and share the join keys ``fiscal_year`` +
``fiscal_quarter`` and ``accession``. ``AI Guide`` explains them in plain words.
"""
import logging
from dataclasses import dataclass, field
from datetime import date

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.table import Table, TableStyleInfo

from sec_model.labels import unit_noun
from sec_model.notes import chunk
from sec_model.types import Filing, MergedStatement, NoteRecord, Period
from . import styles as S
from .asreported import is_derived_cell, sheet_periods, unit_note
from .inputs_sheets import unit_for

log = logging.getLogger(__name__)

FACTS, NOTES, FILINGS, AI_GUIDE = "Facts", "Notes", "Filings", "AI Guide"

FACTS_COLUMNS = ["ticker", "statement", "line_key", "label", "xbrl_tag", "period_label",
                 "period_end", "months", "fiscal_year", "fiscal_quarter", "value", "unit",
                 "currency", "source", "accession", "form", "filing_date", "r_file_url"]
NOTES_COLUMNS = ["ticker", "accession", "form", "filing_date", "period_end", "fiscal_year",
                 "fiscal_quarter", "note_no", "title", "part", "parts", "chars", "text",
                 "r_file_url"]
FILINGS_COLUMNS = ["accession", "form", "filing_date", "period_end", "fiscal_year",
                   "fiscal_quarter", "statements_found", "notes_count", "mdna_found",
                   "primary_doc_url"]

# Workbook size cap (spec 7): past this many characters of note text, notes outside the
# quarterly window keep only their first TRUNCATE_KEEP characters in the workbook.
NOTES_CAP_CHARS = 40_000_000
TRUNCATE_KEEP = 2000
TRUNCATED_SUFFIX = " […truncated; full text in the companion JSON]"
_DATE_FMT = "yyyy-mm-dd"
_FONT_H1 = Font(name=S.FONT_NAME, size=14, bold=True, color=S.NAVY)
_FONT_H2 = Font(name=S.FONT_NAME, size=11, bold=True, color=S.NAVY)


# ---- rows -------------------------------------------------------------------------------
def _fy_of(label: str) -> int | None:
    digits = "".join(ch for ch in label[2:6] if ch.isdigit())
    return int(digits) if label.startswith("FY") and len(digits) == 4 else None


def _forecast_end(last_end: date, label: str) -> date | None:
    fy = _fy_of(label)
    if fy is None or last_end is None:
        return None
    try:
        return last_end.replace(year=fy)
    except ValueError:                              # Feb 29 in a non-leap year
        return last_end.replace(year=fy, day=28)


def facts_from(statements: dict[str, MergedStatement], model_values: dict | None,
               periods: list[Period], meta: dict) -> list[dict]:
    """The ``Facts`` rows (dicts keyed by ``FACTS_COLUMNS``).

    As-Reported rows: every non-abstract row of IS / BS / CF for every period with a value;
    ``source`` is ``derived`` for cells `derive.fill_derived` produced, else ``reported``;
    provenance from the statement's ``sources`` (a derived period's accession is
    ``a+b``). Balance sheet rows are instants (``months`` blank). Model rows: every visible
    line of ``meta["spec"]`` (or every key of ``model_values`` without a spec) for
    ``fy_labels + fcst_labels``, ``source`` ``reported`` for history and ``forecast`` for
    forecast years. ``meta``: ticker, currency, entity_type, fy_labels, fcst_labels,
    fy_ends, spec (optional)."""
    ticker, currency = meta.get("ticker", ""), meta.get("currency", "USD")
    entity = meta.get("entity_type", "corporation")
    by_label = {p.label: p for p in periods}
    out: list[dict] = []
    for stype in ("IS", "BS", "CF"):
        stmt = statements.get(stype)
        if stmt is None:
            continue
        plist = [by_label.get(p.label, p) for p in sheet_periods(stmt)]
        for row in stmt.rows:
            if row.is_abstract:
                continue
            unit = unit_note(row.unit, stmt.currency, entity)
            label = facts_label(row.key, row.label)
            for p in plist:
                v = row.values.get(p.label)
                if v is None:
                    continue
                src = stmt.sources.get(p.label)
                derived = is_derived_cell(stmt, row, p)
                out.append({
                    "ticker": ticker, "statement": stype, "line_key": row.key,
                    "label": label, "xbrl_tag": row.tag, "period_label": p.label,
                    "period_end": p.end, "months": None if stype == "BS" else p.months,
                    "fiscal_year": p.fy or _fy_of(p.label),
                    "fiscal_quarter": None if p.kind == "annual" else p.q,
                    "value": v, "unit": unit, "currency": stmt.currency,
                    "source": "derived" if derived else "reported",
                    "accession": src.accession if src else None,
                    "form": src.form if src else None,
                    "filing_date": src.filing_date if src else None,
                    "r_file_url": (src.r_url or None) if src else None})
    out.extend(_model_facts(model_values or {}, meta, ticker, currency, entity))
    return out


def facts_label(key: str, label: str) -> str:
    """The Facts label: the line's label, plus `` [Member]`` when the row key names a
    dimension member (``tag|label|oke_CommoditySalesMember`` -> ``Revenues [CommoditySales]``),
    so a segment breakdown is never mistaken for the total that shares its label."""
    if "|" not in key:
        return label
    last = key.rsplit("|", 1)[-1]
    if not last.endswith("Member"):
        return label
    short = last.split("_", 1)[-1].removesuffix("Member")
    return f"{label} [{short}]" if short else label


def _model_facts(values: dict, meta: dict, ticker: str, currency: str, entity: str) -> list:
    hist, fcst = list(meta.get("fy_labels", [])), list(meta.get("fcst_labels", []))
    fy_ends = meta.get("fy_ends", {})
    last_end = fy_ends.get(hist[-1]) if hist else None
    spec = meta.get("spec")
    lines = ([(ld.key, ld.label, ld.fmt) for ld in spec.lines if not ld.hidden]
             if spec is not None else [(k, k, "money") for k in values])
    out = []
    for key, text, fmt in lines:
        series = values.get(key) or {}
        for lb in hist + fcst:
            v = series.get(lb)
            if v is None or isinstance(v, bool) or not isinstance(v, (int, float)):
                continue
            is_fcst = lb in fcst
            out.append({
                "ticker": ticker, "statement": "Model", "line_key": key, "label": text,
                "xbrl_tag": None, "period_label": lb,
                "period_end": _forecast_end(last_end, lb) if is_fcst else fy_ends.get(lb),
                "months": 12, "fiscal_year": _fy_of(lb), "fiscal_quarter": None,
                "value": v, "unit": unit_for(fmt, currency, entity), "currency": currency,
                "source": "forecast" if is_fcst else "reported", "accession": None,
                "form": None, "filing_date": None, "r_file_url": None})
    return out


def filing_row(filing: Filing, *, fy: int, q: int | None, statements_found: str,
               notes_count: int, mdna_found: bool) -> dict:
    """One ``Filings`` row (dict keyed by ``FILINGS_COLUMNS``)."""
    return {"accession": filing.accession, "form": filing.form,
            "filing_date": filing.filing_date, "period_end": filing.report_date,
            "fiscal_year": fy, "fiscal_quarter": q, "statements_found": statements_found,
            "notes_count": notes_count, "mdna_found": bool(mdna_found),
            "primary_doc_url": filing.folder_url + filing.primary_doc}


def note_sort_key(rec: NoteRecord) -> tuple:
    return (rec.period_end, rec.accession, rec.note_no)


def truncated_text(text: str) -> str:
    return text[:TRUNCATE_KEEP] + TRUNCATED_SUFFIX


def note_rows(notes: list[NoteRecord]) -> list[dict]:
    """The ``Notes`` rows: one per chunk (`notes.chunk`), sorted by (period_end, accession,
    note_no, part). A note flagged ``truncated_in_workbook`` is one part: its first
    ``TRUNCATE_KEEP`` characters and the truncation marker. ``chars`` is the full note's."""
    out = []
    for rec in sorted(notes, key=note_sort_key):
        parts = [truncated_text(rec.text)] if rec.truncated_in_workbook else chunk(rec.text)
        for i, text in enumerate(parts, start=1):
            out.append({"ticker": rec.ticker, "accession": rec.accession, "form": rec.form,
                        "filing_date": rec.filing_date, "period_end": rec.period_end,
                        "fiscal_year": rec.fy, "fiscal_quarter": rec.q,
                        "note_no": rec.note_no, "title": rec.title, "part": i,
                        "parts": len(parts), "chars": rec.chars, "text": text,
                        "r_file_url": rec.r_file_url})
    return out


def notes_chars(notes: list[NoteRecord]) -> int:
    """Characters of note text the Notes sheet would hold (the workbook size estimate):
    a note flagged ``truncated_in_workbook`` counts its truncated text."""
    return sum(len(truncated_text(n.text)) if n.truncated_in_workbook else len(n.text)
               for n in notes)


def apply_notes_cap(notes: list[NoteRecord], latest_fy: int, q_years: int,
                    cap: int | None = None) -> bool:
    """When the notes' text exceeds ``cap`` characters, flag ``truncated_in_workbook`` on
    every note outside the quarterly window (``fy <= latest_fy - q_years``, ``latest_fy``
    the latest fiscal year with any period): the Notes sheet then keeps only their first
    ``TRUNCATE_KEEP`` characters (the companion JSON keeps the full text). ``cap`` defaults
    to ``NOTES_CAP_CHARS``. Logs the estimate after truncating (a warning if still over the
    cap). Returns whether the cap applied."""
    cap = NOTES_CAP_CHARS if cap is None else cap
    before = notes_chars(notes)
    if before <= cap:
        return False
    for rec in notes:
        if not rec.fy > latest_fy - q_years:
            rec.truncated_in_workbook = True
    after = notes_chars(notes)
    (log.warning if after > cap else log.info)(
        "Notes text %s chars > cap %s: truncated %s older notes; estimate now %s chars",
        before, cap, sum(n.truncated_in_workbook for n in notes), after)
    return True


# ---- sheet writers ----------------------------------------------------------------------
def _put(ws, r: int, c: int, v):
    """Write a plain value: dates get an ISO format; text is never a formula and never
    carries characters Excel rejects."""
    if isinstance(v, str):
        v = ILLEGAL_CHARACTERS_RE.sub("", v)
    cell = ws.cell(r, c, v)
    if isinstance(v, str) and v.startswith("="):
        cell.data_type = "s"
    elif isinstance(v, date):
        cell.number_format = _DATE_FMT
    return cell


def _table(ws, name: str, columns: list[str], rows: list[dict], widths: dict,
           text_col: str | None = None) -> None:
    """Header in row 1, one row per dict, frozen header; an Excel table (autofilter) when
    there are rows, a plain autofilter on the header otherwise."""
    for c, name_ in enumerate(columns, start=1):
        cell = ws.cell(1, c, name_)
        cell.font = S.FONT_BOLD
        cell.fill = S.FILL_HEADER
    text_i = columns.index(text_col) + 1 if text_col else None
    for r, row in enumerate(rows, start=2):
        for c, key in enumerate(columns, start=1):
            v = row.get(key)
            if v is None or v == "":
                continue
            cell = _put(ws, r, c, v)
            if c == text_i:
                cell.alignment = Alignment(wrap_text=False)
    S.set_widths(ws, widths)
    ws.freeze_panes = "A2"
    ref = f"A1:{S.col(len(columns))}{len(rows) + 1}"
    if rows:
        t = Table(displayName=name, ref=ref)
        t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
        ws.add_table(t)
    else:
        ws.auto_filter.ref = ref


def write_facts(wb, facts_rows: list[dict]):
    ws = S.get_sheet(wb, FACTS)
    _table(ws, "FactsTable", FACTS_COLUMNS, facts_rows,
           {"A": 8, "B": 9, "C": 40, "D": 48, "E": 40, "F": 16, "G": 12, "H": 8, "I": 11,
            "J": 13, "K": 14, "L": 11, "M": 9, "N": 10, "O": 44, "P": 9, "Q": 12, "R": 50})
    vcol = FACTS_COLUMNS.index("value") + 1
    for r in range(2, len(facts_rows) + 2):
        ws.cell(r, vcol).number_format = "#,##0.00##;(#,##0.00##)"
    return ws


def write_notes(wb, note_rows_: list[dict]):
    """``note_rows_``: `note_rows` output. Text column width 120, wrap off."""
    ws = S.get_sheet(wb, NOTES)
    _table(ws, "NotesTable", NOTES_COLUMNS, note_rows_,
           {"A": 8, "B": 22, "C": 8, "D": 12, "E": 12, "F": 11, "G": 13, "H": 9, "I": 40,
            "J": 6, "K": 6, "L": 9, "M": 120, "N": 60}, text_col="text")
    return ws


def write_filings(wb, filing_rows: list[dict]):
    """One row per filing used, in (period_end, filing_date) order; the primary document
    URL is a hyperlink."""
    ws = S.get_sheet(wb, FILINGS)
    rows = sorted(filing_rows, key=lambda f: (f.get("period_end") or date.min,
                                              f.get("filing_date") or date.min))
    _table(ws, "FilingsTable", FILINGS_COLUMNS, rows,
           {"A": 22, "B": 8, "C": 12, "D": 12, "E": 11, "F": 13, "G": 16, "H": 12, "I": 12,
            "J": 90})
    ucol = FILINGS_COLUMNS.index("primary_doc_url") + 1
    for r, row in enumerate(rows, start=2):
        if row.get("primary_doc_url"):
            ws.cell(r, ucol).hyperlink = row["primary_doc_url"]
            ws.cell(r, ucol).font = S.FONT_LINK
    return ws


# ---- AI Guide ---------------------------------------------------------------------------
@dataclass
class GuideInfo:
    company: str
    ticker: str
    currency: str = "USD"
    quarterly_window: str = "none"           # e.g. "FY2024-FY2026 Q3"
    notes_count: int = 0
    facts_count: int = 0
    notes_on: bool = True
    truncated: bool = False                  # the size cap shortened some notes
    sheet_names: list[str] = field(default_factory=list)
    entity_type: str = "corporation"         # "corporation" | "partnership" (units wording)


EXAMPLE_QUESTIONS = [
    "Which quarter had the largest total-debt decrease (deleveraging), and what do the Debt "
    "and Liquidity notes for that quarter say?",
    "Revenue jumped in one quarter. Which filing reported it, and what does that "
    "filing's MD&A say drove it?",
    "Was the latest Q4* (derived fourth quarter) cash from operations unusual, and is "
    "there anything in the 10-K notes about it?",
]

_SHEETS = [
    ("Cover", "Company, fiscal years and quarterly window, filings used, check counts, "
              "links to every sheet."),
    ("AI Guide", "This sheet."),
    ("Checks", "Accounting checks per period (balance sheet balances, net income ties, cash "
               "roll). Column C is PASS / WARN / FAIL / SKIP."),
    ("Model", "The annual 3-statement model: history from the filings, then the forecast "
              "years (labels ending in E). Live formulas."),
    ("Revenue Streams", "Optional revenue build-up feeding the Model's forecast revenue."),
    ("Drivers", "Forecast assumptions (growth, margins, rates). Editing them changes the "
                "Model, WACC and DCF; it does not change Facts."),
    ("WACC", "Discount rate build."),
    ("DCF", "Discounted cash flow valuation off the Model's forecast."),
    ("Facts", "Every number as a flat table: one row per statement line per period, with "
              "the filing it came from. Start here for any numeric question."),
    ("Notes", "The text of every filing note, plus MD&A and Risk factors, one row per note "
              "(long notes are split into parts)."),
    ("Filings", "One row per SEC filing used: form, dates, fiscal period, what was found."),
    ("Mapping", "Which As-Reported line feeds each standard concept (Revenue, Total debt, "
                "...); edit the yellow keys to repoint."),
    ("IS (As Reported)", "Income statement exactly as filed, all periods. Derived columns "
                         "are formulas."),
    ("BS (As Reported)", "Balance sheet as filed."),
    ("CF (As Reported)", "Cash flow statement as filed (10-Q cash flows are year-to-date)."),
    ("Sources", "The filing and R-page URL behind each annual statement column."),
]


def guide_lines(info: GuideInfo) -> list[tuple[str, str]]:
    """(style, text) rows of the AI Guide: style "h1", "h2" or "" (body)."""
    q = info.quarterly_window
    noun = unit_noun(info.entity_type)
    lines: list[tuple[str, str]] = [
        ("h1", f"AI Guide: how to read this workbook ({info.company}, {info.ticker})"),
        ("", "Written for an assistant (such as Claude in Excel) reading this workbook. Every "
             "number is in the Facts sheet and every note's text in the Notes sheet; both are "
             "flat tables keyed by fiscal period and SEC accession number, so a question about "
             "the numbers can be answered from Facts and explained from Notes."),
        ("", f"This build: quarterly window {q}; {info.facts_count:,} Facts rows; "
             f"{info.notes_count:,} notes captured"
             + ("" if info.notes_on else " (note capture was off for this build: Notes is empty)")
             + "."),
        ("h2", "Sheets"),
    ]
    present = set(info.sheet_names) if info.sheet_names else None
    for name, what in _SHEETS:
        if present is None or name in present:
            lines.append(("", f"{name}: {what}"))
    lines += [
        ("h2", "Period labels"),
        ("", "FY2025 = fiscal year 2025 (12 months, from the 10-K). Fiscal years are named by "
             "the calendar year they end in."),
        ("", "FY2026 Q3 = the three months of fiscal Q3 2026 (from the 10-Q). FY2026 3M / 6M / 9M "
             "= year-to-date periods as filed (a 10-Q cash flow statement is year-to-date)."),
        ("", "FY2025 Q4* = derived fourth quarter: FY2025 minus FY2025 9M (no filing reports Q4 "
             "alone). The * marks any derived column. A discrete quarter the filing did not "
             "report (most 10-Q cash flows) is derived the same way: Q2 = 6M - 3M, Q3 = 9M - 6M."),
        ("", "LTM FY2026 Q3 = last twelve months to that quarter: FY2025 + FY2026 9M - FY2025 9M. "
             "Balance sheet Q4* = the 10-K balance sheet; balance sheet LTM = the latest quarter's."),
        ("", "Forecast years end in E (FY2027E) and appear only in the Model, Drivers, DCF and "
             "the Model rows of Facts."),
        ("h2", "Units"),
        ("", f"Money is in millions of {info.currency} ($MM). {noun.capitalize()} counts are in "
             f"millions (MM {noun}s). Per-{noun} figures are in {info.currency} per {noun}. "
             "Percentages in the Model are fractions (0.05 = 5%). The unit column of Facts says "
             "which applies to each row."),
        ("h2", "Facts columns"),
        ("", "ticker; statement (IS, BS, CF for the As-Reported statements, Model for Model "
             "lines); line_key (the row key on the As-Reported sheet, column A, or the Model "
             "line key); label (line name as filed); xbrl_tag (us-gaap_ or company tag); "
             "period_label; period_end (date); months (3, 6, 9, 12; blank for balance sheet "
             "instants); fiscal_year; fiscal_quarter (1-4; blank for a fiscal year); value; "
             "unit; currency; source (reported = as filed, derived = computed from two filings, "
             "forecast = Model forecast); accession (SEC accession number; a derived value lists "
             "both filings as a+b); form; filing_date; r_file_url (the SEC page the value came "
             "from)."),
        ("", "For debt, cash, revenue and the like, filter statement and label (or xbrl_tag), "
             "e.g. label containing 'debt' on statement BS; line_key identifies one line "
             "across periods."),
        ("", "Rows can share a label. A line_key ending in |...Member (the label then carries "
             "the member in brackets, e.g. 'Revenues [CommoditySales]') is a segment or "
             "dimension breakdown of the line with the bare label; current and non-current "
             "lines, or the same tag reported twice, can also share a label: never sum rows "
             "that share a label; select by line_key or xbrl_tag. Totals are the rows without "
             "a member."),
        ("h2", "Balance sheet rows: read before computing changes"),
        ("", "A balance sheet is a point in time, so Facts repeats ONE date under several "
             "labels: the Q4* row equals the fiscal-year row (same period_end), the 9M row "
             "equals the Q3 row, and the LTM row equals the latest quarter. Before computing "
             "changes, keep one row per line_key and period_end (drop duplicate period_end "
             "values, preferring the row whose source is reported)."),
        ("", "Total debt: if a BS row's label matches total debt or total borrowings, use it "
             "alone. Otherwise total debt = short-term borrowings / commercial paper + current "
             "maturities of long-term debt + long-term debt: sum the BS rows whose label "
             "contains debt, borrowing, commercial paper or notes payable, excluding debt "
             "issuance costs (and abstract headings), one row per line_key. The Mapping "
             "sheet's Total debt concept is NOT in Facts in this version."),
        ("", "Consecutive balance-sheet points need not be one quarter apart: when only the "
             "latest 10-Q of a year is in the window the next point after a fiscal year end can "
             "be Q3 (nine months later). Report the span of each change (from period_end to "
             "period_end), not just 'the quarter'."),
        ("h2", "Notes columns"),
        ("", "ticker; accession; form (10-K or 10-Q); filing_date; period_end; fiscal_year; "
             "fiscal_quarter (blank for a 10-K); note_no (order in the filing; 0 = MD&A or "
             "Risk factors from the main document); title; part and parts (a note longer than "
             "32,000 characters is split across rows: read parts 1..parts in order); chars "
             "(length of the whole note); text; r_file_url (the note on sec.gov)."),
        ("", f"A note whose text ends with '{TRUNCATED_SUFFIX.strip()}' was shortened to its "
             f"first {TRUNCATE_KEEP:,} characters to keep the workbook under the size limit; "
             f"the full text is in the companion JSON file ({info.ticker}_data.json)."),
        ("h2", "Filings columns"),
        ("", "accession; form; filing_date; period_end; fiscal_year; fiscal_quarter; "
             "statements_found (e.g. IS/BS/CF); notes_count; mdna_found; primary_doc_url."),
        ("h2", "How to join Facts to Notes"),
        ("", "Join on fiscal_year + fiscal_quarter: Facts.fiscal_year = Notes.fiscal_year and "
             "Facts.fiscal_quarter = Notes.fiscal_quarter gives the 10-Q notes for a quarter "
             "(the 9M and LTM rows carry the quarter they end in). For a fiscal year (blank "
             "fiscal_quarter) or a Q4* row, use the 10-K notes: Notes rows with that "
             "fiscal_year, form 10-K and a blank fiscal_quarter."),
        ("", "Or join on accession: Notes.accession = Facts.accession; for a derived Facts row "
             "split the accession on '+' and use either filing. Filings has one row per "
             "accession."),
        ("h2", "What is live and what is a snapshot"),
        ("", "Facts is a build-time snapshot: plain numbers, including the forecast at its "
             "default drivers. The Model, Drivers, WACC and DCF sheets are live formulas and "
             "change when an input is edited; quote the Model sheet for current forecast "
             "values. The derived columns on the As-Reported sheets are formulas too."),
    ]
    if info.truncated:
        lines.append(("", "This build shortened some older notes (outside the quarterly window) "
                          f"in the Notes sheet; their text ends with '{TRUNCATED_SUFFIX.strip()}' "
                          "and the full text is in the companion JSON file."))
    steps = [
        "Filter Facts to statement = BS. If a row's label matches total debt or total "
        "borrowings use it alone; otherwise take the rows whose label contains debt, "
        "borrowing, commercial paper or notes payable, excluding debt issuance costs. Keep one "
        "row per line_key and period_end (drop the duplicate period_end rows of Q4*, 9M and "
        "LTM, preferring source = reported); sum per period_end, sort by period_end and "
        "compute the change from each balance-sheet date to the next. Take the largest "
        "total-debt decrease (the most negative change; this is deleveraging -- for an "
        "increase take the maximum instead) and report the span between the two balance-sheet "
        "dates (e.g. 2025-12-31 to 2026-09-30 is nine months, not one quarter); note that "
        "row's fiscal_year and fiscal_quarter. Then filter Notes to the same fiscal_year and "
        "fiscal_quarter (or that row's accession) and title matching debt, credit, liquidity "
        "or subsequent; read the text (all parts) and cite the accession and filing_date.",
        "Filter Facts to statement = IS and the revenue line, compare quarters (period_label "
        "like FY2026 Q3) and find the jump; take that row's accession. Filter Notes to that "
        "accession with note_no = 0 and title MD&A, and search the text for revenue; cite the "
        "filing from Filings.",
        "Filter Facts to statement = CF, the operating cash flow line and period_label ending "
        "Q4*; compare with the other quarters. Its source is derived (FY minus 9M), so check "
        "the 10-K: Notes rows with that fiscal_year, form 10-K, blank fiscal_quarter.",
    ]
    lines.append(("h2", "Worked examples"))
    for i, (qn, how) in enumerate(zip(EXAMPLE_QUESTIONS, steps), start=1):
        lines.append(("", f"{i}. \"{qn}\""))
        lines.append(("", f"   How: {how}"))
    return lines


def write_ai_guide(wb, info: GuideInfo):
    """Plain-text rows in column B (width 120, wrapped)."""
    ws = S.get_sheet(wb, AI_GUIDE)
    S.set_widths(ws, {"A": 3, "B": 120})
    for r, (style, text) in enumerate(guide_lines(info), start=2):
        c = ws.cell(r, 2, text)
        c.font = {"h1": _FONT_H1, "h2": _FONT_H2}.get(style, S.FONT_BASE)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.sheet_view.showGridLines = False
    return ws
