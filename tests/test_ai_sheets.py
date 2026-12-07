"""Facts / Notes / Filings / AI Guide sheets and the period-aware build_workbook."""
import json
from dataclasses import replace
from datetime import date
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

import golden_digest
from oke_build import BIG_NOTE_CHARS, OKE_REV, K, Q, annual_only, quarterly
from sec_model.notes import chunk
from sec_model.types import NoteRecord
from sec_model.workbook import ai_sheets as A
from sec_model.workbook.build import SHEET_ORDER, build_workbook, quarterly_window

OLD_SHEETS = ["Cover", "Checks", "Model", "Revenue Streams", "Drivers", "WACC", "DCF",
              "Mapping", "IS (As Reported)", "BS (As Reported)", "CF (As Reported)", "Sources"]


@pytest.fixture(scope="module")
def okeq():
    return quarterly()


def _build(b, **kw):
    args = dict(periods=b.periods, notes=b.notes, filings_rows=b.filings_rows,
                model_values=b.forecast, q_years=2, notes_on=True)
    args.update(kw)
    return load_workbook(BytesIO(build_workbook(**b.kwargs, **args)))


@pytest.fixture(scope="module")
def wbq(okeq):
    return _build(okeq)


def _meta(b):
    k = b.kwargs
    return {"ticker": "OKE", "currency": "USD", "entity_type": k["spec"].entity_type,
            "fy_labels": k["fy_labels"], "fcst_labels": k["fcst_labels"],
            "fy_ends": k["fy_ends"], "spec": k["spec"]}


def _sheet_rows(ws) -> list[dict]:
    head = [c.value for c in ws[1]]
    head = head[:head.index(None)] if None in head else head
    return [dict(zip(head, (c.value for c in row[:len(head)])))
            for row in ws.iter_rows(min_row=2) if row[0].value is not None]


# ---- Facts -------------------------------------------------------------------------------
def test_facts_rows_cover_every_value_and_every_model_line(okeq):
    facts = A.facts_from(okeq.statements, okeq.forecast, okeq.periods, _meta(okeq))
    stmt_cells = sum(1 for st in okeq.statements.values() for row in st.rows
                     if not row.is_abstract for p in st.periods
                     if row.values.get(p.label) is not None)
    spec, cols = okeq.kwargs["spec"], okeq.kwargs["fy_labels"] + okeq.kwargs["fcst_labels"]
    model_cells = sum(1 for ld in spec.lines if not ld.hidden for lb in cols
                      if okeq.forecast.get(ld.key, {}).get(lb) is not None)
    assert len(facts) == stmt_cells + model_cells
    assert model_cells > 0 and stmt_cells > 500
    assert all(list(f) == A.FACTS_COLUMNS for f in facts)

    spot = next(f for f in facts if f["statement"] == "IS" and f["line_key"] == OKE_REV
                and f["period_label"] == "FY2026 Q3")
    assert (spot["value"], spot["accession"], spot["form"], spot["source"]) == \
        (12455.0, Q.accession, "10-Q", "reported")
    assert (spot["fiscal_year"], spot["fiscal_quarter"], spot["months"]) == (2026, 3, 3)
    assert spot["period_end"] == date(2026, 9, 30) and spot["unit"] == "$MM"
    assert spot["xbrl_tag"] == OKE_REV and spot["ticker"] == "OKE"
    q4 = next(f for f in facts if f["line_key"] == OKE_REV and f["period_label"] == "FY2025 Q4*")
    assert (q4["value"], q4["source"], q4["accession"], q4["fiscal_quarter"]) == \
        (9065.0, "derived", f"{K.accession}+{Q.accession}", 4)
    fy = next(f for f in facts if f["line_key"] == OKE_REV and f["period_label"] == "FY2025")
    assert fy["fiscal_quarter"] is None and fy["source"] == "reported" and fy["months"] == 12
    bs = next(f for f in facts if f["statement"] == "BS")
    assert bs["months"] is None                                  # an instant
    rev_model = [f for f in facts if f["statement"] == "Model" and f["line_key"] == "REV"]
    assert {f["source"] for f in rev_model if f["period_label"].endswith("E")} == {"forecast"}
    assert {f["source"] for f in rev_model if not f["period_label"].endswith("E")} == {"reported"}
    first_fc = next(f for f in rev_model if f["period_label"] == "FY2026E")
    assert first_fc["period_end"] == date(2026, 12, 31) and first_fc["accession"] is None
    assert first_fc["xbrl_tag"] is None and first_fc["fiscal_year"] == 2026


def test_facts_sheet(wbq, okeq):
    ws = wbq["Facts"]
    assert [c.value for c in ws[1]][:len(A.FACTS_COLUMNS)] == A.FACTS_COLUMNS
    rows = _sheet_rows(ws)
    facts = A.facts_from(okeq.statements, okeq.forecast, okeq.periods, _meta(okeq))
    assert len(rows) == len(facts)
    spot = next(r for r in rows if r["line_key"] == OKE_REV and r["period_label"] == "FY2026 Q3")
    assert spot["value"] == 12455.0 and spot["accession"] == Q.accession
    assert ws.freeze_panes == "A2" and "FactsTable" in ws.tables
    assert [c.value for c in ws[1]] == A.FACTS_COLUMNS       # nothing else in the header row


# ---- Notes -------------------------------------------------------------------------------
def test_note_rows_chunk_and_sort(okeq):
    rows = A.note_rows(okeq.notes)
    big = next(n for n in okeq.notes if n.chars == BIG_NOTE_CHARS)
    parts = [r for r in rows if r["accession"] == K.accession]
    assert len(parts) == len(chunk(big.text)) == 3
    assert [r["part"] for r in parts] == [1, 2, 3] and {r["parts"] for r in parts} == {3}
    assert "".join(r["text"] for r in parts) == big.text
    assert all(len(r["text"]) <= 32000 for r in rows)
    assert {r["chars"] for r in parts} == {BIG_NOTE_CHARS}
    # (period_end, accession, note_no, part): the 10-K note first, then MD&A (0), Debt (5).
    assert [(r["fiscal_year"], r["note_no"]) for r in rows] == \
        [(2025, 7)] * 3 + [(2026, 0), (2026, 5)]
    assert parts[0]["fiscal_quarter"] is None and rows[-1]["fiscal_quarter"] == 3


def test_notes_sheet(wbq, okeq):
    ws = wbq["Notes"]
    assert [c.value for c in ws[1]] == A.NOTES_COLUMNS
    rows = _sheet_rows(ws)
    assert len(rows) == 5
    debt = next(r for r in rows if r["note_no"] == 5)
    assert debt["title"] == "Debt" and debt["accession"] == Q.accession
    assert "| $500 at 4.0% due July 2027 | $500 |" in debt["text"]
    assert debt["r_file_url"].endswith("R15.htm")
    assert next(r for r in rows if r["note_no"] == 7)["fiscal_quarter"] is None
    assert ws.freeze_panes == "A2"
    t = ws.tables["NotesTable"]
    assert t.ref == "A1:N6"
    assert ws.column_dimensions["M"].width == 120
    assert not ws["M2"].alignment.wrap_text


def test_empty_notes_sheet_has_headers_only():
    wb = Workbook()
    A.write_notes(wb, [])
    ws = wb["Notes"]
    assert [c.value for c in ws[1]] == A.NOTES_COLUMNS and ws.max_row == 1
    assert ws.auto_filter.ref == "A1:N1" and not ws.tables


def test_text_cells_are_never_formulas():
    wb = Workbook()
    rec = NoteRecord("X", "a", "10-Q", date(2026, 1, 1), date(2025, 12, 31), 2026, 1, 1,
                     "=SUM(A1)", "=1+1 \x07bell", "u", 12)
    A.write_notes(wb, A.note_rows([rec]))
    ws = wb["Notes"]
    assert ws["I2"].data_type == "s" and ws["M2"].value == "=1+1 bell"


# ---- Filings / AI Guide / Cover -----------------------------------------------------------
def test_filings_sheet(wbq):
    ws = wbq["Filings"]
    assert [c.value for c in ws[1]] == A.FILINGS_COLUMNS
    rows = _sheet_rows(ws)
    assert [(r["accession"], r["form"], r["fiscal_year"], r["fiscal_quarter"]) for r in rows] == \
        [(K.accession, "10-K", 2025, None), (Q.accession, "10-Q", 2026, 3)]
    assert rows[1]["statements_found"] == "IS/BS/CF" and rows[1]["notes_count"] == 2
    assert rows[1]["mdna_found"] is True and rows[0]["mdna_found"] is False
    assert rows[1]["primary_doc_url"] == Q.folder_url + "oke-20260930.htm"
    assert ws["J3"].hyperlink.target == rows[1]["primary_doc_url"]


def test_ai_guide(wbq):
    assert wbq.sheetnames == SHEET_ORDER
    assert wbq.sheetnames[1] == "AI Guide"
    ws = wbq["AI Guide"]
    text = "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    for q in A.EXAMPLE_QUESTIONS:
        assert q in text
    assert ("Which quarter had the largest total-debt decrease (deleveraging), and what do the Debt and "
            "Liquidity notes for that quarter say?") in text
    for needle in ("Facts.fiscal_year = Notes.fiscal_year", "Facts.fiscal_quarter = "
                   "Notes.fiscal_quarter", "Notes.accession = Facts.accession", "Q4*", "9M",
                   "LTM", "$MM", "MM shares", "snapshot", "debt, credit, liquidity",
                   "subsequent"):
        assert needle in text, needle
    for name in ("Facts", "Notes", "Filings", "Model", "Mapping"):
        assert f"{name}: " in text
    assert ws.column_dimensions["B"].width == 120
    assert ws["B3"].alignment.wrap_text is True


def test_cover_quarterly_window_notes_and_filings(wbq, okeq):
    ws = wbq["Cover"]
    kv = {ws.cell(r, 2).value: ws.cell(r, 3).value for r in range(1, ws.max_row + 1)}
    assert kv["Quarterly window"] == "FY2025–FY2026 Q3" == quarterly_window(okeq.periods)
    assert kv["Notes captured"] == 3
    assert (ws["B9"].value, ws["C9"].value) == ("Entity type", "Corporation")
    hdr = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value == "FY")
    assert [ws.cell(hdr, c).value for c in range(2, 7)] == \
        ["FY", "Form", "Accession", "Filing date", "Fiscal quarter"]
    assert [ws.cell(hdr + 2, c).value for c in range(2, 7)] == \
        ["FY2026", "10-Q", Q.accession, "2026-11-04", 3]
    links = [c.value for row in ws.iter_rows() for c in row if c.hyperlink is not None]
    assert links == SHEET_ORDER[1:]


def test_quarterly_window_none_without_quarters(okeq):
    assert quarterly_window([p for p in okeq.periods if p.kind == "annual"]) == "none"


# ---- size cap ----------------------------------------------------------------------------
def _synthetic_notes() -> list[NoteRecord]:
    """45 MB of note text: 15 notes x 3,000,000 chars over FY2023..FY2026."""
    body = ("Lorem ipsum dolor sit amet, consectetur adipiscing elit. " * 50 + "\n\n")
    text = (body * (3_000_000 // len(body) + 1))[:3_000_000]
    out = []
    for i in range(15):
        fy = 2023 + i % 4
        out.append(NoteRecord("X", f"acc-{fy}", "10-Q", date(fy, 11, 1), date(fy, 9, 30), fy, 3,
                              i + 1, f"Note {i + 1}", text, "u", len(text)))
    return out


def test_size_cap_truncates_notes_outside_the_quarterly_window():
    notes = _synthetic_notes()
    assert A.notes_chars(notes) == 45_000_000 > A.NOTES_CAP_CHARS
    assert A.apply_notes_cap(notes, latest_fy=2025, q_years=2) is True
    inside = [n for n in notes if n.fy > 2023]
    outside = [n for n in notes if n.fy <= 2023]
    assert outside and all(n.truncated_in_workbook for n in outside)
    assert not any(n.truncated_in_workbook for n in inside)
    rows = A.note_rows(notes)
    for n in outside:
        (row,) = [r for r in rows if r["note_no"] == n.note_no]
        assert row["text"] == n.text[:2000] + " […truncated; full text in the companion JSON]"
        assert (row["part"], row["parts"], row["chars"]) == (1, 1, 3_000_000)
        assert len(n.text) == 3_000_000                      # the record keeps its text
    for n in inside:
        assert sum(r["note_no"] == n.note_no for r in rows) == len(chunk(n.text))
    # Under the cap nothing changes.
    small = [replace(n, truncated_in_workbook=False) for n in notes[:2]]
    assert A.apply_notes_cap(small, 2025, 2) is False
    assert not any(n.truncated_in_workbook for n in small)


def test_build_applies_the_cap(okeq, monkeypatch):
    monkeypatch.setattr(A, "NOTES_CAP_CHARS", 1000)
    notes = [replace(n) for n in okeq.notes]
    wb = _build(okeq, notes=notes, q_years=1)
    big = next(n for n in notes if n.fy == 2025)   # window: fy > latest period fy (2026) - 1
    assert big.truncated_in_workbook
    assert not any(n.truncated_in_workbook for n in notes if n.fy == 2026)
    rows = _sheet_rows(wb["Notes"])
    assert len(rows) == 3
    assert next(r for r in rows if r["note_no"] == 7)["text"].endswith(A.TRUNCATED_SUFFIX)
    guide = " ".join(str(c.value) for row in wb["AI Guide"].iter_rows() for c in row if c.value)
    assert "companion JSON" in guide and A.TRUNCATED_SUFFIX.strip() in guide


def test_ai_guide_balance_sheet_cautions(wbq):
    text = " ".join(str(c.value) for row in wbq["AI Guide"].iter_rows() for c in row if c.value)
    for needle in ("keep one row per line_key and period_end",
                   "drop duplicate period_end", "preferring the row whose source is reported",
                   "short-term borrowings", "commercial paper", "current maturities of "
                   "long-term debt", "Total debt concept is NOT in Facts",
                   "need not be one quarter apart", "Report the span",
                   "[…truncated; full text in the companion JSON]", "companion JSON",
                   # the join ruling: decreases, a total-debt line alone, issuance costs out
                   "largest total-debt decrease", "deleveraging", "use it alone",
                   "total debt or total borrowings", "debt issuance costs", "the maximum"):
        assert needle in text, needle
    assert "ends with 'truncated'" not in text
    assert "absolute change" not in text
    assert "largest change in total debt" not in text


# ---- annual-only invariance --------------------------------------------------------------
def _cells(ws):
    return {(c.coordinate, c.value, c.number_format, c.font.b, c.font.i,
             c.font.color.rgb if c.font.color is not None else None,
             c.fill.fgColor.rgb if c.fill is not None else None)
            for row in ws.iter_rows() for c in row if c.has_style or c.value is not None}


@pytest.fixture(scope="module")
def annual_pair():
    b = annual_only()
    old = load_workbook(BytesIO(build_workbook(**b.kwargs)))
    new = load_workbook(BytesIO(build_workbook(
        **b.kwargs, periods=b.periods, notes=[], model_values=b.forecast, q_years=0,
        notes_on=False, filings_rows=[A.filing_row(K, fy=2025, q=None,
                                                   statements_found="IS/BS/CF",
                                                   notes_count=0, mdna_found=False)])))
    return b, old, new


def test_annual_only_build_keeps_every_existing_sheet(annual_pair):
    b, old, new = annual_pair
    assert old.sheetnames == OLD_SHEETS                       # the call without periods
    assert [n for n in new.sheetnames if n in OLD_SHEETS] == OLD_SHEETS
    assert new.sheetnames == SHEET_ORDER
    for name in ("IS (As Reported)", "BS (As Reported)", "CF (As Reported)", "Mapping",
                 "Model", "Drivers", "Revenue Streams", "WACC", "DCF", "Checks", "Sources"):
        assert _cells(old[name]) == _cells(new[name]), name
        assert old[name].freeze_panes == new[name].freeze_panes, name
        widths = lambda ws: {k: d.width for k, d in ws.column_dimensions.items()}  # noqa: E731
        assert widths(old[name]) == widths(new[name]), name
    ws = new["IS (As Reported)"]
    assert [ws.cell(4, c).value for c in range(1, 6)] == ["Key", "Line item", "Unit", "FY2024",
                                                          "FY2025"]
    assert ws.max_column == 5
    # Mapping Revenue FY2025: the same INDEX/MATCH formula as before periods existed.
    m = new["Mapping"]
    r = next(r for r in range(5, m.max_row + 1) if m.cell(r, 1).value == "Revenue")
    idx = f"INDEX('IS (As Reported)'!E:E, MATCH({m.cell(r, 8).coordinate}, 'IS (As Reported)'!$A:$A, 0))"
    assert m.cell(r, 5).value == f'=IFERROR(IF({idx}="","",{idx}),"")'


def test_annual_only_ai_sheets(annual_pair):
    b, _, new = annual_pair
    facts = _sheet_rows(new["Facts"])
    assert facts and {f["period_label"] for f in facts if f["statement"] != "Model"} == \
        {"FY2024", "FY2025"}
    assert {f["fiscal_quarter"] for f in facts} == {None}
    assert [c.value for c in new["Notes"][1]] == A.NOTES_COLUMNS and new["Notes"].max_row == 1
    cover = new["Cover"]
    kv = {cover.cell(r, 2).value: cover.cell(r, 3).value for r in range(1, cover.max_row + 1)}
    assert kv["Quarterly window"] == "none" and kv["Notes captured"] == 0
    assert "annual rows only" in kv["Facts"] and "note capture off" in kv["Notes"]


# ---- golden snapshot of the annual-only workbook (generated from commit 28d5f29) ---------
GOLDEN = Path(__file__).parent / "fixtures" / "golden" / "oke_annual_28d5f29.json"


@pytest.fixture(scope="module")
def annual_xlsx():
    return golden_digest.annual_xlsx()


@pytest.mark.parametrize("shape", ["plain", "pipeline"])
def test_annual_only_workbook_matches_the_golden_snapshot(annual_xlsx, shape):
    # "plain": build_workbook without periods (how the golden was generated); "pipeline":
    # the call the pipeline makes in annual-only mode (periods = the annual periods, no
    # notes, model_values). Both must reproduce the golden sheets.
    if shape == "pipeline":
        b = annual_only()
        annual_xlsx = build_workbook(**b.kwargs, periods=b.periods, notes=[],
                                     model_values=b.forecast, q_years=0, notes_on=False)
    golden = json.loads(GOLDEN.read_text(encoding="utf-8"))
    got = golden_digest.digest(annual_xlsx)
    assert got["sheet_order"] == golden["sheet_order"]
    for name in golden_digest.GOLDEN_SHEETS:
        assert got[name] == golden[name], name


@pytest.mark.parametrize("sheet, change", [
    ("IS (As Reported)", lambda ws: setattr(ws.column_dimensions["D"], "width", 14)),
    ("IS (As Reported)", lambda ws: setattr(ws["D7"], "font", Font(bold=True))),
    ("Mapping", lambda ws: setattr(ws["E5"], "value", ws["E5"].value.replace("E:E", "D:D"))),
])
def test_golden_digest_catches_annual_changes(annual_xlsx, sheet, change):
    wb = load_workbook(BytesIO(annual_xlsx))
    change(wb[sheet])
    buf = BytesIO()
    wb.save(buf)
    golden = json.loads(GOLDEN.read_text(encoding="utf-8"))
    assert golden_digest.digest(buf.getvalue())[sheet] != golden[sheet]


def test_ai_guide_label_ambiguity_and_entity_units(okeq):
    # Rows can share a label (dimension members, current vs non-current): the guide says so,
    # names the |...Member marker and tells the reader to select by line_key / xbrl_tag.
    text = " ".join(t for _, t in A.guide_lines(A.GuideInfo(company="X", ticker="OKE")))
    for needle in ("share a label", "Member", "never sum rows that share a label",
                   "select by line_key", "rows without a member"):
        assert needle in text, needle
    assert "per share" in text and "per unit" not in text
    lp = " ".join(t for _, t in A.guide_lines(A.GuideInfo(company="X", ticker="EPD",
                                                          entity_type="partnership")))
    assert "per unit" in lp and "MM units" in lp


def test_facts_member_rows_carry_the_member_in_the_label(okeq):
    rows = A.facts_from(okeq.statements, None, okeq.periods, {"ticker": "OKE", "currency": "USD"})
    member = [r for r in rows if "Member" in r["line_key"]]
    assert member, "the OKE fixture has dimension-member revenue rows"
    for r in member:
        assert r["label"].endswith("]") and "Member" not in r["label"], r["label"]
    sales = next(r for r in member if r["line_key"].endswith("oke_CommoditySalesMember"))
    assert sales["label"].endswith(" [CommoditySales]") and sales["label"].startswith("Total revenues")
    # The total is the row keyed by the bare tag: its label carries no member.
    total = [r for r in rows if r["line_key"] == sales["xbrl_tag"]]
    assert total and all("[" not in r["label"] for r in total)
    plain = [r for r in rows if "|" not in r["line_key"]]
    assert all("[" not in r["label"] for r in plain)


def test_quarterly_window_says_ltm_none_when_the_latest_filing_is_a_10k(okeq):
    without_ltm = [p for p in okeq.periods if p.kind != "ltm"]
    assert quarterly_window(without_ltm) == ("FY2025–FY2026 Q3; LTM: none — FY2025 is the "
                                             "latest twelve months")
    assert quarterly_window(okeq.periods) == "FY2025–FY2026 Q3"


def test_golden_path_build_flips_income_tax_uniformly():
    # oke_build.annual_only injects one companyfacts fact (IncomeTaxExpenseBenefit FY2025
    # positive) so the IncomeTax row is flipped; the Mapping row reads -INDEX( in every
    # fiscal-year column.
    b = annual_only()
    assert b.mapping["IncomeTax"]["FY2025"].sign == -1 and b.mapping["IncomeTax"]["FY2024"].sign == -1
    wb = load_workbook(BytesIO(build_workbook(**b.kwargs)))
    ws = wb["Mapping"]
    row = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "IncomeTax")
    cells = [ws.cell(row, c).value for c in range(1, ws.max_column + 1)
             if isinstance(ws.cell(row, c).value, str) and "INDEX(" in ws.cell(row, c).value]
    assert len(cells) == 2 and all("-INDEX(" in v for v in cells)
