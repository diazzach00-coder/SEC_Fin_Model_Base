import re
from datetime import date
from html import escape
from pathlib import Path

import pytest
import requests
from bs4 import BeautifulSoup

from sec_model import notes
from sec_model.edgar import ReportEntry, note_reports, parse_filing_summary
from sec_model.types import Filing

FIX = Path(__file__).parent / "fixtures"


def _read(rel: str) -> str:
    # CRLF may appear on checkout; the code under test must cope, tests normalise too.
    return (FIX / rel).read_text(encoding="utf-8")


def _filing(cik=1039684, acc="0001039684-26-000040", primary="oke-20260930.htm"):
    return Filing(cik=cik, accession=acc, form="10-Q", filing_date=date(2026, 11, 4),
                  report_date=date(2026, 9, 30), primary_doc=primary)


def _notes_entries(ticker_dir: str) -> list[ReportEntry]:
    return note_reports(parse_filing_summary(_read(f"{ticker_dir}/FilingSummary.xml")))


def _parse(ticker_dir: str, i: int, ticker="OKE"):
    entry = _notes_entries(ticker_dir)[i - 1]
    filing = _filing()
    return entry, notes.parse_note_page(
        _read(f"{ticker_dir}/NOTE_{i:02d}.htm"), ticker=ticker, filing=filing, fy=2026, q=3,
        note_no=i, title=entry.short_name, r_file_url=filing.folder_url + entry.html_file)


# ---- note_reports -----------------------------------------------------------------------
def test_note_reports_oke_filing_order_and_insider_trading_excluded():
    entries = _notes_entries("OKE_10Q")
    names = [e.short_name for e in entries]
    assert len(names) == 12
    assert names[:3] == ["SUMMARY OF SIGNIFICANT ACCOUNTING POLICIES", "ACQUISITIONS",
                         "FAIR VALUE MEASUREMENTS"]
    assert "DEBT" in names
    assert not any(n.lower().startswith("insider trading") for n in names)


def test_note_reports_filters_category_and_excluded_titles():
    def e(name, cat="Notes"):
        return ReportEntry(name, name, cat, name + ".htm")
    reports = [e("Debt"), e("Cybersecurity"), e("Pay vs Performance Disclosure"),
               e("INSIDER TRADING ARRANGEMENTS"), e("Debt (Tables)", "Tables"),
               e("Debt - Details", "Details"), e("Accounting Policies", "Policies"),
               e("Balance Sheet", "Statements"), e("Equity")]
    assert [r.short_name for r in note_reports(reports)] == ["Debt", "Equity"]


# ---- parse_note_page --------------------------------------------------------------------
@pytest.mark.parametrize("ticker_dir", ["OKE_10Q", "EPD_10Q"])
@pytest.mark.parametrize("i", [1, 2, 3])
def test_parse_note_page_titles_and_record_fields(ticker_dir, i):
    entry, rec = _parse(ticker_dir, i)
    assert rec.title == notes.display_title(entry.short_name)
    assert rec.title.lower() == entry.short_name.lower()
    assert rec.note_no == i and rec.fy == 2026 and rec.q == 3 and rec.ticker == "OKE"
    assert rec.accession == "0001039684-26-000040" and rec.form == "10-Q"
    assert rec.period_end == date(2026, 9, 30) and rec.filing_date == date(2026, 11, 4)
    assert rec.r_file_url.endswith("/" + entry.html_file)
    assert rec.chars == len(rec.text) > 500
    assert "<" not in rec.text and "\xa0" not in rec.text and "&nbsp;" not in rec.text
    assert not re.search(r"\[\d+\]", rec.text)
    assert "\n\n\n" not in rec.text
    # Double spaces only as empty table cells ("|  |").
    assert not any("  " in ln for ln in rec.text.splitlines() if not ln.startswith("| "))
    assert not any("  " in re.sub(r"\|  (?=\|)", "| ", ln) for ln in rec.text.splitlines())
    assert rec.text == rec.text.strip()
    assert not rec.truncated_in_workbook
    for block in _table_blocks(rec.text):
        assert len({ln.count("|") for ln in block}) == 1, block


def _table_blocks(text: str) -> list[list[str]]:
    """Runs of consecutive ``| … |`` lines (one flattened table each)."""
    blocks, cur = [], []
    for ln in text.splitlines() + [""]:
        if ln.startswith("| ") and ln.endswith(" |"):
            cur.append(ln)
        elif cur:
            blocks.append(cur)
            cur = []
    return blocks


def _cells(line: str) -> list[str]:
    return [c.strip() for c in line[1:-1].split("|")]


def test_parse_note_page_oke_titles():
    titles = [_parse("OKE_10Q", i)[1].title for i in (1, 2, 3)]
    assert titles == ["Summary of Significant Accounting Policies", "Acquisitions",
                      "Fair Value Measurements"]


def test_parse_note_page_oke_fair_value_note_text_and_tables():
    _, rec = _parse("OKE_10Q", 3)
    # None of OKE's first three notes is Debt; the fair value note discusses the senior notes.
    assert re.search(r"revolving|senior notes", rec.text, re.I)
    assert "fair value" in rec.text.lower()
    rows = [ln for ln in rec.text.splitlines() if ln.startswith("| ")]
    assert rows and all(ln.endswith(" |") for ln in rows)
    # A flattened table row: label, then $-merged values.
    assert any(re.match(r"\| Commodity contracts \| \$59 \| \$190 \|", ln) for ln in rows)


def test_parse_note_page_epd_table_row():
    _, rec = _parse("EPD_10Q", 3, ticker="EPD")
    assert rec.title == "Inventories"
    assert "| NGLs | $3,706 | $2,923 |" in rec.text.splitlines()
    # "September 30,<br>2026</br>": html.parser nests the year inside the br element. The
    # header keeps an empty label cell, so the dates sit over their value columns.
    assert "|  | September 30, 2026 | December 31, 2025 |" in rec.text.splitlines()
    # Two-level header: each period spans two value columns, padded with an empty cell.
    lines = rec.text.splitlines()
    assert "|  | For the Three Months Ended September 30, |  | " \
           "For the Nine Months Ended September 30, |  |" in lines
    assert "|  | 2026 | 2025 | 2026 | 2025 |" in lines
    assert "| Cost of sales (1) | $13,993 | $8,590 | $38,831 | $28,494 |" in lines


def test_parse_note_page_title_from_page_when_not_given():
    filing = _filing()
    rec = notes.parse_note_page(_read("OKE_10Q/NOTE_02.htm"), ticker="OKE", filing=filing,
                                fy=2026, q=3, note_no=2, r_file_url="u")
    assert rec.title == "Acquisitions"


@pytest.mark.parametrize("ticker_dir,short_name,title", [
    ("OKE_10Q", "DEBT", "Debt"),
    ("EPD_10Q", "Debt Obligations", "Debt Obligations"),
])
def test_parse_debt_note_fixture(ticker_dir, short_name, title):
    entries = _notes_entries(ticker_dir)
    entry = next(e for e in entries if re.search(r"debt|borrowings|credit", e.short_name, re.I))
    assert entry.short_name == short_name
    filing = _filing()
    rec = notes.parse_note_page(_read(f"{ticker_dir}/NOTE_DEBT.htm"), ticker=ticker_dir[:3],
                                filing=filing, fy=2026, q=3,
                                note_no=entries.index(entry) + 1, title=entry.short_name,
                                r_file_url=filing.folder_url + entry.html_file)
    assert rec.title == title and "Debt" in rec.title
    assert re.search(r"revolv|senior notes|credit", rec.text, re.I)
    rows = [ln for ln in rec.text.splitlines() if ln.startswith("| ") and ln.endswith(" |")]
    assert any(re.search(r"\| \$?[\d,]+ \|$", ln) for ln in rows)   # a row ending in a value
    assert "<" not in rec.text and "\xa0" not in rec.text and "\n\n\n" not in rec.text
    # Every row of a flattened table has the same number of cells; the first table's header
    # row is as wide as its data rows.
    blocks = _table_blocks(rec.text)
    assert blocks
    for block in blocks:
        assert len({len(_cells(ln)) for ln in block}) == 1, block
    first = blocks[0]
    header, data = first[0], [ln for ln in first if re.search(r"\d", _cells(ln)[-1])]
    assert data and _cells(header)[0] == "" and len(_cells(header)) == len(_cells(data[0]))


def test_parse_debt_note_rows():
    oke = notes.parse_note_page(_read("OKE_10Q/NOTE_DEBT.htm"), ticker="OKE", filing=_filing(),
                                fy=2026, q=3, note_no=5, title="DEBT", r_file_url="u")
    assert "| $500 at 4.0% due July 2027 | $500 |" in oke.text.splitlines()
    assert "| Current maturities of long-term debt | $1,500 |" in oke.text.splitlines()
    # The units line keeps its empty label cell instead of shifting under the labels.
    assert "|  | (Millions of dollars) |" in oke.text.splitlines()
    assert "| Cash tender offers accepted (a): |  |" in oke.text.splitlines()
    epd = notes.parse_note_page(_read("EPD_10Q/NOTE_DEBT.htm"), ticker="EPD", filing=_filing(),
                                fy=2026, q=3, note_no=7, title="Debt Obligations",
                                r_file_url="u")
    lines = epd.text.splitlines()
    assert "| Senior Notes HHH, 4.60% fixed-rate, due January 2027 | 1,000 | 1,000 |" in lines
    assert "|  | September 30, 2026 | December 31, 2025 |" in lines
    assert "| EPO senior debt obligations: |  |  |" in lines
    # Maturity table: a header spanning the payment columns lands on the first of them.
    assert "|  | Total | Remainder of 2026 | 2027 | 2028 | 2029 | 2030 | Thereafter |" in lines
    assert "| Total | $33,742 | $660 | $1,575 | $1,800 | $1,250 | $1,250 | $27,207 |" in lines


def test_table_flattening_aligns_columns():
    html = ("<table>"
            "<tr><td colspan='3'></td><td colspan='3'>2026</td><td colspan='3'>2025</td></tr>"
            "<tr><td colspan='3'>Revenue</td><td>$</td><td>10</td><td></td>"
            "<td>$</td><td>(4</td><td>)</td></tr>"
            "<tr><td colspan='3'>Other</td><td></td><td></td><td></td>"
            "<td></td><td>7</td><td></td></tr>"
            "<tr><td colspan='9'>&#160;</td></tr>"
            "<tr><td colspan='9'>(a) A footnote line.</td></tr>"
            "</table>")
    text = notes._tidy(notes._flatten(BeautifulSoup(html, "html.parser")))
    assert text.splitlines() == ["|  | 2026 | 2025 |",
                                 "| Revenue | $10 | $(4) |",
                                 "| Other |  | 7 |",
                                 "| (a) A footnote line. |  |  |"]


def test_fetch_fixtures_debt_note_pattern():
    import importlib.util
    spec = importlib.util.spec_from_file_location(
        "fetch_fixtures", Path(__file__).parent.parent / "scripts" / "fetch_fixtures.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    for ticker_dir, want in (("OKE_10Q", "R15.htm"), ("EPD_10Q", "R14.htm")):
        first = next(e for e in _notes_entries(ticker_dir) if mod.DEBT_NOTE.search(e.short_name))
        assert first.html_file == want


def test_display_title():
    assert notes.display_title("DEBT") == "Debt"
    assert notes.display_title("EARNINGS PER SHARE") == "Earnings per Share"
    assert notes.display_title("RISK-MANAGEMENT AND HEDGING ACTIVITIES USING DERIVATIVES") == \
        "Risk-Management and Hedging Activities Using Derivatives"
    assert notes.display_title("EPS AND VIE DISCLOSURES") == "EPS and VIE Disclosures"
    assert notes.display_title("Debt Obligations") == "Debt Obligations"   # mixed case as filed
    assert notes.display_title("Earnings Per Unit (EPS)") == "Earnings Per Unit (EPS)"


# ---- html_to_text -----------------------------------------------------------------------
def test_html_to_text_on_note_page():
    text = notes.html_to_text(_read("OKE_10Q/NOTE_01.htm"))
    assert "SUMMARY OF SIGNIFICANT ACCOUNTING POLICIES" in text
    assert "Goodwill Impairment Review" in text
    assert "<" not in text and "\xa0" not in text and "  " not in text and "\n\n\n" not in text
    assert text.endswith("\n") and not text.endswith("\n\n")


def test_html_to_text_round_trip_of_primary_text():
    # PRIMARY.txt was produced by this flattening; wrapping its lines back into blocks and
    # flattening again reproduces it exactly.
    text = _read("OKE_10Q/PRIMARY.txt").replace("\r\n", "\n")
    head = text[:text.index("\n", 20000) + 1]
    html = ("<html><body><div style='display:none'><ix:header>hidden</ix:header></div>"
            "<script>var x = 1;</script>"
            + "".join(f"<div>{escape(ln)}</div>" if ln else "<div> </div>"
                      for ln in head.splitlines())
            + "</body></html>")
    assert notes.html_to_text(html) == head
    assert notes.html_to_text(html.encode("utf-8")) == head


def test_html_to_text_keeps_inline_elements_on_one_line():
    # TRGP's 10-K renders "Item 1A. Risk Factors" as two adjacent <span>s inside one <p>;
    # inline elements never break the line, block elements do, table cells get a space.
    html = ("<html><body><p><span>Item 1A. Ris</span><span>k Factors</span></p>"
            "<div>Our <b>business</b> is <a href='#'>risky</a>.</div>"
            "<table><tr><td>Revenue</td><td>100</td></tr><tr><td>Cost</td><td>90</td></tr></table>"
            "<p>PART I &#8211; FINANCI<span>AL INFORMATION</span></p></body></html>")
    assert notes.html_to_text(html) == ("Item 1A. Risk Factors\nOur business is risky.\n"
                                        "Revenue 100\nCost 90\nPART I \u2013 FINANCIAL INFORMATION\n")


def test_fetch_fixtures_script_shares_html_to_text():
    import importlib.util
    spec = importlib.util.spec_from_file_location(
        "fetch_fixtures", Path(__file__).parent.parent / "scripts" / "fetch_fixtures.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    assert mod.html_to_text is notes.html_to_text
    raw = ("<html><body>" + "".join(f"<p>line {i} " + "x" * 50 + "</p>" for i in range(100))
           + "</body></html>").encode("utf-8")
    capped = mod.primary_text(raw, limit=1000)
    assert len(capped.encode("utf-8")) <= 1000 and capped.endswith("\n")
    assert notes.html_to_text(raw).startswith(capped)


# ---- chunk ------------------------------------------------------------------------------
def _synthetic(n_chars: int) -> str:
    words = ["alpha", "beta", "gamma", "delta", "epsilon", "senior", "notes", "revolving",
             "| a | b |", "1,234"]
    out, i, size = [], 0, 0
    while size < n_chars:
        para = " ".join(words[(i + k) % len(words)] for k in range(40 + i % 300))
        if i % 7 == 0:
            para = para.replace(" gamma ", "\n", 3)       # some single line breaks
        out.append(para)
        size += len(para) + 2
        i += 1
    return "\n\n".join(out)


@pytest.mark.parametrize("limit", [32000, 5000, 777])
def test_chunk_round_trip_100k(limit):
    text = _synthetic(100_000)
    assert len(text) >= 100_000
    parts = notes.chunk(text, limit=limit)
    assert "".join(parts) == text
    assert len(parts) >= len(text) // limit
    assert all(0 < len(p) <= limit for p in parts)
    pos = 0
    for p in parts[:-1]:
        pos += len(p)
        assert not (text[pos - 1].isalnum() and text[pos].isalnum()), "split mid-word"
        assert text[pos - 1] in " \n"


def test_chunk_prefers_paragraph_boundaries():
    paras = ["word " * 1000 + "end"] * 10       # 5,003-char paragraphs
    text = "\n\n".join(paras)
    parts = notes.chunk(text, limit=12000)
    assert "".join(parts) == text
    assert all(p.endswith("\n\n") for p in parts[:-1])


def test_chunk_short_and_empty_and_overlong_word():
    assert notes.chunk("short text") == ["short text"]
    assert notes.chunk("") == [""]
    word = "x" * 25
    parts = notes.chunk("a " + word + " b", limit=10)
    assert "".join(parts) == "a " + word + " b" and all(len(p) <= 10 for p in parts)


# ---- extract_mdna -----------------------------------------------------------------------
def test_extract_mdna_oke_10q():
    sections = notes.extract_mdna(_read("OKE_10Q/PRIMARY.txt"), "10-Q")
    mdna = sections["MD&A"]
    assert len(mdna) > 2000
    assert re.match(r"ITEM 2\.\s*\nMANAGEMENT", mdna)
    m = re.search(r"The following discussion and analysis", mdna)
    assert m and m.start() < 200
    assert "Liquidity" in mdna or "LIQUIDITY" in mdna
    assert not re.search(r"(?im)^\s*item\s+3\.", mdna)            # stops at Item 3
    # OKE's Part II Item 1A is a short "no material changes" statement (< 2,000 chars,
    # >= the 200-char floor for risk factors): kept, not the TOC entry.
    risk = sections["Risk factors"]
    assert re.match(r"ITEM 1A\.\s*\nRISK FACTORS\n", risk)
    assert 200 <= len(risk) < 2000 and "no material changes" in risk
    assert not re.search(r"(?im)^\s*item\s+2\.", risk)


def test_extract_mdna_epd_10q_picks_mdna_not_part_ii_item_2():
    text = _read("EPD_10Q/PRIMARY.txt")
    sections = notes.extract_mdna(text, "10-Q")
    mdna = sections["MD&A"]
    assert re.match(r"ITEM 2\. MANAGEMENT", mdna)
    assert len(mdna) > 50_000
    assert "UNREGISTERED SALES" not in mdna
    risk = sections["Risk factors"]
    assert re.match(r"ITEM 1A\. RISK FACTORS", risk) and "UNREGISTERED" not in risk
    # Sanity: the Part II Item 2 exists and is itself longer than 2,000 chars (the trap).
    assert re.search(r"(?m)^ITEM 2\. UNREGISTERED SALES", text)


def test_extract_mdna_crlf_input_same_result():
    text = _read("OKE_10Q/PRIMARY.txt").replace("\r\n", "\n")
    assert notes.extract_mdna(text.replace("\n", "\r\n"), "10-Q") == notes.extract_mdna(text, "10-Q")


def test_extract_mdna_toc_only_document_returns_empty():
    toc = ("TABLE OF CONTENTS\nPart I.\nItem 1.\nFinancial Statements\n3\nItem 2.\n"
           "Management's Discussion and Analysis of Financial Condition\n27\nItem 3.\n"
           "Quantitative and Qualitative Disclosures About Market Risk\n44\nPart II.\n"
           "Item 1A.\nRisk Factors\n45\nItem 2.\nUnregistered Sales\n45\n")
    assert notes.extract_mdna(toc, "10-Q") == {}
    assert notes.extract_mdna("", "10-K") == {}


def test_extract_mdna_cross_reference_to_a_lower_item_does_not_end_the_section():
    # ENB's 10-Q MD&A body refers to "Part I, Item 1. Financial Statements" with the
    # reference starting a line: a lower-numbered Item is not the end of Item 2. The
    # section ends at the next higher Item or the next PART.
    body = "Results of operations improved. " * 100       # ~3,200 chars
    text = ("Item 2.\nManagement's Discussion and Analysis\n35\nItem 3.\nQuantitative\n50\n"
            "PART I - FINANCIAL INFORMATION\nITEM 1. FINANCIAL STATEMENTS\nnumbers\n"
            "ITEM 2. MANAGEMENT'S DISCUSSION AND ANALYSIS OF FINANCIAL CONDITION\n"
            "INTRODUCTION\nRead with the interim financial statements in Part I,\n"
            "Item 1. Financial Statements\nof this quarterly report.\n"
            f"{body}\nSee Item 7A of our annual report.\n{body}\n"
            "ITEM 3. QUANTITATIVE AND QUALITATIVE DISCLOSURES ABOUT MARKET RISK\nShort.\n"
            "PART II - OTHER INFORMATION\nItem 2\n.\nManagement's Discussion and Analysis -"
            " Legal Update\nfor developments.\n")
    sections = notes.extract_mdna(text, "10-Q")
    assert sections["MD&A"].startswith("ITEM 2. MANAGEMENT'S DISCUSSION")
    assert "Item 1. Financial Statements\nof this quarterly report." in sections["MD&A"]
    assert sections["MD&A"].count("Results of operations improved.") == 200
    assert "QUANTITATIVE AND QUALITATIVE" not in sections["MD&A"]
    assert "Legal Update" not in sections["MD&A"]
    # A 10-K: a cross-reference to Item 1 inside Item 7 is ignored too; Item 7A ends it.
    text_k = ("PART II\nITEM 7. MANAGEMENT'S DISCUSSION AND ANALYSIS\nSee\nItem 1. Business\n"
              f"for an overview.\n{body}\nITEM 7A. QUANTITATIVE DISCLOSURES\n{body}\n")
    k = notes.extract_mdna(text_k, "10-K")["MD&A"]
    assert k.count("Results of operations improved.") == 100 and "7A" not in k


def test_extract_mdna_heading_split_across_inline_spans():
    body = "Our business is risky. " * 100
    html = ("<html><body><p>Item 1A. Risk Factors</p><p>27</p>"
            "<p><span>Item 1A. Ris</span><span>k Factors</span></p>"
            f"<p>{body}</p><p><span>Item 1B. Unres</span><span>olved Staff Comments</span></p>"
            "<p>None.</p></body></html>")
    sections = notes.extract_mdna(html, "10-K")
    assert sections["Risk factors"].startswith("Item 1A. Risk Factors\nOur business is risky.")
    assert "Unresolved" not in sections["Risk factors"]


def test_extract_mdna_10k_items_7_and_1a_from_html():
    body = "Lorem ipsum dolor sit amet. " * 120          # ~3,360 chars
    html = ("<html><body>"
            "<p>Item 1A.</p><p>Risk Factors</p><p>12</p><p>Item 7.</p>"
            "<p>Management's Discussion and Analysis</p><p>40</p>"
            "<p>PART I</p><p>ITEM 1A. RISK FACTORS</p>"
            f"<p>Our business is risky. {body}</p>"
            "<p>ITEM 2. PROPERTIES</p>" f"<p>{body}</p>"
            "<p>PART II</p><p>ITEM 7.</p><p>MANAGEMENT'S DISCUSSION AND ANALYSIS</p>"
            f"<p>Overview of results. {body}</p>"
            "<p>ITEM 7A. QUANTITATIVE AND QUALITATIVE DISCLOSURES</p><p>Short.</p>"
            "</body></html>")
    sections = notes.extract_mdna(html, "10-K")
    assert set(sections) == {"MD&A", "Risk factors"}
    assert sections["Risk factors"].startswith("ITEM 1A. RISK FACTORS\nOur business is risky.")
    assert "PROPERTIES" not in sections["Risk factors"]
    assert sections["MD&A"].startswith("ITEM 7.\nMANAGEMENT'S DISCUSSION AND ANALYSIS\nOverview")
    assert "QUANTITATIVE" not in sections["MD&A"]


# ---- collect ----------------------------------------------------------------------------
class FakeClient:
    def __init__(self, pages: dict):
        self.pages, self.calls = pages, []

    def get_text(self, url: str) -> str:
        self.calls.append(url)
        if url not in self.pages:
            resp = requests.Response()
            resp.status_code = 404
            raise requests.HTTPError("404 Not Found", response=resp)
        return self.pages[url]


def test_collect_oke_notes_mdna_and_warnings():
    filing = _filing()
    reports = parse_filing_summary(_read("OKE_10Q/FilingSummary.xml"))
    entries = note_reports(reports)
    pages = {filing.folder_url + e.html_file: _read(f"OKE_10Q/NOTE_{i:02d}.htm")
             for i, e in enumerate(entries[:3], 1)}
    debt = next(e for e in entries if e.short_name == "DEBT")
    pages[filing.folder_url + debt.html_file] = _read("OKE_10Q/NOTE_DEBT.htm")
    primary_html = ("<html><body>" + "".join(f"<div>{escape(ln)}</div>" for ln in
                    _read("OKE_10Q/PRIMARY.txt").splitlines()) + "</body></html>")
    pages[filing.folder_url + filing.primary_doc] = primary_html
    client, msgs = FakeClient(pages), []
    records, warnings = notes.collect(client, filing, reports, ticker="OKE", fy=2026, q=3,
                                      progress=msgs.append)
    assert [r.note_no for r in records] == [1, 2, 3, 5, 0, 0]   # DEBT is the 5th note
    assert [r.title for r in records] == ["Summary of Significant Accounting Policies",
                                         "Acquisitions", "Fair Value Measurements", "Debt",
                                         "MD&A", "Risk factors"]
    assert re.search(r"revolv|senior notes|credit", records[3].text, re.I)
    mdna, risk = records[-2], records[-1]
    assert mdna.r_file_url == filing.folder_url + filing.primary_doc and mdna.chars > 2000
    assert risk.r_file_url == mdna.r_file_url and 200 <= risk.chars < 2000
    # Eight notes 404 here: one warning each, the build goes on.
    assert len([w for w in warnings if "not fetched" in w]) == 8
    assert "note 4 'RISK-MANAGEMENT AND HEDGING ACTIVITIES USING DERIVATIVES' not fetched" in \
        " ".join(warnings)
    assert all(w.startswith("FY2026 Q3 10-Q: ") for w in warnings)
    assert not any("MD&A" in w for w in warnings)
    assert msgs


def test_collect_without_mdna_and_with_missing_primary():
    filing = _filing()
    reports = parse_filing_summary(_read("OKE_10Q/FilingSummary.xml"))
    client = FakeClient({})
    records, warnings = notes.collect(client, filing, reports, ticker="OKE", fy=2026, q=3,
                                      include_mdna=False)
    assert records == [] and filing.folder_url + filing.primary_doc not in client.calls
    client = FakeClient({filing.folder_url + filing.primary_doc: "<html>Item 2.</html>"})
    records, warnings = notes.collect(client, filing, [], ticker="OKE", fy=2026, q=3)
    assert records == []
    assert warnings == ["FY2026 Q3 10-Q: MD&A not found in primary document"]


MALFORMED = [
    "",
    "<DOCUMENT><TEXT><html><table class='report'><tr><td class='text'><table><tr>"
    "<td colspan='x'>$</td><td colspan='-3'>(5</td><td>)</td>",            # truncated, bad spans
    "<table class=report><tr><th class=tl></th></tr><tr><td class=text><p>Unclosed <b>bold"
    "<table><tr></tr><tr><td></td></tr></table>",
    "\x00\x01 not html at all <<<>>> </td></tr></table>",
]


@pytest.mark.parametrize("page", MALFORMED)
def test_parse_note_page_malformed_html_does_not_raise(page):
    rec = notes.parse_note_page(page, ticker="OKE", filing=_filing(), fy=2026, q=3, note_no=1,
                                title="DEBT", r_file_url="u")
    assert rec.title == "Debt" and rec.chars == len(rec.text)


def test_collect_turns_a_parse_failure_into_a_warning(monkeypatch):
    filing = _filing()
    reports = [ReportEntry("DEBT", "DEBT", "Notes", "R1.htm"),
               ReportEntry("EQUITY", "EQUITY", "Notes", "R2.htm"),
               ReportEntry("SEGMENTS", "SEGMENTS", "Notes", "R3.htm")]
    pages = {filing.folder_url + "R1.htm": _read("OKE_10Q/NOTE_DEBT.htm"),
             filing.folder_url + "R2.htm": "<html><table class='report'><tr><td class='text'>"
                                           "<div>BOOM</div>",                 # malformed
             filing.folder_url + "R3.htm": MALFORMED[1]}
    real = notes.parse_note_page

    def flaky(html, **kw):
        if "BOOM" in html:
            raise ValueError("cannot parse this page")
        return real(html, **kw)

    monkeypatch.setattr(notes, "parse_note_page", flaky)
    records, warnings = notes.collect(FakeClient(pages), filing, reports, ticker="OKE",
                                      fy=2026, q=3, include_mdna=False)
    assert [(r.note_no, r.title) for r in records] == [(1, "Debt"), (3, "Segments")]
    assert warnings == ["FY2026 Q3 10-Q: note 2 'EQUITY' not parsed "
                        "(ValueError: cannot parse this page)"]


def test_html_to_text_survives_very_deep_nesting():
    depth = 1500
    html = "<html><body>" + "<div>" * depth + "deep text" + "</div>" * depth + "<p>after</p></body></html>"
    assert notes.html_to_text(html) == "deep text\nafter\n"
