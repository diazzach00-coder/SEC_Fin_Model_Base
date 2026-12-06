"""Download real SEC filings as test fixtures.

Usage: python scripts/fetch_fixtures.py OKE EPD ET --ua "Name email@x.com" [--quarterly]

For each ticker: newest plain 10-K (10-K/A only if no 10-K), saved to
tests/fixtures/<TICKER>/ as FilingSummary.xml, IS.htm, BS.htm, CF.htm.

With --quarterly, the newest plain 10-Q instead, saved to tests/fixtures/<TICKER>_10Q/:
FilingSummary.xml, IS.htm, BS.htm, CF.htm, the first three "Notes" R-pages as
NOTE_01.htm..NOTE_03.htm, the first note whose ShortName matches debt|borrowings|credit as
NOTE_DEBT.htm, and the primary document's full plain text (inline-XBRL header
stripped, whitespace collapsed, capped at 800 KB) as PRIMARY.txt.
"""
import argparse
import html as htmllib
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from sec_model.edgar import (list_annual_filings, list_filings, locate_statements,  # noqa: E402
                             note_reports, parse_filing_summary, resolve_ticker)
from sec_model.http import SecClient  # noqa: E402
from sec_model.notes import html_to_text  # noqa: E402

FIXTURES = ROOT / "tests" / "fixtures"
PRIMARY_TEXT_BYTES = 800 * 1024
N_NOTES = 3
DEBT_NOTE = re.compile(r"debt|borrowings|credit", re.I)


def table_title(page: str) -> str:
    """Text of the first header cell of the first table (the '... - USD ($) $ in Millions' line)."""
    m = re.search(r"<th[^>]*>(.*?)</th>", page, re.S | re.I)
    if not m:
        m = re.search(r"<t[dh][^>]*>(.*?)</t[dh]>", page, re.S | re.I)
    if not m:
        return "(no table header found)"
    return " ".join(htmllib.unescape(re.sub(r"<[^>]+>", " ", m.group(1))).split())


def newest_10k(filings):
    plain = [f for f in filings if f.form == "10-K"]
    return (plain or filings)[-1]  # list_annual_filings sorts oldest -> newest


def primary_text(raw: bytes, limit: int = PRIMARY_TEXT_BYTES) -> str:
    """``notes.html_to_text`` of the primary document, cut at the last line break within
    ``limit`` UTF-8 bytes."""
    text = html_to_text(raw)
    data = text.encode("utf-8")
    if len(data) > limit:
        head = data[:limit].decode("utf-8", errors="ignore")
        text = head[:head.rfind("\n") + 1]
    return text


def save_statements(client, filing, out: Path) -> str:
    """FilingSummary.xml plus IS/BS/CF R-pages into ``out``; returns the summary XML."""
    located = locate_statements(client, filing)
    out.mkdir(parents=True, exist_ok=True)
    xml = client.get_bytes(filing.folder_url + "FilingSummary.xml")
    (out / "FilingSummary.xml").write_bytes(xml)
    for stype, rep in located.items():
        if rep is None:
            print(f"   {stype}: NOT FOUND")
            continue
        page = client.get_text(filing.folder_url + rep.html_file)
        (out / f"{stype}.htm").write_text(page, encoding="utf-8")
        print(f"   {stype}: {rep.html_file} [{rep.short_name}] -> {table_title(page)}")
    return xml.decode("utf-8", errors="replace")


def fetch_one(client, ticker: str) -> None:
    cik, name = resolve_ticker(client, ticker)
    filing = newest_10k(list_annual_filings(client, cik))
    print(f"== {ticker}: {name} (CIK {cik}) {filing.form} FYE {filing.report_date} acc {filing.accession}")
    save_statements(client, filing, FIXTURES / ticker.upper())


def fetch_quarterly(client, ticker: str) -> None:
    cik, name = resolve_ticker(client, ticker)
    filings = list_filings(client, cik, forms=("10-Q",))
    if not filings:
        raise RuntimeError("no plain 10-Q filed")
    filing = filings[-1]  # list_filings sorts oldest -> newest
    print(f"== {ticker}: {name} (CIK {cik}) {filing.form} period {filing.report_date} "
          f"acc {filing.accession}")
    out = FIXTURES / f"{ticker.upper()}_10Q"
    xml = save_statements(client, filing, out)
    all_notes = note_reports(parse_filing_summary(xml))
    notes = all_notes[:N_NOTES]
    for i, rep in enumerate(notes, 1):
        page = client.get_text(filing.folder_url + rep.html_file)
        (out / f"NOTE_{i:02d}.htm").write_text(page, encoding="utf-8")
        print(f"   NOTE_{i:02d}: {rep.html_file} [{rep.short_name}]")
    debt = next((r for r in all_notes if DEBT_NOTE.search(r.short_name)), None)
    if debt is None:
        print("   NOTE_DEBT: no note ShortName matches debt|borrowings|credit")
    else:
        page = client.get_text(filing.folder_url + debt.html_file)
        (out / "NOTE_DEBT.htm").write_text(page, encoding="utf-8")
        print(f"   NOTE_DEBT: {debt.html_file} [{debt.short_name}]")
    primary = primary_text(client.get_bytes(filing.folder_url + filing.primary_doc))
    (out / "PRIMARY.txt").write_text(primary, encoding="utf-8", newline="\n")
    print(f"   PRIMARY: {filing.primary_doc} -> PRIMARY.txt "
          f"({len(primary.encode('utf-8'))} bytes of plain text)")
    print(f"   README: {ticker.upper()}_10Q - {filing.form} acc {filing.accession}, "
          f"period end {filing.report_date}")


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("tickers", nargs="+")
    ap.add_argument("--ua", required=True, help='SEC User-Agent, e.g. "Name email@x.com"')
    ap.add_argument("--quarterly", action="store_true",
                    help="save the newest 10-Q (statements, notes, primary doc) instead of the 10-K")
    args = ap.parse_args()
    client = SecClient(args.ua)
    for t in args.tickers:
        try:
            (fetch_quarterly if args.quarterly else fetch_one)(client, t)
        except Exception as exc:  # keep going; report which ticker failed
            print(f"== {t}: FAILED {type(exc).__name__}: {exc}")


if __name__ == "__main__":
    main()
