"""Download real SEC filings as test fixtures.

Usage: python scripts/fetch_fixtures.py OKE EPD ET --ua "Name email@x.com" [--quarterly]

For each ticker: newest plain 10-K (10-K/A only if no 10-K), saved to
tests/fixtures/<TICKER>/ as FilingSummary.xml, IS.htm, BS.htm, CF.htm.

With --quarterly, the newest plain 10-Q instead, saved to tests/fixtures/<TICKER>_10Q/:
FilingSummary.xml, IS.htm, BS.htm, CF.htm, the first three "Notes" R-pages as
NOTE_01.htm..NOTE_03.htm, and the primary document's first 300 KB (cut at a </p> or
</div> boundary) as PRIMARY.htm.
"""
import argparse
import html as htmllib
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from sec_model.edgar import (list_annual_filings, list_filings, locate_statements,  # noqa: E402
                             parse_filing_summary, resolve_ticker)
from sec_model.http import SecClient  # noqa: E402

FIXTURES = ROOT / "tests" / "fixtures"
PRIMARY_BYTES = 300 * 1024
N_NOTES = 3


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


def trim_html(raw: bytes, limit: int = PRIMARY_BYTES) -> str:
    """The first ``limit`` bytes of an HTML document, cut after the last </p> or </div>
    (after the last ">" when the head is all inline-XBRL header and has neither)."""
    text = raw[:limit].decode("utf-8", errors="ignore")
    low = text.lower()
    cut = max((low.rfind(tag) + len(tag) for tag in ("</p>", "</div>") if tag in low),
              default=low.rfind(">") + 1)
    return text[:cut] if cut > 0 else text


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
    notes = [r for r in parse_filing_summary(xml) if r.category == "Notes"][:N_NOTES]
    for i, rep in enumerate(notes, 1):
        page = client.get_text(filing.folder_url + rep.html_file)
        (out / f"NOTE_{i:02d}.htm").write_text(page, encoding="utf-8")
        print(f"   NOTE_{i:02d}: {rep.html_file} [{rep.short_name}]")
    primary = trim_html(client.get_bytes(filing.folder_url + filing.primary_doc))
    (out / "PRIMARY.htm").write_text(primary, encoding="utf-8")
    print(f"   PRIMARY: {filing.primary_doc} ({len(primary.encode('utf-8'))} bytes kept)")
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
