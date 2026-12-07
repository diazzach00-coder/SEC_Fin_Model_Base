"""The regression script's quarterly assertions, exercised offline on the OKE fixture build
(``scripts/regress.py --quarters N``)."""
import sys
from pathlib import Path

import pytest

from sec_model.pipeline import build
from test_pipeline import ACCESSION, ACCESSION_10Q, FakeClient

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "scripts"))
import regress  # noqa: E402


@pytest.fixture(scope="module")
def okeq():
    return build("OKE", "test admin@example.com", client=FakeClient(quarterly=True),
                 progress=lambda m: None, q_years=3)


@pytest.fixture(scope="module")
def xlsx_path(okeq, tmp_path_factory) -> Path:
    p = tmp_path_factory.mktemp("regress") / "OKE.xlsx"
    p.write_bytes(okeq.xlsx)
    return p


def test_quarterly_failures_on_the_fixture_build(okeq, xlsx_path):
    failures, notes = regress.quarterly_failures(okeq, xlsx_path)
    # Two assertions fail on the fixture, both by construction: the FY2025 Q3 10-Q's folder
    # serves nothing (its 9M IS/CF come from the FY2026 10-Q's comparatives, its balance
    # sheet from nowhere) and no 10-K note page is served.
    assert failures == ["ytd period FY2025 9M has no BS values",
                        f"10-K {ACCESSION} has 0 notes (< 5)"]
    assert any("LTM FY2026 Q3" in n for n in notes)


def test_quarterly_failures_catch_missing_periods_and_empty_sheets(okeq, xlsx_path):
    from dataclasses import replace
    # Drop the LTM and Q4* periods: both are asserted when the data allows them.
    r = replace(okeq, periods=[p for p in okeq.periods if p.kind not in ("ltm", "derived_q")])
    failures, _ = regress.quarterly_failures(r, xlsx_path)
    assert any("no derived Q4*" in f and "FY2025" in f for f in failures)
    assert any(f.startswith("no LTM period") for f in failures)
    # A 10-Q with two notes and a ytd period without cash-flow values.
    rows = [dict(f, notes_count=2) if f["accession"] == ACCESSION_10Q else f
            for f in okeq.filings_rows]
    cf = okeq.statements["CF"]
    cf_blank = replace(cf, rows=[replace(row, values={k: (None if k == "FY2026 9M" else v)
                                                       for k, v in row.values.items()})
                                 for row in cf.rows])
    r = replace(okeq, filings_rows=rows, statements={**okeq.statements, "CF": cf_blank})
    failures, _ = regress.quarterly_failures(r, xlsx_path)
    assert f"10-Q {ACCESSION_10Q} has 2 notes (< 3)" in failures
    assert any(f.startswith("ytd period FY2026 9M has no CF values") for f in failures)


def test_sheet_row_counts_and_an_empty_sheet(xlsx_path, tmp_path):
    counts = regress.sheet_row_counts(xlsx_path, ["Facts", "Notes", "Filings"])
    assert counts["Facts"] > 100 and counts["Notes"] >= 6 and counts["Filings"] == 2
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.title = "Facts"
    wb.active.append(["ticker"])
    wb.create_sheet("Notes").append(["ticker"])
    p = tmp_path / "empty.xlsx"
    wb.save(p)
    assert regress.sheet_row_counts(p, ["Facts", "Notes"]) == {"Facts": 0, "Notes": 0}


def test_deleveraging_join_finds_the_debt_note_for_the_quarter_of_the_drop(okeq):
    # Total debt (BS lines matching debt|borrowing|commercial paper|notes payable, one
    # value per period end): 32,077 (2024-12-31) -> 32,816 (2025-12-31) -> 28,520
    # (2026-09-30). The drop is FY2026 Q3; the 10-Q's Debt note is the join target.
    hit = regress.deleveraging_join(okeq.facts_rows, okeq.notes)
    assert hit is not None
    assert (hit.fy, hit.q) == (2026, 3)
    assert hit.change == pytest.approx(28520.0 - 32816.0)
    assert hit.totals == {"2024-12-31": 32077.0, "2025-12-31": 32816.0, "2026-09-30": 28520.0}
    assert [n.title for n in hit.notes] == ["Debt"]
    assert all(n.text.strip() for n in hit.notes)
    # Without the Debt note the join has nothing: the regression reports that for OKE.
    miss = regress.deleveraging_join(okeq.facts_rows, [n for n in okeq.notes if n.title != "Debt"])
    assert miss is not None and miss.notes == []


def test_deleveraging_join_without_a_decrease_or_without_debt_lines(okeq):
    from datetime import date
    assert regress.deleveraging_join([], okeq.notes) is None
    no_debt = [f for f in okeq.facts_rows if not regress.DEBT_LINE_RE.search(f["label"])]
    assert regress.deleveraging_join(no_debt, okeq.notes) is None
    base = next(f for f in okeq.facts_rows if f["statement"] == "BS"
                and regress.DEBT_LINE_RE.search(f["label"]))
    rising = [dict(base, period_end=date(2024 + i, 12, 31), period_label=f"FY{2024 + i}",
                   fiscal_year=2024 + i, fiscal_quarter=None, value=100.0 * (i + 1))
              for i in range(3)]
    assert regress.deleveraging_join(rising, okeq.notes) is None     # debt only rose


def test_main_quarters_flag_defaults_to_zero(monkeypatch, tmp_path):
    seen = {}

    def fake_run_one(ticker, ua, years, out_dir, min_years, verbose, cik=None, excel=False,
                     quarters=0):
        seen["quarters"] = quarters
        return regress.Row(ticker, failures=["x"], note="boom")

    monkeypatch.setattr(regress, "run_one", fake_run_one)
    assert regress.main(["OKE", "--ua", "a b@c.d", "--out", str(tmp_path)]) == 1
    assert seen["quarters"] == 0
    regress.main(["OKE", "--ua", "a b@c.d", "--out", str(tmp_path), "--quarters", "3"])
    assert seen["quarters"] == 3


def test_debt_note_regex_includes_subsequent_events_per_spec():
    assert all(regress.DEBT_NOTE_RE.search(t) for t in ("Debt", "Credit Facilities",
                                                        "Liquidity", "Subsequent Events"))
    assert not regress.DEBT_NOTE_RE.search("Segments")


def test_deleveraging_join_uses_a_total_debt_line_alone_when_present(okeq):
    from datetime import date
    base = next(f for f in okeq.facts_rows if f["statement"] == "BS"
                and regress.DEBT_LINE_RE.search(f["label"]))

    def row(end, fy, q, key, label, value):
        return dict(base, period_end=date.fromisoformat(end), period_label=f"FY{fy}", fiscal_year=fy,
                    fiscal_quarter=q, line_key=key, label=label, value=value, source="reported")
    facts = [row("2024-12-31", 2024, None, "ltd", "Long-term debt", 300.0),
             row("2024-12-31", 2024, None, "cur", "Current maturities of long-term debt", 50.0),
             row("2024-12-31", 2024, None, "tot", "Total debt", 350.0),
             row("2025-12-31", 2025, None, "ltd", "Long-term debt", 200.0),
             row("2025-12-31", 2025, None, "cur", "Current maturities of long-term debt", 40.0),
             row("2025-12-31", 2025, None, "tot", "Total debt", 240.0)]
    hit = regress.deleveraging_join(facts, okeq.notes)
    assert hit.totals == {"2024-12-31": 350.0, "2025-12-31": 240.0}     # not 700 / 480
    assert hit.change == pytest.approx(-110.0)
