"""Offline end-to-end build: the OKE fixture filings (10-K FY2025 and, with
``FakeClient(quarterly=True)``, the FY2026 Q3 10-Q) served through a fake SEC client."""
import json
import zipfile
from html import escape
from io import BytesIO
from pathlib import Path

import pytest
import requests
from openpyxl import load_workbook

from sec_model.checks import run_checks
from sec_model.pipeline import BuildResult, build
from sec_model.types import UserFacingError

FIXTURES = Path(__file__).parent / "fixtures"
FIXTURE = FIXTURES / "OKE"
FIXTURE_10Q = FIXTURES / "OKE_10Q"
CIK = 1039684
ACCESSION = "0001039684-26-000012"
ACCESSION_10Q = "0001039684-26-000039"          # FY2026 Q3, period end 2026-09-30
ACCESSION_10Q_PRIOR = "0001039684-25-000040"    # FY2025 Q3: metadata only (folder serves nothing)
ACCESSION_10QA = "0001039684-26-000045"         # FY2026 Q3 10-Q/A (FakeClient(amendment=...))
FOLDER_10QA = f"https://www.sec.gov/Archives/edgar/data/{CIK}/{ACCESSION_10QA.replace('-', '')}/"
FOLDER = f"https://www.sec.gov/Archives/edgar/data/{CIK}/{ACCESSION.replace('-', '')}/"
FOLDER_10Q = f"https://www.sec.gov/Archives/edgar/data/{CIK}/{ACCESSION_10Q.replace('-', '')}/"
TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"
EXCHANGE_URL = "https://www.sec.gov/files/company_tickers_exchange.json"
SUBMISSIONS_URL = f"https://data.sec.gov/submissions/CIK{CIK:010d}.json"
FACTS_URL = f"https://data.sec.gov/api/xbrl/companyfacts/CIK{CIK:010d}.json"

SHEET_ORDER = ["Cover", "AI Guide", "Checks", "Model", "Revenue Streams", "Drivers", "WACC",
               "DCF", "Facts", "Notes", "Filings", "Mapping", "IS (As Reported)",
               "BS (As Reported)", "CF (As Reported)", "Sources"]
QUARTERLY_LABELS = ["FY2025 Q3", "FY2025 9M", "FY2025 Q4*", "FY2026 Q3", "FY2026 9M",
                    "LTM FY2026 Q3"]


def _submissions(form="10-K", prior_10k=False, quarterly=False, amendment=False):
    rows = [(ACCESSION, "2026-02-24", "2025-12-31", form, "oke-20251231.htm")]
    if prior_10k:   # a FY2024 10-K whose folder serves nothing (no FilingSummary)
        rows.insert(0, ("0001039684-25-000001", "2025-02-25", "2024-12-31", "10-K",
                        "oke-20241231.htm"))
    if quarterly:
        rows.insert(0, (ACCESSION_10Q_PRIOR, "2025-11-05", "2025-09-30", "10-Q", "p.htm"))
        rows.append((ACCESSION_10Q, "2026-11-04", "2026-09-30", "10-Q", "oke-20260930.htm"))
        if amendment:
            rows.append((ACCESSION_10QA, "2026-11-20", "2026-09-30", "10-Q/A", "oke-20260930a.htm"))
    keys = ["accessionNumber", "filingDate", "reportDate", "form", "primaryDocument"]
    return {"filings": {"recent": {k: [r[i] for r in rows] for i, k in enumerate(keys)},
                        "files": []}}


def _primary_html() -> str:
    lines = (FIXTURE_10Q / "PRIMARY.txt").read_text(encoding="utf-8").splitlines()
    return "<html><body>" + "".join(f"<div>{escape(ln)}</div>" for ln in lines) + "</body></html>"


class FakeClient:
    """Serves the OKE fixture for the URLs the pipeline requests; 404s everything else.
    ``quarterly=True`` adds the FY2026 Q3 10-Q (statements, notes R11-R13 and R15, the
    primary document) and a metadata-only FY2025 Q3 10-Q. ``calls`` records every URL."""

    def __init__(self, form="10-K", prior_10k=False, quarterly=False, amendment=None,
                 broken: tuple = (), garbage: tuple = ()):
        """``amendment``: None, "full" (the 10-Q/A folder serves the same statement pages
        as the 10-Q) or "empty" (its folder serves nothing). ``broken``: URL prefixes whose
        requests raise ``requests.ConnectionError`` (a DNS failure)."""
        self.calls: list[str] = []
        self.broken = tuple(broken)
        self.garbage = tuple(garbage)
        self.json = {
            TICKERS_URL: {"0": {"cik_str": CIK, "ticker": "OKE", "title": "ONEOK INC /NEW/"}},
            EXCHANGE_URL: {"fields": ["cik", "name", "ticker", "exchange"], "data": []},
            SUBMISSIONS_URL: _submissions(form, prior_10k, quarterly, bool(amendment)),
            FACTS_URL: {"facts": {"us-gaap": {}, "dei": {}}},
        }
        self.text = {
            FOLDER + "FilingSummary.xml": (FIXTURE / "FilingSummary.xml").read_text(encoding="utf-8"),
            FOLDER + "R3.htm": (FIXTURE / "IS.htm").read_text(encoding="utf-8"),
            FOLDER + "R7.htm": (FIXTURE / "BS.htm").read_text(encoding="utf-8"),
            FOLDER + "R9.htm": (FIXTURE / "CF.htm").read_text(encoding="utf-8"),
        }
        if quarterly:
            q = FIXTURE_10Q
            self.text.update({
                FOLDER_10Q + "FilingSummary.xml": (q / "FilingSummary.xml").read_text(encoding="utf-8"),
                FOLDER_10Q + "R2.htm": (q / "IS.htm").read_text(encoding="utf-8"),
                FOLDER_10Q + "R6.htm": (q / "BS.htm").read_text(encoding="utf-8"),
                FOLDER_10Q + "R8.htm": (q / "CF.htm").read_text(encoding="utf-8"),
                FOLDER_10Q + "R11.htm": (q / "NOTE_01.htm").read_text(encoding="utf-8"),
                FOLDER_10Q + "R12.htm": (q / "NOTE_02.htm").read_text(encoding="utf-8"),
                FOLDER_10Q + "R13.htm": (q / "NOTE_03.htm").read_text(encoding="utf-8"),
                FOLDER_10Q + "R15.htm": (q / "NOTE_DEBT.htm").read_text(encoding="utf-8"),
                FOLDER_10Q + "oke-20260930.htm": _primary_html(),
            })
            if amendment == "full":
                self.text.update({FOLDER_10QA + name: self.text[FOLDER_10Q + name]
                                  for name in ("FilingSummary.xml", "R2.htm", "R6.htm", "R8.htm")})

    def get_json(self, url: str) -> dict:
        self.calls.append(url)
        if url not in self.json:
            raise requests.HTTPError(f"404 for {url}")
        return self.json[url]

    def get_text(self, url: str) -> str:
        self.calls.append(url)
        if any(url.startswith(b) for b in self.broken):
            raise requests.ConnectionError(f"Failed to resolve 'www.sec.gov' for {url}")
        if url in self.garbage:          # passes the anchor-tag check, has no report table
            return ("<html><body><p>defref_us-gaap_Revenues us-gaap_Assets "
                    "us-gaap_NetCashProvidedByUsedInOperatingActivities</p></body></html>")
        if url not in self.text:
            raise requests.HTTPError(f"404 for {url}")
        return self.text[url]


@pytest.fixture(scope="module")
def oke() -> BuildResult:
    messages: list[str] = []
    r = build("OKE", "test admin@example.com", client=FakeClient(), progress=messages.append)
    assert messages == r.log
    return r


def test_build_offline_fixture_ticker_produces_workbook(oke):
    assert oke.company == "ONEOK INC /NEW/"
    assert (oke.ticker, oke.cik, oke.currency) == ("OKE", CIK, "USD")
    assert oke.fy_labels == ["FY2024", "FY2025"]
    assert oke.fcst_labels == ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    assert oke.dropped_years == ["FY2023"]
    assert oke.company_fye == "December 31"
    assert set(oke.statements) == {"IS", "BS", "CF"}
    assert oke.checks
    assert not [c for c in oke.checks if c.status == "FAIL"]
    assert len(oke.xlsx) > 0
    wb = load_workbook(BytesIO(oke.xlsx))
    assert wb.sheetnames == SHEET_ORDER
    assert wb.active.title == "Cover"
    assert any("no filing with all three statements; dropped" in m for m in oke.log)
    assert all(m.isascii() for m in oke.log)   # default progress=print on a cp1252 console


def test_forecast_balances_in_result(oke):
    assert oke.da_basis == "ppe"
    assert oke.entity_type == "corporation"
    cover = load_workbook(BytesIO(oke.xlsx))["Cover"]
    assert (cover["B9"].value, cover["C9"].value) == ("Entity type", "Corporation")
    ws = load_workbook(BytesIO(oke.xlsx))["IS (As Reported)"]
    units = {ws.cell(r, 3).value for r in range(5, ws.max_row + 1)}
    assert {"MM shares", "per share"} <= units and not units & {"MM units", "per unit"}
    assert "except per-share" in ws["B3"].value
    assert oke.driver_defaults and oke.scalar_defaults
    assert set(oke.fcst_labels) <= set(oke.forecast["BAL_CHECK"])
    assert oke.bal_check_max < 1e-6


def test_year_without_statements_covered_by_later_comparatives():
    messages: list[str] = []
    r = build("OKE", "test admin@example.com", client=FakeClient(prior_10k=True),
              progress=messages.append)
    assert r.fy_labels == ["FY2024", "FY2025"]
    assert r.dropped_years == ["FY2023"]
    assert ("FY2024: no filing with all three statements; "
            "covered by a later filing's comparative columns") in messages
    assert r.statements["BS"].sources["FY2024"].accession == ACCESSION


def test_build_unknown_ticker_user_facing():
    with pytest.raises(UserFacingError, match="ZZZQ"):
        build("ZZZQ", "test admin@example.com", client=FakeClient(), progress=lambda m: None)


def test_build_40f_only_filer_user_facing():
    with pytest.raises(UserFacingError) as exc:
        build("OKE", "test admin@example.com", client=FakeClient(form="40-F"),
              progress=lambda m: None)
    assert "OKE" in str(exc.value) and "40-F" in str(exc.value)
    assert "CIK" not in str(exc.value)


def test_unexpected_error_wrapped_as_user_facing(monkeypatch, caplog):
    import sec_model.pipeline as pipeline

    def boom(*a, **k):
        raise KeyError("x")

    monkeypatch.setattr(pipeline, "resolve", boom)
    with pytest.raises(UserFacingError, match=r"Build failed for OKE: KeyError\. See server log\."):
        build("oke", "test admin@example.com", client=FakeClient(), progress=lambda m: None)
    assert any(rec.levelname == "ERROR" and rec.exc_info for rec in caplog.records)


def test_api_cross_check_reads_each_year_with_that_years_tag():
    # TRGP: FY2016 revenue is mapped via RevenueFromContractWithCustomer... (6,690.9) and
    # later years via Revenues; companyfacts' FY2016 "Revenues" is a different figure.
    from sec_model.pipeline import _facts_values
    from sec_model.types import ConceptValue

    def entry(year, val):
        return {"start": f"{year}-01-01", "end": f"{year}-12-31", "val": val * 1e6,
                "fp": "FY", "form": "10-K", "filed": f"{year + 1}-02-20"}

    facts = {"facts": {"us-gaap": {
        "Revenues": {"units": {"USD": [entry(2016, 5586.7), entry(2017, 8814.9)]}},
        "RevenueFromContractWithCustomerExcludingAssessedTax":
            {"units": {"USD": [entry(2016, 6690.9), entry(2017, 7800.8)]}},
    }}}
    rev = {"FY2016": ConceptValue("Revenue", "FY2016", 6690.9, "k",
                                  "us-gaap_RevenueFromContractWithCustomerExcludingAssessedTax",
                                  "Total revenues", "OK"),
           "FY2017": ConceptValue("Revenue", "FY2017", 8814.9, "k", "us-gaap_Revenues",
                                  "Total revenues", "OK")}
    out = _facts_values({"Revenue": rev}, facts, "USD")
    assert out["Revenue"] == pytest.approx({"FY2016": 6690.9, "FY2017": 8814.9})


def test_cik_override_skips_ticker_resolution():
    # XOM (2026): the ticker maps to a successor holding company with no 10-K; the history
    # is under the predecessor CIK. The override uses the CIK directly, whatever the ticker.
    client = FakeClient()
    client.json[SUBMISSIONS_URL] = {**client.json[SUBMISSIONS_URL], "name": "ONEOK INC /NEW/"}
    del client.json[TICKERS_URL]          # resolution must not be attempted
    messages: list[str] = []
    r = build("ZZZQ", "test admin@example.com", client=client, progress=messages.append,
              cik_override=CIK)
    assert r.cik == CIK and r.company == "ONEOK INC /NEW/" and r.ticker == "ZZZQ"
    assert messages[0] == f"Using CIK override {CIK} -> ONEOK INC /NEW/ for ZZZQ"


def test_cik_override_unknown_cik_user_facing():
    with pytest.raises(UserFacingError, match="CIK 999 not found"):
        build("XOM", "test admin@example.com", client=FakeClient(), progress=lambda m: None,
              cik_override=999)


def test_api_cross_check_reads_the_fact_from_the_years_supplier_filing():
    # KNTK FY2020: our value comes from Altus's FY2021 10-K (the year's designated supplier);
    # companyfacts also holds the newer, recast predecessor (BCP) value from the FY2022 10-K.
    from datetime import date
    from sec_model.pipeline import _facts_values
    from sec_model.types import ConceptValue, MergedStatement, SourceRec

    def entry(val, accn, filed):
        return {"start": "2020-01-01", "end": "2020-12-31", "val": val * 1e6, "fp": "FY",
                "form": "10-K", "filed": filed, "accn": accn}
    facts = {"facts": {"us-gaap": {"ProfitLoss": {"units": {"USD": [
        entry(81.684, "0001784031-22-000008", "2022-02-22"),
        entry(-1155.789, "0001692787-23-000009", "2023-02-28")]}}}}}
    ni = {"FY2020": ConceptValue("NetIncome", "FY2020", 81.684, "k", "us-gaap_ProfitLoss",
                                 "Net income", "OK")}
    is_ = MergedStatement("IS", "USD", ["FY2020"], {"FY2020": date(2020, 12, 31)}, [],
                          {"FY2020": SourceRec("0001784031-22-000008", "10-K",
                                               date(2022, 2, 22), "u", "")})
    out = _facts_values({"NetIncome": ni}, facts, "USD", {"IS": is_})
    assert out["NetIncome"]["FY2020"] == pytest.approx(81.684)
    newest = _facts_values({"NetIncome": ni}, facts, "USD")      # no provenance: newest filed
    assert newest["NetIncome"]["FY2020"] == pytest.approx(-1155.789)


# ---- quarterly history, notes and companions -----------------------------------------------
@pytest.fixture(scope="module")
def okeq() -> BuildResult:
    messages: list[str] = []
    r = build("OKE", "test admin@example.com", client=FakeClient(quarterly=True),
              progress=messages.append, q_years=3, notes=True, companions=True)
    assert messages == r.log
    return r


def test_quarterly_build_periods_statements_and_checks(okeq, oke):
    r = okeq
    assert r.coverage == oke.coverage            # coverage reads the annual subset only
    assert r.fy_labels == ["FY2024", "FY2025"]            # the annual window is untouched
    assert r.fcst_labels == ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    assert [p.label for p in r.periods] == ["FY2024", "FY2025", *QUARTERLY_LABELS]
    assert r.q_years == 3
    rev = next(row for row in r.statements["IS"].rows
               if row.key == "us-gaap_RevenueFromContractWithCustomerExcludingAssessedTax")
    assert rev.values["FY2026 Q3"] == 12455.0 and rev.values["FY2026 9M"] is not None
    assert rev.values["FY2025 Q4*"] == 33629.0 - 24564.0 == 9065.0
    assert rev.values["LTM FY2026 Q3"] == 43187.0
    assert r.statements["IS"].sources["FY2025 Q4*"].form == "derived"
    assert r.statements["BS"].sources["FY2026 Q3"].accession == ACCESSION_10Q
    # The mapping carries the quarterly labels; the model and coverage use the annual subset.
    assert set(QUARTERLY_LABELS) <= set(r.mapping["Revenue"])
    assert set(r.forecast["BAL_CHECK"]) <= set(r.fy_labels) | set(r.fcst_labels)
    assert not [c for c in r.checks if c.status == "FAIL"]
    assert {c.name for c in r.checks} >= {"Derived Q4 outlier", "Cash roll-forward (discrete quarter)"}
    assert {c.fy for c in r.checks if c.name == "BS balances"} >= {"FY2025", "FY2026 9M"}
    assert any(m.startswith(f"FY2026 Q3 10-Q {ACCESSION_10Q} -> IS R2, BS R6, CF R8")
               for m in r.log)
    assert any("FY2025 Q3: no 10-Q with all three statements" in m for m in r.log)
    # Its periods survive through the FY2026 10-Q's comparatives, so no "skipped" warning.
    assert not any("quarter skipped" in w for w in r.warnings)
    assert all(m.isascii() for m in r.log)


def test_quarterly_build_notes_filings_and_warnings(okeq):
    r = okeq
    by_title = {n.title: n for n in r.notes}
    assert {"Summary of Significant Accounting Policies", "Acquisitions",
            "Fair Value Measurements", "Debt", "MD&A", "Risk factors"} <= set(by_title)
    debt = by_title["Debt"]
    assert (debt.accession, debt.form, debt.fy, debt.q, debt.note_no) == (ACCESSION_10Q, "10-Q",
                                                                          2026, 3, 5)
    assert debt.r_file_url == FOLDER_10Q + "R15.htm" and debt.chars > 500
    assert by_title["MD&A"].note_no == 0 and by_title["MD&A"].chars > 2000
    rows = {f["accession"]: f for f in r.filings_rows}
    assert set(rows) == {ACCESSION, ACCESSION_10Q}
    assert rows[ACCESSION_10Q]["fiscal_year"] == 2026 and rows[ACCESSION_10Q]["fiscal_quarter"] == 3
    assert rows[ACCESSION_10Q]["notes_count"] == 4 and rows[ACCESSION_10Q]["mdna_found"] is True
    assert rows[ACCESSION]["fiscal_quarter"] is None and rows[ACCESSION]["statements_found"] == "IS/BS/CF"
    assert rows[ACCESSION]["notes_count"] == 0 and rows[ACCESSION]["mdna_found"] is False
    # Pages the fake client does not serve are warnings, never a failed build.
    assert any("FY2026 Q3 10-Q: note 4 'RISK-MANAGEMENT" in w for w in r.warnings)
    assert any(w.startswith("FY2025 10-K: ") and "not fetched" in w for w in r.warnings)
    assert any("FY2025 10-K: primary document not fetched" in w for w in r.warnings)
    facts = r.facts_rows
    assert {f["period_label"] for f in facts} >= set(QUARTERLY_LABELS) | {"FY2026E"}
    q4 = [f for f in facts if f["period_label"] == "FY2025 Q4*" and f["statement"] == "IS"]
    assert q4 and all(f["source"] == "derived" and f["fiscal_quarter"] == 4 for f in q4)


def test_quarterly_build_workbook_and_companions(okeq):
    r = okeq
    wb = load_workbook(BytesIO(r.xlsx))
    assert wb.sheetnames == SHEET_ORDER
    headers = {c.value for row in wb["IS (As Reported)"].iter_rows(max_row=6) for c in row}
    assert {"FY2025", "FY2025 Q4*", "LTM FY2026 Q3", "FY2026 9M"} <= headers
    assert wb["Notes"].max_row > 1 and wb["Facts"].max_row > 1 and wb["Filings"].max_row == 3
    assert r.json_bytes and r.md_bytes and r.zip_bytes
    data = json.loads(r.json_bytes)
    assert data["ticker"] == "OKE" and len(data["notes"]) == len(r.notes)
    assert [p["label"] for p in data["periods"]] == [p.label for p in r.periods]
    assert b"## FY2026 Q3 10-Q (filed 2026-11-04)" in r.md_bytes
    with zipfile.ZipFile(BytesIO(r.zip_bytes)) as z:
        assert sorted(z.namelist()) == ["OKE_data.json", "OKE_model.xlsx", "OKE_notes.md"]
        assert z.read("OKE_model.xlsx") == r.xlsx


def test_quarterly_mode_without_companions_or_notes():
    r = build("OKE", "test admin@example.com", client=FakeClient(quarterly=True),
              progress=lambda m: None, q_years=3, notes=False, companions=False)
    assert [p.label for p in r.periods] == ["FY2024", "FY2025", *QUARTERLY_LABELS]
    assert r.notes == [] and r.json_bytes is None and r.md_bytes is None and r.zip_bytes is None
    assert not any("note" in w for w in r.warnings)
    assert {f["accession"] for f in r.filings_rows} == {ACCESSION, ACCESSION_10Q}
    assert load_workbook(BytesIO(r.xlsx))["Notes"].max_row == 1


def test_annual_only_mode_is_todays_behaviour():
    # q_years=0, notes=False: the 10-Qs on file are never fetched, every period is annual,
    # and the checks are exactly those of run_checks without periods.
    client = FakeClient(quarterly=True)
    r = build("OKE", "test admin@example.com", client=client, progress=lambda m: None,
              q_years=0, notes=False, companions=False)
    assert not any(FOLDER_10Q in u for u in client.calls)
    assert [p.label for p in r.periods] == ["FY2024", "FY2025"] == r.fy_labels
    assert all(p.kind == "annual" for p in r.periods)
    assert r.notes == [] and r.warnings == [] and r.zip_bytes is None
    assert {lb for by in r.mapping.values() for lb in by} == {"FY2024", "FY2025"}
    todays = run_checks(r.statements, r.mapping, {})
    assert [(c.name, c.fy, c.status) for c in r.checks] == [(c.name, c.fy, c.status) for c in todays]
    wb = load_workbook(BytesIO(r.xlsx))
    assert wb.sheetnames == SHEET_ORDER
    assert wb["Notes"].max_row == 1
    labels = {wb["Facts"].cell(i, 6).value for i in range(2, wb["Facts"].max_row + 1)}
    assert labels == {"FY2024", "FY2025", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"}
    assert [f["accession"] for f in r.filings_rows] == [ACCESSION]


def test_default_build_has_quarterly_on_and_the_old_result_fields(oke):
    # The default call (as the tests above make it) runs with q_years=3 and notes=True; the
    # fixture serves no 10-Q, so the periods stay annual and the AI sheets are still written.
    assert oke.q_years == 3 and [p.label for p in oke.periods] == ["FY2024", "FY2025"]
    assert oke.zip_bytes and oke.json_bytes
    assert any("not fetched" in w for w in oke.warnings)     # 10-K note pages are not served


@pytest.mark.parametrize("amendment, winner", [("full", ACCESSION_10QA), ("empty", ACCESSION_10Q)])
def test_newest_filing_in_a_quarter_slot_wins_when_it_has_all_three_statements(amendment, winner):
    # A 10-Q/A filed after the 10-Q shares its fiscal-quarter slot: it supplies the quarter
    # when it has IS, BS and CF; otherwise the original does (an amendment often re-files
    # one exhibit only).
    r = build("OKE", "test admin@example.com", client=FakeClient(quarterly=True, amendment=amendment),
              progress=lambda m: None, q_years=3, notes=False, companions=False)
    assert r.statements["BS"].sources["FY2026 Q3"].accession == winner
    assert r.statements["IS"].sources["FY2026 9M"].accession == winner
    assert {f["accession"] for f in r.filings_rows} == {ACCESSION, winner}
    assert any(f"FY2026 Q3 {'10-Q/A' if amendment == 'full' else '10-Q'} {winner} -> IS R2" in m
               for m in r.log)


def test_connection_failure_on_one_10q_is_a_warning_not_a_failed_build():
    client = FakeClient(quarterly=True, broken=(FOLDER_10Q,))
    r = build("OKE", "test admin@example.com", client=client, progress=lambda m: None,
              q_years=3, notes=False, companions=False)
    assert [p.label for p in r.periods] == ["FY2024", "FY2025"]      # nothing covers the quarters
    assert "FY2026 Q3: no 10-Q with all three statements; quarter skipped" in r.warnings
    assert [f["accession"] for f in r.filings_rows] == [ACCESSION]


def test_unparseable_10q_statement_page_is_a_warning_and_the_filing_is_skipped():
    # The anchor-tag check in locate_statements passes on the served page list, but the IS
    # page itself has no report table: parse_rfile raises ValueError. The filing is skipped
    # with a warning instead of failing the build.
    client = FakeClient(quarterly=True, garbage=(FOLDER_10Q + "R2.htm",))
    r = build("OKE", "test admin@example.com", client=client, progress=lambda m: None,
              q_years=3, notes=False, companions=False)
    assert [p.label for p in r.periods] == ["FY2024", "FY2025"]
    assert any(w.startswith("FY2026 Q3 10-Q") and "not parsed" in w and "ValueError" in w
               for w in r.warnings)
    assert "FY2026 Q3: no 10-Q with all three statements; quarter skipped" in r.warnings
    assert [f["accession"] for f in r.filings_rows] == [ACCESSION]
