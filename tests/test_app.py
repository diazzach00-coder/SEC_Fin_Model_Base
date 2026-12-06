"""Streamlit app wiring, driven headlessly with AppTest (fake build, plus one real OKE run)."""
from datetime import date
from pathlib import Path

import pytest
from streamlit.testing.v1 import AppTest

from sec_model.pipeline import BuildResult
from sec_model.types import (CheckResult, ConceptValue, MarketInputs, MergedRow,
                             MergedStatement, NoteRecord, UserFacingError)

ROOT = Path(__file__).resolve().parent.parent
APP = str(ROOT / "app.py")
UA = "SEC-Model-Framework dev admin@secmodelframework.dev"
FYS = ["FY2024", "FY2025"]


def _stmt(stype):
    rows = [MergedRow("hdr", "us-gaap_Hdr", "Header", 0, True, "money", {}, True),
            MergedRow("us-gaap_X", "us-gaap_X", "Child line", 2, False, "money",
                      {"FY2024": 1.5, "FY2025": 2.5}, True)]
    return MergedStatement(stype, "USD", list(FYS), {}, rows, {})


def fake_notes():
    k = dict(ticker="OKE", accession="0001039684-26-000006", form="10-K",
             filing_date=date(2026, 2, 24), period_end=date(2025, 12, 31), fy=2025, q=None)
    q = dict(ticker="OKE", accession="0001039684-26-000039", form="10-Q",
             filing_date=date(2026, 11, 4), period_end=date(2026, 9, 30), fy=2026, q=3)
    return [
        NoteRecord(**k, note_no=5, title="Debt", text="Senior notes were repaid in full.",
                   r_file_url="https://sec.gov/k/R15.htm", chars=33),
        NoteRecord(**k, note_no=9, title="Segments", text="Three reportable segments.",
                   r_file_url="https://sec.gov/k/R20.htm", chars=26),
        NoteRecord(**q, note_no=0, title="MD&A", text="Liquidity: the revolving credit "
                   "facility was undrawn; total debt fell.", r_file_url="https://sec.gov/q/p.htm",
                   chars=70),
        NoteRecord(**q, note_no=4, title="Commitments", text="Lease and purchase commitments.",
                   r_file_url="https://sec.gov/q/R14.htm", chars=31)]


def fake_result(ticker="OKE", **extra):
    checks = [CheckResult("Balance", "FY2025", "PASS", 1.0, 1.0, 0.5, ""),
              CheckResult("Cash roll", "FY2025", "WARN", 1.0, 2.0, 0.5, "off"),
              CheckResult("Subtotals", "FY2025", "SKIP", None, None, 0.5, "n/a")]
    mapping = {"Revenue": {fy: ConceptValue("Revenue", fy, 10.0, "k", "us-gaap_Revenues",
                                            "Total revenues", "OK") for fy in FYS}}
    return BuildResult(
        company="ONEOK INC", ticker=ticker, cik=1039684, currency="USD", fy_labels=list(FYS),
        fcst_labels=["FY2026E", "FY2027E", "FY2028E"],
        statements={s: _stmt(s) for s in ("IS", "BS", "CF")}, mapping=mapping, checks=checks,
        coverage=["Capex is unmapped"], forecast={}, xlsx=b"PK\x03\x04fake", log=[],
        entity_type="partnership", **extra)


NEW_KW = ("q_years", "notes", "companions")
FAKE: dict = {}      # FAKE["result"]: what the fake build returns (default fake_result())


@pytest.fixture
def calls(monkeypatch):
    seen = []
    FAKE.clear()

    def fake_build(ticker, user_agent, n_years=10, n_fcst=5, market=MarketInputs(),
                   progress=print, *a, **k):
        seen.append((ticker, user_agent, n_years, n_fcst, market, k.get("cik_override"),
                     {n: k.get(n) for n in NEW_KW}))
        progress("step one")
        return FAKE.get("result") or fake_result(ticker)

    monkeypatch.setattr("sec_model.pipeline.build", fake_build)
    return seen


def _fresh():
    return AppTest.from_file(APP, default_timeout=60).run()


def _download_buttons(at):
    return at.get("download_button")


def test_initial_render_has_all_inputs():
    at = _fresh()
    assert not at.exception
    assert at.title[0].value == "SEC 3-Statement Model Builder"
    assert at.text_input(key="ticker").value == "AAPL"
    assert at.caption[0].value.endswith("— for US-GAAP 10-K filers.")
    assert at.text_input(key="ua").value == ""
    assert at.text_input(key="ua").placeholder == "Jane Doe jane@example.com"
    assert at.slider(key="n_years").value == 10 and at.slider(key="n_fcst").value == 5
    assert at.slider(key="q_years").value == 3
    assert (at.slider(key="q_years").min, at.slider(key="q_years").max) == (0, 5)
    assert at.checkbox(key="notes").value is True and at.checkbox(key="companions").value is True
    assert at.number_input(key="price").value == 0.0
    assert at.number_input(key="risk_free").value == pytest.approx(0.0425)
    assert at.button(key="build").label == "Build model"
    assert not _download_buttons(at)


def test_blank_user_agent_is_rejected_without_building(calls):
    at = _fresh()
    at.text_input(key="ua").set_value("not an email")
    at.button(key="build").click().run()
    assert [e.value for e in at.error] == ["Enter a name and email for the SEC User-Agent."]
    assert not calls and not at.exception


def test_successful_build_shows_results_and_download(calls):
    at = _fresh()
    at.text_input(key="ticker").set_value(" oke ")
    at.text_input(key="ua").set_value(UA)
    at.number_input(key="price").set_value(55.0)
    at.button(key="build").click().run()
    assert not at.exception and not at.error
    assert calls == [("OKE", UA, 10, 5, MarketInputs(price=55.0), None,
                      {"q_years": 3, "notes": True, "companions": True})]
    assert "ONEOK INC (OKE)" in [h.value for h in at.header]
    metrics = {m.label: m.value for m in at.metric}
    assert metrics == {"CIK": "1039684", "Fiscal years": "FY2024–FY2025",
                       "Quarterly": "off", "Forecast": "FY2026E–FY2028E", "Currency": "USD",
                       "Entity": "Partnership"}
    assert [w.value for w in at.warning] == ["Capex is unmapped"]
    assert at.status[0].label == "Done" and at.status[0].state == "complete"
    (dl,) = _download_buttons(at)
    assert dl.proto.label == "Download Excel model"      # no zip: the .xlsx itself
    assert dl.proto.url.endswith(".xlsx")
    assert [t.label for t in at.tabs] == ["Income Statement", "Balance Sheet", "Cash Flow",
                                          "Mapping", "Notes"]
    assert any("No notes captured" in i.value for i in at.info)
    # checks table, SKIP hidden by default, then shown
    checks_df = at.dataframe[0].value
    assert list(checks_df.columns) == ["name", "fy", "status", "lhs", "rhs", "tolerance", "note"]
    assert set(checks_df["status"]) == {"PASS", "WARN"}
    at.checkbox(key="hide_skip").uncheck().run()
    assert set(at.dataframe[0].value["status"]) == {"PASS", "WARN", "SKIP"}
    assert any("1 PASS · 1 WARN · 0 FAIL · 1 SKIP" in m.value for m in at.markdown)


def test_sidebar_quarterly_and_notes_controls_reach_the_build(calls):
    at = _fresh()
    at.text_input(key="ua").set_value(UA)
    at.slider(key="q_years").set_value(0)
    at.checkbox(key="notes").uncheck()
    at.checkbox(key="companions").uncheck()
    at.button(key="build").click().run()
    assert calls[0][6] == {"q_years": 0, "notes": False, "companions": False}
    at.slider(key="q_years").set_value(5)
    at.checkbox(key="notes").check()
    at.button(key="build").click().run()
    assert calls[1][6] == {"q_years": 5, "notes": True, "companions": False}


def _quarterly_result():
    from sec_model.types import Period
    periods = [Period(date(2024, 12, 31), 12, "FY2024", "annual", 2024, None),
               Period(date(2025, 12, 31), 12, "FY2025", "annual", 2025, None),
               Period(date(2025, 9, 30), 3, "FY2025 Q3", "quarter", 2025, 3),
               Period(date(2026, 9, 30), 3, "FY2026 Q3", "quarter", 2026, 3),
               Period(date(2026, 9, 30), 12, "LTM FY2026 Q3", "ltm", 2026, 3)]
    return fake_result(q_years=3, periods=periods, notes=fake_notes(),
                       warnings=["FY2025 10-K: MD&A not found in primary document"],
                       json_bytes=b"{}", md_bytes=b"# OKE", zip_bytes=b"PK\x03\x04zip")


def test_notes_tab_lists_notes_and_search_filters_title_and_text(calls):
    FAKE["result"] = _quarterly_result()
    at = _fresh()
    at.text_input(key="ua").set_value(UA)
    at.button(key="build").click().run()
    assert not at.exception
    metrics = {m.label: m.value for m in at.metric}
    assert metrics["Quarterly"] == "FY2025 Q3–FY2026 Q3"
    notes_df = at.dataframe[-1].value
    assert list(notes_df.columns) == ["Filing", "Filed", "Note", "Title", "Chars", "Text"]
    assert list(notes_df["Title"]) == ["Debt", "Segments", "MD&A", "Commitments"]
    assert list(notes_df["Filing"]) == ["FY2025 10-K", "FY2025 10-K", "FY2026 Q3 10-Q",
                                        "FY2026 Q3 10-Q"]
    assert any("4 of 4 notes" in c.value for c in at.caption)
    at.text_input(key="notes_search").set_value("DEBT").run()      # title or text, any case
    notes_df = at.dataframe[-1].value
    assert list(notes_df["Title"]) == ["Debt", "MD&A"]
    assert any("2 of 4 notes" in c.value for c in at.caption)
    at.text_input(key="notes_search").set_value("zzz").run()
    assert any("0 of 4 notes" in c.value for c in at.caption)
    # notes warnings are listed, not raised as st.warning (coverage warnings are)
    assert [w.value for w in at.warning] == ["Capex is unmapped"]
    assert any("MD&A not found" in t.value for t in at.text)


def test_download_serves_the_zip_when_companions_are_on(calls):
    FAKE["result"] = _quarterly_result()
    at = _fresh()
    at.text_input(key="ua").set_value(UA)
    at.button(key="build").click().run()
    (dl,) = _download_buttons(at)
    assert dl.proto.label == "Download model bundle (.zip)"
    assert dl.proto.url.endswith(".zip")


def test_zero_price_means_blank(calls):
    at = _fresh()
    at.text_input(key="ua").set_value(UA)
    at.button(key="build").click().run()
    assert calls[0][4].price is None


def test_cik_override_zero_means_none_and_value_is_passed(calls):
    at = _fresh()
    assert at.number_input(key="cik").value == 0
    at.text_input(key="ua").set_value(UA)
    at.button(key="build").click().run()
    at.number_input(key="cik").set_value(34088)
    at.button(key="build").click().run()
    assert calls[0][5] is None and calls[1][5] == 34088


def test_user_facing_error_is_shown_verbatim(monkeypatch):
    def boom(*a, **k):
        raise UserFacingError("Ticker ZZZZ not found.")
    monkeypatch.setattr("sec_model.pipeline.build", boom)
    at = _fresh()
    at.text_input(key="ua").set_value(UA)
    at.button(key="build").click().run()
    assert [e.value for e in at.error] == ["Ticker ZZZZ not found."]
    assert at.status[0].label == "Build failed" and at.status[0].state == "error"
    assert not _download_buttons(at) and not at.exception


def test_unexpected_error_hides_traceback_and_is_logged(monkeypatch, caplog):
    def boom(*a, **k):
        raise RuntimeError("secret internals")
    monkeypatch.setattr("sec_model.pipeline.build", boom)
    at = _fresh()
    at.text_input(key="ua").set_value(UA)
    at.button(key="build").click().run()
    assert [e.value for e in at.error] == ["Build failed; see server log."]
    assert not at.exception
    assert "secret internals" in caplog.text


def test_shim_runs_the_app():
    at = AppTest.from_file(str(ROOT / "streamlit_app.py"), default_timeout=60).run()
    assert not at.exception
    assert at.title[0].value == "SEC 3-Statement Model Builder"


@pytest.mark.network
@pytest.mark.skipif(not (ROOT / ".cache").is_dir(), reason="SEC cache not present")
def test_real_oke_build_through_the_app():
    at = AppTest.from_file(APP, default_timeout=180).run()
    at.text_input(key="ticker").set_value("OKE")
    at.text_input(key="ua").set_value(UA)
    at.button(key="build").click().run()
    assert not at.exception and not at.error
    assert at.status[0].state == "complete"
    (dl,) = _download_buttons(at)
    assert dl.proto.label == "Download Excel model"
    metrics = {m.label: m.value for m in at.metric}
    assert (metrics["Currency"], metrics["Entity"]) == ("USD", "Corporation")
    assert len(at.tabs) == 5
