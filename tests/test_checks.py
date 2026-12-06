from datetime import date

import pytest

from sec_model.checks import run_checks, summarize
from sec_model.companyfacts import (
    dei_shares_outstanding, fill_from_facts, fy_values, load_companyfacts, unit_hint_from_facts,
)
from sec_model.types import ConceptValue, MergedRow, MergedStatement


def cv(concept, fy, value):
    if value is None:
        return ConceptValue(concept, fy, None, None, None, None, "UNMAPPED")
    return ConceptValue(concept, fy, value, concept, "us-gaap_" + concept, concept, "OK")


def mp(**by_concept):
    """mp(TotalAssets={"FY2024": 10000.0}) -> mapping"""
    return {c: {fy: cv(c, fy, v) for fy, v in d.items()} for c, d in by_concept.items()}


def result(results, name, fy="FY2024"):
    hits = [r for r in results if r.name == name and r.fy == fy]
    assert len(hits) == 1, [(r.name, r.fy) for r in results]
    return hits[0]


def mrow(label, values, indent=1, abstract=False, key=None):
    return MergedRow(key=key or label, tag="us-gaap_" + label.replace(" ", ""), label=label,
                     indent=indent, is_abstract=abstract, unit="money", values=values,
                     still_reported=True)


def stmt(stype, rows, years=("FY2024",)):
    return MergedStatement(stype=stype, currency="USD", fy_labels=list(years),
                           fy_ends={y: date(int(y[2:]), 12, 31) for y in years},
                           rows=rows, sources={})


def test_balance_sheet_pass_within_tolerance():
    r = run_checks({}, mp(TotalAssets={"FY2024": 10000.0},
                          LiabilitiesAndEquity={"FY2024": 10000.4}), {})
    assert result(r, "BS balances").status == "PASS"


def test_balance_sheet_fail():
    r = run_checks({}, mp(TotalAssets={"FY2024": 10000.0},
                          LiabilitiesAndEquity={"FY2024": 10100.0}), {})
    c = result(r, "BS balances")
    assert c.status == "FAIL"
    assert (c.lhs, c.rhs) == (10000.0, 10100.0)
    assert c.tolerance == pytest.approx(50.5)


def test_tolerance_floor_is_one_million():
    r = run_checks({}, mp(TotalAssets={"FY2024": 50.0}, LiabilitiesAndEquity={"FY2024": 50.9}), {})
    c = result(r, "BS balances")
    assert c.tolerance == 1.0 and c.status == "PASS"


def test_ni_tie_is_vs_cf():
    m = mp(NetIncome={"FY2023": 500.0, "FY2024": 600.0},
           CFNetIncome={"FY2023": 500.0, "FY2024": 590.0})
    r = run_checks({}, m, {})
    assert result(r, "NI ties IS=CF", "FY2023").status == "PASS"
    assert result(r, "NI ties IS=CF", "FY2024").status == "FAIL"


def test_cash_roll_forward():
    m = mp(CFBeginningCash={"FY2024": 100.0}, NetChangeInCash={"FY2024": 25.0},
           CFEndingCash={"FY2024": 125.0})
    c = result(run_checks({}, m, {}), "Cash roll-forward")
    assert c.status == "PASS" and c.lhs == 125.0 and c.rhs == 125.0
    m["CFEndingCash"]["FY2024"] = cv("CFEndingCash", "FY2024", 140.0)
    assert result(run_checks({}, m, {}), "Cash roll-forward").status == "FAIL"


def test_cf_cash_vs_bs_cash_is_warn_only():
    m = mp(CFEndingCash={"FY2024": 1000.0}, Cash={"FY2024": 800.0})  # restricted cash
    c = result(run_checks({}, m, {}), "CF cash vs BS cash")
    assert c.status == "WARN"
    m["Cash"]["FY2024"] = cv("Cash", "FY2024", 1000.0)
    assert result(run_checks({}, m, {}), "CF cash vs BS cash").status == "PASS"


def test_api_crosscheck_fail_above_5pct():
    m = mp(Revenue={"FY2022": 1000.0, "FY2023": 1000.0, "FY2024": 1000.0})
    facts = {"Revenue": {"FY2022": 1000.2, "FY2023": 1020.0, "FY2024": 1100.0}}
    r = run_checks({}, m, facts)
    assert result(r, "API cross-check: Revenue", "FY2022").status == "PASS"
    assert result(r, "API cross-check: Revenue", "FY2023").status == "WARN"
    assert result(r, "API cross-check: Revenue", "FY2024").status == "FAIL"


def test_unmapped_input_gives_skip():
    m = mp(TotalAssets={"FY2024": 10000.0}, LiabilitiesAndEquity={"FY2024": None})
    c = result(run_checks({}, m, {}), "BS balances")
    assert c.status == "SKIP" and "LiabilitiesAndEquity" in c.note
    # mapped, but the API value is absent
    api = result(run_checks({}, mp(Revenue={"FY2024": 5.0}), {}), "API cross-check: Revenue")
    assert api.status == "SKIP" and "companyfacts" in api.note


def test_subtotal_children_sum_warn():
    rows = [
        mrow("Assets", {}, indent=0, abstract=True),
        mrow("Cash", {"FY2024": 40.0}, indent=2),
        mrow("Receivables", {"FY2024": 60.0}, indent=2),
        mrow("Total current assets", {"FY2024": 100.0}, indent=1),
        mrow("Inventory", {"FY2024": 30.0}, indent=2),
        mrow("Other", {"FY2024": 10.0}, indent=2),
        mrow("Total other assets", {"FY2024": 45.0}, indent=1),
    ]
    r = run_checks({"BS": stmt("BS", rows)}, {}, {})
    ok = result(r, "Subtotal: Total current assets")
    assert ok.status == "PASS" and ok.lhs == 100.0 and ok.rhs == 100.0
    bad = result(r, "Subtotal: Total other assets")
    assert bad.status == "WARN" and bad.lhs == 45.0 and bad.rhs == 40.0


def test_subtotal_skips_none_child_and_flat_rows():
    rows = [
        mrow("A", {"FY2024": None}, indent=2),
        mrow("B", {"FY2024": 5.0}, indent=2),
        mrow("Total x", {"FY2024": 5.0}, indent=1),
        mrow("Total y", {"FY2024": 5.0}, indent=1),   # preceded only by an equal-indent row
    ]
    r = run_checks({"IS": stmt("IS", rows)}, {}, {})
    assert result(r, "Subtotal: Total x").status == "SKIP"
    flat = result(r, "Subtotal: Total y")
    assert flat.status == "SKIP" and flat.note == "no indented children"


def test_subtotal_stops_at_abstract_row():
    rows = [
        mrow("Old", {"FY2024": 999.0}, indent=2),
        mrow("Section", {}, indent=2, abstract=True),
        mrow("C1", {"FY2024": 3.0}, indent=2),
        mrow("Total z", {"FY2024": 3.0}, indent=1),
    ]
    c = result(run_checks({"BS": stmt("BS", rows)}, {}, {}), "Subtotal: Total z")
    assert c.status == "PASS"


def test_coverage_checks():
    m = mp(Revenue={"FY2024": 10.0}, Cash={"FY2024": None})
    sts = {"IS": stmt("IS", [mrow("Revenue", {"FY2024": 10.0})]),
           "BS": stmt("BS", [mrow("Cash", {"FY2024": 1.0})])}
    r = run_checks(sts, m, {})
    assert result(r, "Coverage: Revenue").status == "PASS"
    assert result(r, "Coverage: Cash").status == "WARN"
    assert result(r, "Coverage: Income statement").status == "PASS"
    assert result(r, "Coverage: Cash flow statement").status == "WARN"


def test_summarize_counts():
    m = mp(TotalAssets={"FY2024": 10.0}, LiabilitiesAndEquity={"FY2024": 10.0})
    results = run_checks({}, m, {})
    s = summarize(results)
    assert sum(s.values()) == len(results)
    assert s["PASS"] >= 1 and s["SKIP"] >= 1 and s["FAIL"] == 0 and set(s) == {"PASS", "WARN", "FAIL", "SKIP"}


# ---- companyfacts -------------------------------------------------------------------

def entry(end, val, filed, start=None, form="10-K", fp="FY", fy=None):
    e = {"end": end, "val": val, "fy": fy or int(end[:4]), "fp": fp, "form": form, "filed": filed}
    if start:
        e["start"] = start
    return e


def facts_with(tag, unit, entries, taxonomy="us-gaap"):
    return {"cik": 1, "facts": {taxonomy: {tag: {"units": {unit: entries}}}}}


def test_fy_values_picks_12_month_fy_entries_newest_filed():
    facts = facts_with("Revenues", "USD", [
        entry("2023-12-31", 100e6, "2024-02-20", start="2023-01-01"),
        entry("2023-12-31", 110e6, "2025-02-20", start="2023-01-01", fy=2024),  # restated, newer
        entry("2024-12-31", 200e6, "2025-02-20", start="2024-01-01"),
        entry("2024-09-30", 50e6, "2024-11-01", start="2024-07-01", form="10-Q", fp="Q3"),
        entry("2024-12-31", 60e6, "2025-02-20", start="2024-10-01"),           # 3-month
        entry("2022-12-31", 70e6, "2023-02-20", start="2022-01-01", form="8-K"),
    ])
    assert fy_values(facts, "Revenues", "USD") == {"FY2023": 110.0, "FY2024": 200.0}


def test_fy_values_instant_prefix_and_missing():
    facts = facts_with("Assets", "USD", [entry("2024-12-31", 5e9, "2025-02-20", form="10-K/A")])
    assert fy_values(facts, "Assets", "USD") == {"FY2024": 5000.0}
    assert fy_values(facts, "us-gaap_Assets", "USD") == {"FY2024": 5000.0}
    assert fy_values(facts, "Nope", "USD") == {}
    assert fy_values(facts, "Assets", "CAD") == {}


def test_fy_values_labels_by_end_date_not_fy_field():
    facts = facts_with("Revenues", "USD", [
        entry("2023-12-31", 100e6, "2025-02-20", start="2023-01-01", fy=2024)])
    assert fy_values(facts, "Revenues", "USD") == {"FY2023": 100.0}


def test_fy_values_per_share_unscaled():
    facts = facts_with("EarningsPerShareDiluted", "USD/shares",
                       [entry("2024-12-31", 2.5, "2025-02-20", start="2024-01-01")])
    assert fy_values(facts, "EarningsPerShareDiluted", "USD/shares") == {"FY2024": 2.5}


def test_dei_shares_outstanding():
    facts = facts_with("EntityCommonStockSharesOutstanding", "shares",
                       [entry("2025-02-14", 214_000_000, "2025-02-15", fy=2024),
                        entry("2025-02-20", 215_000_000, "2025-02-21", fy=2024),  # newest filed
                        entry("2024-02-15", 200_000_000, "2024-02-16", fy=2023)],
                       taxonomy="dei")
    assert dei_shares_outstanding(facts) == {"FY2023": 200.0, "FY2024": 215.0}
    assert dei_shares_outstanding({"facts": {}}) == {}


def test_unit_hint_from_facts():
    facts = {"facts": {"us-gaap": {
        "Revenues": {"units": {"USD": []}},
        "WeightedAverageNumberOfDilutedSharesOutstanding": {"units": {"shares": []}},
        "EarningsPerShareDiluted": {"units": {"USD/shares": []}},
        "Odd": {"units": {"pure": []}}}}}
    h = unit_hint_from_facts(facts)
    assert h("us-gaap_Revenues") == "money"
    assert h("us-gaap_WeightedAverageNumberOfDilutedSharesOutstanding") == "shares"
    assert h("us-gaap_EarningsPerShareDiluted") == "perunit"
    assert h("us-gaap_Odd") is None
    assert h("us-gaap_Missing") is None
    assert h("epd_Custom") is None


def test_load_companyfacts_url():
    class C:
        def get_json(self, url):
            self.url = url
            return {"ok": 1}
    c = C()
    assert load_companyfacts(c, 1039684) == {"ok": 1}
    assert c.url == "https://data.sec.gov/api/xbrl/companyfacts/CIK0001039684.json"


def test_fill_from_facts_fills_only_unmapped_years():
    facts = {"facts": {"us-gaap": {"WeightedAverageNumberOfDilutedSharesOutstanding": {"units": {
        "shares": [entry("2023-12-31", 99e6, "2024-02-20", start="2023-01-01"),
                   entry("2024-12-31", 101e6, "2025-02-20", start="2024-01-01")]}}}}}
    m = mp(DilutedUnits={"FY2023": None, "FY2024": 100.0}, Revenue={"FY2023": 1.0, "FY2024": 2.0})
    out = fill_from_facts(m, facts, "DilutedUnits",
                          ["WeightedAverageLimitedPartnershipUnitsOutstandingDiluted",
                           "WeightedAverageNumberOfDilutedSharesOutstanding"], "shares")
    f = out["FY2023"]
    assert (f.value, f.status, f.row_key, f.label) == (99.0, "DERIVED", None, "SEC companyfacts API")
    assert f.tag == "companyfacts:WeightedAverageNumberOfDilutedSharesOutstanding"
    assert out["FY2024"].value == 100.0 and out["FY2024"].status == "OK"
    assert m["DilutedUnits"]["FY2023"].status == "UNMAPPED"      # input not mutated


def test_fill_from_facts_dei_and_missing_concept():
    facts = facts_with("EntityCommonStockSharesOutstanding", "shares",
                       [entry("2025-02-14", 50e6, "2025-02-20", fy=2024)], taxonomy="dei")
    m = mp(Revenue={"FY2024": 1.0, "FY2025": 2.0})
    out = fill_from_facts(m, facts, "UnitsOutstanding",
                          ["dei:EntityCommonStockSharesOutstanding"], "shares")
    assert out["FY2024"].value == 50.0 and out["FY2024"].tag == \
        "companyfacts:dei:EntityCommonStockSharesOutstanding"
    assert "FY2025" not in out


def test_fill_from_facts_first_tag_wins_and_falls_through():
    gaap = {"WeightedAverageLimitedPartnershipUnitsOutstandingDiluted": {"units": {"shares": [
                entry("2024-12-31", 10e6, "2025-02-20", start="2024-01-01")]}},
            "WeightedAverageNumberOfDilutedSharesOutstanding": {"units": {"shares": [
                entry("2023-12-31", 7e6, "2024-02-20", start="2023-01-01"),
                entry("2024-12-31", 99e6, "2025-02-20", start="2024-01-01")]}}}
    facts = {"facts": {"us-gaap": gaap}}
    m = mp(DilutedUnits={"FY2023": None, "FY2024": None})
    out = fill_from_facts(m, facts, "DilutedUnits",
                          ["WeightedAverageLimitedPartnershipUnitsOutstandingDiluted",
                           "WeightedAverageNumberOfDilutedSharesOutstanding"], "shares")
    assert out["FY2024"].value == 10.0           # first tag has the year: it wins
    assert out["FY2024"].tag == "companyfacts:WeightedAverageLimitedPartnershipUnitsOutstandingDiluted"
    assert out["FY2023"].value == 7.0            # first tag lacks the year: next tag used


def test_cash_roll_forward_skips_when_both_ends_share_one_row():
    from dataclasses import replace
    m = mp(CFBeginningCash={"FY2024": 15.0}, NetChangeInCash={"FY2024": -70.0},
           CFEndingCash={"FY2024": 15.0})
    for c in ("CFBeginningCash", "CFEndingCash"):
        m[c]["FY2024"] = replace(m[c]["FY2024"], row_key="us-gaap_Cash")
    c = result(run_checks({}, m, {}), "Cash roll-forward")
    assert c.status == "SKIP" and c.note == "beginning and ending cash share one row"


def test_cash_roll_opening_is_prior_year_ending_cash():
    # MPLX-style: the "beginning" row carries end-of-period values in every year.
    years = ("FY2023", "FY2024", "FY2025")
    m = mp(CFBeginningCash=dict(zip(years, (9.0, 85.0, 15.0))),        # = ending (wrong)
           NetChangeInCash=dict(zip(years, (-230.0, 76.0, -70.0))),
           CFEndingCash=dict(zip(years, (9.0, 85.0, 15.0))))
    res = run_checks({}, m, {})
    assert result(res, "Cash roll-forward", "FY2024").status == "PASS"   # 9 + 76 = 85
    assert result(res, "Cash roll-forward", "FY2025").status == "PASS"   # 85 - 70 = 15
    first = result(res, "Cash roll-forward", "FY2023")                   # no prior year:
    assert first.status == "FAIL" and first.lhs == 9.0 - 230.0           # beginning row used


def test_cash_roll_genuine_mismatch_in_year_two_still_fails():
    years = ("FY2023", "FY2024", "FY2025")
    m = mp(CFBeginningCash=dict(zip(years, (100.0, 125.0, 150.0))),
           NetChangeInCash=dict(zip(years, (25.0, 40.0, 10.0))),
           CFEndingCash=dict(zip(years, (125.0, 150.0, 160.0))))
    res = run_checks({}, m, {})
    assert result(res, "Cash roll-forward", "FY2023").status == "PASS"
    two = result(res, "Cash roll-forward", "FY2024")                     # 125 + 40 != 150
    assert two.status == "FAIL" and (two.lhs, two.rhs) == (165.0, 150.0)
    assert result(res, "Cash roll-forward", "FY2025").status == "PASS"   # 150 + 10 = 160


def test_cash_roll_basis_change_between_source_filings_is_warn_not_fail():
    # FY2024's source filing adopted restricted cash (ASU 2016-18): its own opening (110)
    # ties, the prior year's cash-only close (100) does not.
    m = mp(CFBeginningCash={"FY2023": 80.0, "FY2024": 110.0},
           NetChangeInCash={"FY2023": 20.0, "FY2024": 15.0},
           CFEndingCash={"FY2023": 100.0, "FY2024": 125.0})
    c = result(run_checks({}, m, {}), "Cash roll-forward", "FY2024")
    assert c.status == "WARN" and "cash basis changed" in c.note


def test_cash_roll_prior_close_read_from_this_years_ending_cash_row():
    # MPLX FY2017: FY2016's own close is cash-only (234, FY2017 10-K); FY2017's ending-cash row
    # is restricted-cash basis and carries FY2016 = 239 as a comparative. The broken
    # "beginning" row (= ending, 9) cannot be used. 239 - 230 = 9 ties.
    from dataclasses import replace
    key = "us-gaap_CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents|end"
    m = mp(CFBeginningCash={"FY2023": 43.0, "FY2024": 9.0},
           NetChangeInCash={"FY2023": 191.0, "FY2024": -230.0},
           CFEndingCash={"FY2023": 234.0, "FY2024": 9.0})
    m["CFEndingCash"]["FY2024"] = replace(m["CFEndingCash"]["FY2024"], row_key=key)
    cf = stmt("CF", [mrow("Cash end", {"FY2023": 239.0, "FY2024": 9.0}, key=key)],
              years=("FY2023", "FY2024"))
    c = result(run_checks({"CF": cf}, m, {}), "Cash roll-forward", "FY2024")
    assert c.status == "PASS" and c.lhs == 9.0


def test_shared_row_skip_only_without_prior_close():
    # Later years are still checked against the prior close when both ends share one row.
    from dataclasses import replace
    m = mp(CFBeginningCash={"FY2023": 50.0, "FY2024": 20.0},
           NetChangeInCash={"FY2023": -30.0, "FY2024": 5.0},
           CFEndingCash={"FY2023": 20.0, "FY2024": 25.0})
    for c in ("CFBeginningCash", "CFEndingCash"):
        for fy in ("FY2023", "FY2024"):
            m[c][fy] = replace(m[c][fy], row_key="us-gaap_Cash")
    res = run_checks({}, m, {})
    assert result(res, "Cash roll-forward", "FY2023").status == "SKIP"     # first year
    assert result(res, "Cash roll-forward", "FY2024").status == "PASS"     # 20 + 5 = 25
    m["CFEndingCash"]["FY2024"] = replace(m["CFEndingCash"]["FY2024"], value=40.0)
    assert result(run_checks({}, m, {}), "Cash roll-forward", "FY2024").status == "FAIL"


# ---- quarterly checks (periods given) ----------------------------------------------------
from sec_model.types import Period  # noqa: E402

_E = {1: date(2025, 3, 31), 2: date(2025, 6, 30), 3: date(2025, 9, 30)}
Q_PERIODS = ([Period(date(2024, 12, 31), 12, "FY2024", "annual", 2024, None),
              Period(date(2025, 12, 31), 12, "FY2025", "annual", 2025, None)]
             + [p for q in (1, 2, 3) for p in (
                 Period(_E[q], 3, f"FY2025 Q{q}", "quarter", 2025, q,
                        fallback_recipe=(("minus", f"FY2025 {3 * q}M", f"FY2025 {3 * q - 3}M")
                                         if q > 1 else ("copy", "FY2025 3M"))),
                 Period(_E[q], 3 * q, f"FY2025 {3 * q}M", "ytd", 2025, q))]
             + [Period(date(2025, 12, 31), 3, "FY2025 Q4*", "derived_q", 2025, 4,
                       recipe=("minus", "FY2025", "FY2025 9M"))])


def by_note(results, name, fy, prefix):
    hits = [r for r in results if r.name == name and r.fy == fy and r.note.startswith(prefix)]
    assert len(hits) == 1, [(r.name, r.fy, r.note) for r in results if r.name == name]
    return hits[0]


def test_periods_none_and_annual_periods_give_identical_results():
    m = mp(TotalAssets={"FY2024": 10.0, "FY2025": 12.0},
           LiabilitiesAndEquity={"FY2024": 10.0, "FY2025": 12.0},
           CFBeginningCash={"FY2025": 5.0}, NetChangeInCash={"FY2025": 1.0},
           CFEndingCash={"FY2024": 5.0, "FY2025": 6.0})
    st = {"BS": stmt("BS", [mrow("Total assets", {"FY2024": 10.0, "FY2025": 12.0}, indent=0)],
                     years=("FY2024", "FY2025"))}
    assert run_checks(st, m, {}) == run_checks(st, m, {}, periods=Q_PERIODS[:2])


def test_quarterly_labels_do_not_join_the_annual_checks():
    m = mp(TotalAssets={"FY2025": 12.0, "FY2025 9M": 11.0},
           LiabilitiesAndEquity={"FY2025": 12.0, "FY2025 9M": 11.0})
    res = run_checks({}, m, {}, periods=Q_PERIODS)
    assert not [r for r in res if r.fy == "FY2025 9M" and r.name.startswith("API")]
    assert not [r for r in res if r.fy == "FY2025 Q3" and r.name.startswith("Coverage")]
    assert result(res, "BS balances", "FY2025").status == "PASS"


def test_ytd_period_runs_bs_ni_tie_and_cash_roll_on_the_ytd_column():
    m = mp(TotalAssets={"FY2025 9M": 500.0}, LiabilitiesAndEquity={"FY2025 9M": 500.0},
           NetIncome={"FY2025 9M": 30.0}, CFNetIncome={"FY2025 9M": 30.0},
           CFBeginningCash={"FY2025 9M": 100.0}, NetChangeInCash={"FY2025 9M": 25.0},
           CFEndingCash={"FY2024": 100.0, "FY2025 9M": 125.0})
    res = run_checks({}, m, {}, periods=Q_PERIODS)
    assert result(res, "BS balances", "FY2025 9M").status == "PASS"
    assert result(res, "NI ties IS=CF", "FY2025 9M").status == "PASS"
    roll = result(res, "Cash roll-forward", "FY2025 9M")
    assert roll.status == "PASS" and roll.note == "opening = FY2024 ending cash"
    m["CFNetIncome"]["FY2025 9M"] = cv("CFNetIncome", "FY2025 9M", 20.0)
    m["CFEndingCash"]["FY2025 9M"] = cv("CFEndingCash", "FY2025 9M", 140.0)
    res = run_checks({}, m, {}, periods=Q_PERIODS)
    assert result(res, "NI ties IS=CF", "FY2025 9M").status == "FAIL"
    assert result(res, "Cash roll-forward", "FY2025 9M").status == "FAIL"
    assert result(res, "BS balances", "FY2025 6M").status == "SKIP"


def test_quarter_period_runs_bs_balances_only():
    m = mp(TotalAssets={"FY2025 Q3": 500.0}, LiabilitiesAndEquity={"FY2025 Q3": 540.0},
           NetIncome={"FY2025 Q3": 10.0}, CFNetIncome={"FY2025 Q3": 99.0})
    res = run_checks({}, m, {}, periods=Q_PERIODS)
    assert result(res, "BS balances", "FY2025 Q3").status == "FAIL"
    assert not [r for r in res if r.fy == "FY2025 Q3"
                and r.name in ("NI ties IS=CF", "Cash roll-forward", "CF cash vs BS cash")]


def test_ytd_equals_sum_of_quarters_pass_warn_skip():
    name = "YTD = sum of quarters"
    m = mp(Revenue={"FY2025 Q1": 100.0, "FY2025 Q2": 100.0, "FY2025 Q3": 100.0,
                    "FY2025 9M": 300.4},
           NetIncome={"FY2025 Q1": 9.0, "FY2025 Q2": 10.0, "FY2025 Q3": 11.0, "FY2025 9M": 35.0})
    res = run_checks({}, m, {}, periods=Q_PERIODS)
    rev = by_note(res, name, "FY2025 9M", "Revenue")
    assert rev.status == "PASS" and (rev.lhs, rev.rhs) == (300.4, 300.0)
    ni = by_note(res, name, "FY2025 9M", "NetIncome")
    assert ni.status == "WARN" and (ni.lhs, ni.rhs) == (35.0, 30.0)
    m["NetIncome"]["FY2025 Q2"] = cv("NetIncome", "FY2025 Q2", None)
    ni = by_note(run_checks({}, m, {}, periods=Q_PERIODS), name, "FY2025 9M", "NetIncome")
    assert ni.status == "SKIP" and "FY2025 Q2" in ni.note
    # A fiscal year without all of Q1..Q3 gets no result at all.
    res = run_checks({}, m, {}, periods=[p for p in Q_PERIODS if p.label != "FY2025 Q1"])
    assert not [r for r in res if r.name == name]


def _focus2_mapping(extra):
    # Merged IS shaped like a 10-K + three 10-Qs; Q4* is derived (FY - 9M) then resolved.
    from sec_model.derive import fill_derived
    from sec_model.mapping import resolve
    rev = {"FY2025": 400.0 + extra, "FY2025 Q1": 100.0, "FY2025 3M": 100.0,
           "FY2025 Q2": 100.0, "FY2025 6M": 200.0, "FY2025 Q3": 100.0, "FY2025 9M": 300.0,
           "FY2025 Q4*": None}
    is_ = MergedStatement(stype="IS", currency="USD", fy_labels=["FY2024", "FY2025"],
                          fy_ends={p.label: p.end for p in Q_PERIODS[:2]},
                          rows=[mrow("Revenues", rev, indent=0, key="us-gaap_Revenues")],
                          sources={}, periods=list(Q_PERIODS))
    return resolve({"IS": fill_derived(is_)})


def test_derived_q4_revenue_three_times_the_quarters_warns():
    # Review Focus 2: FY 600 - 9M 300 = Q4 300 = 3 x the 100 quarters.
    name = "Derived Q4 outlier"
    c = result(run_checks({}, _focus2_mapping(200.0), {}, periods=Q_PERIODS), name, "FY2025 Q4*")
    assert c.status == "WARN" and (c.lhs, c.rhs) == (300.0, 200.0)
    c = result(run_checks({}, _focus2_mapping(0.0), {}, periods=Q_PERIODS), name, "FY2025 Q4*")
    assert c.status == "PASS" and (c.lhs, c.rhs) == (100.0, 200.0)
    m = _focus2_mapping(0.0)
    m["Revenue"]["FY2025 Q2"] = cv("Revenue", "FY2025 Q2", None)
    c = result(run_checks({}, m, {}, periods=Q_PERIODS), name, "FY2025 Q4*")
    assert c.status == "SKIP" and "FY2025 Q2" in c.note


def test_discrete_quarter_cash_roll_pass_warn_skip():
    name = "Cash roll-forward (discrete quarter)"
    m = mp(CFEndingCash={"FY2024": 100.0, "FY2025 3M": 110.0, "FY2025 6M": 130.0,
                         "FY2025 9M": 125.0, "FY2025": 150.0},
           NetChangeInCash={"FY2025 Q1": 10.0, "FY2025 Q2": 20.0, "FY2025 Q3": -5.0,
                            "FY2025 Q4*": 25.0})
    res = run_checks({}, m, {}, periods=Q_PERIODS)
    for q in ("FY2025 Q1", "FY2025 Q2", "FY2025 Q3", "FY2025 Q4*"):
        assert result(res, name, q).status == "PASS", q
    q3 = result(res, name, "FY2025 Q3")
    assert (q3.lhs, q3.rhs) == (125.0, 125.0)
    assert q3.note == "opening = FY2025 6M ending cash; closing = FY2025 9M ending cash"
    m["NetChangeInCash"]["FY2025 Q3"] = cv("NetChangeInCash", "FY2025 Q3", -15.0)
    assert result(run_checks({}, m, {}, periods=Q_PERIODS), name, "FY2025 Q3").status == "WARN"
    del m["CFEndingCash"]["FY2025 6M"]
    c = result(run_checks({}, m, {}, periods=Q_PERIODS), name, "FY2025 Q3")
    assert c.status == "SKIP" and "FY2025 6M" in c.note
