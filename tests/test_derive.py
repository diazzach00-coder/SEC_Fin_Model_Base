from datetime import date
from pathlib import Path

import pytest

from sec_model.derive import fill_derived
from sec_model.merge import designated_suppliers, merge_statements
from sec_model.periods import annual_periods, quarterly_periods, select_periods
from sec_model.rfile import parse_rfile
from sec_model.types import (Column, Filing, MergedRow, MergedStatement, ParsedStatement,
                             Period, Row, SourceRec)

FYE_24, FYE_25 = date(2024, 12, 31), date(2025, 12, 31)
FY_ENDS = {"FY2024": FYE_24, "FY2025": FYE_25}
REV, NI, SH = "us-gaap_Revenues", "us-gaap_NetIncomeLoss", "us-gaap_WeightedAverageNumberOfDilutedSharesOutstanding"


def kfiling(year, accession=None):
    return Filing(cik=1, accession=accession or f"K-{year}", form="10-K",
                  filing_date=date(year + 1, 2, 20), report_date=date(year, 12, 31),
                  primary_doc="k.htm")


def qfiling(year, month, accession=None, day=30):
    end = date(year, month, day)
    return Filing(cik=1, accession=accession or f"Q-{year}-{month:02d}", form="10-Q",
                  filing_date=date(year, month + 1, 28), report_date=end, primary_doc="q.htm")


def row(key, label, values, unit="money", abstract=False):
    return Row(key=key, tag=key.split("|")[0], label=label, indent=0, is_abstract=abstract,
               unit=unit, values=values)


def parsed(stype, columns, rows):
    return ParsedStatement(stype=stype, title=f"{stype} - USD ($) $ in Millions", currency="USD",
                           money_scale=1, share_scale=1,
                           columns=[Column(end=e, months=m, label="") for e, m in columns],
                           rows=rows, source_url=f"http://r/{stype}")


def by_label(stmt, key):
    return next(r for r in stmt.rows if r.key == key).values


# ---- Review Focus 1: 3M IS read directly; CF Q3 = 9M - 6M across two filings ------------
def _focus1():
    k25 = kfiling(2025)
    q2, q3 = qfiling(2026, 6), qfiling(2026, 9)
    annual = annual_periods(["FY2025"], {"FY2025": FYE_25})
    periods = select_periods(annual, quarterly_periods([q2, q3], annual, 12, 31, 2))
    e2, e3 = date(2026, 6, 30), date(2026, 9, 30)
    is_k = parsed("IS", [(FYE_25, 12)], [row(REV, "Revenues", [400.0])])
    # Q2 10-Q: 3M and 6M IS columns; CF 6M only.  Q3 10-Q: 3M and 9M IS columns; CF 9M only.
    is_q2 = parsed("IS", [(e2, 3), (e2, 6)], [row(REV, "Revenues", [105.0, 205.0])])
    is_q3 = parsed("IS", [(e3, 3), (e3, 9)], [row(REV, "Revenues", [112.0, 320.0])])
    cf_k = parsed("CF", [(FYE_25, 12)], [row("Abs", "Operating", [None], "other", True),
                                         row("OCF", "Operating cash flow", [900.0])])
    cf_q2 = parsed("CF", [(e2, 6)], [row("Abs", "Operating", [None], "other", True),
                                     row("OCF", "Operating cash flow", [410.0])])
    cf_q3 = parsed("CF", [(e3, 9)], [row("Abs", "Operating", [None], "other", True),
                                     row("OCF", "Operating cash flow", [640.0])])
    is_m = merge_statements([(k25, is_k), (q2, is_q2), (q3, is_q3)], periods)
    cf_m = merge_statements([(k25, cf_k), (q2, cf_q2), (q3, cf_q3)], periods)
    return periods, q2, q3, is_m, cf_m


def test_focus1_quarter_is_reads_3m_column_and_cf_quarter_is_ytd_difference():
    periods, q2, q3, is_m, cf_m = _focus1()
    assert [p.label for p in periods] == ["FY2025", "FY2026 Q2", "FY2026 6M", "FY2026 Q3",
                                          "FY2026 9M"]
    assert by_label(cf_m, "OCF")["FY2026 Q3"] is None          # nothing filed for 3M CF
    is_d, cf_d = fill_derived(is_m), fill_derived(cf_m)
    rev = by_label(is_d, REV)
    assert rev["FY2026 Q3"] == 112.0 and rev["FY2026 Q2"] == 105.0   # filed 3M, not 9M - 6M
    assert is_d.sources["FY2026 Q3"].accession == q3.accession       # reported, untouched
    assert is_d.sources["FY2026 Q3"].form == "10-Q"
    ocf = by_label(cf_d, "OCF")
    assert ocf["FY2026 Q3"] == 640.0 - 410.0
    assert ocf["FY2026 Q2"] is None                                  # no 3M ytd to subtract
    assert by_label(cf_d, "Abs")["FY2026 Q3"] is None                # abstract stays None
    src = cf_d.sources["FY2026 Q3"]
    assert src.accession == f"{q3.accession}+{q2.accession}"        # 9M filing + 6M filing
    assert src.form == "derived" and src.r_url == ""
    assert src.filing_date == max(q2.filing_date, q3.filing_date)
    assert src.scale_text == "derived: FY2026 9M − FY2026 6M"
    assert "FY2026 Q2" not in cf_d.sources


def test_fill_derived_does_not_mutate_its_input():
    _, _, _, _, cf_m = _focus1()
    fill_derived(cf_m)
    assert by_label(cf_m, "OCF")["FY2026 Q3"] is None
    assert "FY2026 Q3" not in cf_m.sources


# ---- hand-built merged statements shaped like OKE_10Q (Q1..Q3 + 9M + FY) ---------------
Q1, Q2, Q3 = date(2025, 3, 31), date(2025, 6, 30), date(2025, 9, 30)
P = {
    "FY2024": Period(FYE_24, 12, "FY2024", "annual", 2024, None),
    "FY2025": Period(FYE_25, 12, "FY2025", "annual", 2025, None),
    "FY2025 Q1": Period(Q1, 3, "FY2025 Q1", "quarter", 2025, 1),
    "FY2025 3M": Period(Q1, 3, "FY2025 3M", "ytd", 2025, 1),
    "FY2025 Q2": Period(Q2, 3, "FY2025 Q2", "quarter", 2025, 2,
                        fallback_recipe=("minus", "FY2025 6M", "FY2025 3M")),
    "FY2025 6M": Period(Q2, 6, "FY2025 6M", "ytd", 2025, 2),
    "FY2025 Q3": Period(Q3, 3, "FY2025 Q3", "quarter", 2025, 3,
                        fallback_recipe=("minus", "FY2025 9M", "FY2025 6M")),
    "FY2025 9M": Period(Q3, 9, "FY2025 9M", "ytd", 2025, 3),
    "FY2025 Q4*": Period(FYE_25, 3, "FY2025 Q4*", "derived_q", 2025, 4,
                         recipe=("minus", "FY2025", "FY2025 9M")),
}


def src(acc, d):
    return SourceRec(accession=acc, form="10-K" if acc.startswith("K") else "10-Q",
                     filing_date=d, r_url="http://r/x", scale_text="$ in Millions")


def mrow(key, values, unit="money", abstract=False, label=None):
    return MergedRow(key=key, tag=key, label=label or key, indent=0, is_abstract=abstract,
                     unit=unit, values=values, still_reported=True)


def mstmt(stype, rows, periods, sources):
    return MergedStatement(stype=stype, currency="USD",
                           fy_labels=[p.label for p in periods if p.kind == "annual"],
                           fy_ends={p.label: p.end for p in periods if p.kind == "annual"},
                           rows=rows, sources=sources, periods=list(periods))


SOURCES_2025 = {"FY2025": src("K-2025", date(2026, 2, 20)),
                "FY2025 Q1": src("Q-1", date(2025, 4, 30)),
                "FY2025 3M": src("Q-1", date(2025, 4, 30)),
                "FY2025 Q2": src("Q-2", date(2025, 7, 30)),
                "FY2025 6M": src("Q-2", date(2025, 7, 30)),
                "FY2025 Q3": src("Q-3", date(2025, 10, 30)),
                "FY2025 9M": src("Q-3", date(2025, 10, 30))}
YEAR_2025 = [P[k] for k in ("FY2025", "FY2025 Q1", "FY2025 3M", "FY2025 Q2", "FY2025 6M",
                            "FY2025 Q3", "FY2025 9M", "FY2025 Q4*")]


def is_2025(q4_revenue_extra=0.0):
    fy_rev = 400.0 + q4_revenue_extra
    return mstmt("IS", [
        mrow("Abs", dict.fromkeys(P, None), unit="other", abstract=True),
        mrow(REV, {"FY2025": fy_rev, "FY2025 Q1": 100.0, "FY2025 3M": 100.0, "FY2025 Q2": 100.0,
                   "FY2025 6M": 200.0, "FY2025 Q3": 100.0, "FY2025 9M": 300.0,
                   "FY2025 Q4*": None}, label="Revenues"),
        mrow(NI, {"FY2025": 40.0, "FY2025 Q1": 9.0, "FY2025 3M": 9.0, "FY2025 Q2": 10.0,
                  "FY2025 6M": 19.0, "FY2025 Q3": 11.0, "FY2025 9M": 30.0, "FY2025 Q4*": None},
             label="Net income"),
        mrow(SH, {"FY2025": 600.0, "FY2025 Q1": 598.0, "FY2025 3M": 598.0, "FY2025 Q2": 600.0,
                  "FY2025 6M": 599.0, "FY2025 Q3": 601.0, "FY2025 9M": 600.0,
                  "FY2025 Q4*": None}, unit="shares", label="Diluted units"),
    ], YEAR_2025, dict(SOURCES_2025))


def test_focus2_q4_is_fy_minus_9m_for_every_money_row():
    d = fill_derived(is_2025())
    assert by_label(d, REV)["FY2025 Q4*"] == 400.0 - 300.0
    assert by_label(d, NI)["FY2025 Q4*"] == 40.0 - 30.0
    assert by_label(d, "Abs")["FY2025 Q4*"] is None
    s = d.sources["FY2025 Q4*"]
    assert (s.accession, s.form) == ("K-2025+Q-3", "derived")
    assert s.filing_date == date(2026, 2, 20)
    assert s.scale_text == "derived: FY2025 − FY2025 9M"


def test_non_additive_rows_are_not_subtracted():
    # A weighted-average unit count or per-unit figure is not additive: FY - 9M is no Q4.
    d = fill_derived(is_2025())
    assert by_label(d, SH)["FY2025 Q4*"] is None
    assert by_label(d, SH)["FY2025 Q3"] == 601.0                       # filed value kept


def test_cf_quarter_fallbacks_q1_copies_3m_q2_q3_subtract():
    cf = mstmt("CF", [
        mrow("OCF", {"FY2025": 950.0, "FY2025 Q1": None, "FY2025 3M": 200.0, "FY2025 Q2": None,
                     "FY2025 6M": 450.0, "FY2025 Q3": None, "FY2025 9M": 700.0,
                     "FY2025 Q4*": None}),
        mrow("Gone", {"FY2025": 5.0, "FY2025 Q1": None, "FY2025 3M": None, "FY2025 Q2": None,
                      "FY2025 6M": None, "FY2025 Q3": None, "FY2025 9M": 2.0,
                      "FY2025 Q4*": None}),
    ], YEAR_2025, {k: v for k, v in SOURCES_2025.items() if k[-1] not in "123"})
    d = fill_derived(cf)
    ocf = by_label(d, "OCF")
    assert (ocf["FY2025 Q1"], ocf["FY2025 Q2"], ocf["FY2025 Q3"], ocf["FY2025 Q4*"]) == \
        (200.0, 250.0, 250.0, 250.0)
    gone = by_label(d, "Gone")
    assert gone["FY2025 Q3"] is None and gone["FY2025 Q4*"] == 3.0   # missing 6M -> None
    assert d.sources["FY2025 Q1"].accession == "Q-1"
    assert d.sources["FY2025 Q1"].scale_text == "derived: = FY2025 3M"
    assert d.sources["FY2025 Q2"].accession == "Q-2+Q-1"
    assert d.sources["FY2025 Q3"].accession == "Q-3+Q-2"


def test_reported_quarter_value_is_never_overwritten():
    d = fill_derived(is_2025())
    assert by_label(d, REV)["FY2025 Q2"] == 100.0
    assert d.sources["FY2025 Q2"].form == "10-Q"


def test_bs_q4_copies_the_10k_balance_sheet():
    bs = mstmt("BS", [
        mrow("Abs", dict.fromkeys(P, None), unit="other", abstract=True),
        mrow("Assets", {"FY2025": 1000.0, "FY2025 Q1": 900.0, "FY2025 3M": 900.0,
                        "FY2025 Q2": 920.0, "FY2025 6M": 920.0, "FY2025 Q3": 950.0,
                        "FY2025 9M": 950.0, "FY2025 Q4*": None}),
        mrow("Units", {"FY2025": 600.0, "FY2025 9M": 601.0, "FY2025 Q4*": None},
             unit="shares"),
    ], YEAR_2025, dict(SOURCES_2025))
    d = fill_derived(bs)
    assert by_label(d, "Assets")["FY2025 Q4*"] == 1000.0
    assert by_label(d, "Units")["FY2025 Q4*"] == 600.0                 # a copy, not a sum
    assert by_label(d, "Abs")["FY2025 Q4*"] is None
    assert by_label(d, "Assets")["FY2025 Q3"] == 950.0
    s = d.sources["FY2025 Q4*"]
    assert (s.accession, s.form, s.scale_text) == ("K-2025", "derived", "derived: = FY2025")


# ---- LTM ---------------------------------------------------------------------------------
E26 = date(2026, 9, 30)
P_Q3_26 = Period(E26, 3, "FY2026 Q3", "quarter", 2026, 3,
                 fallback_recipe=("minus", "FY2026 9M", "FY2026 6M"))
P_9M_26 = Period(E26, 9, "FY2026 9M", "ytd", 2026, 3)
P_LTM = Period(E26, 12, "LTM FY2026 Q3", "ltm", 2026, 3,
               recipe=("ltm", "FY2025", "FY2026 9M", "FY2025 9M"))
LTM_PERIODS = [P["FY2025"], P["FY2025 9M"], P_Q3_26, P_9M_26, P_LTM]
LTM_SOURCES = {"FY2025": src("K-2025", date(2026, 2, 20)),
               "FY2025 9M": src("Q-3", date(2025, 10, 30)),
               "FY2026 Q3": src("Q-26", date(2026, 10, 30)),
               "FY2026 9M": src("Q-26", date(2026, 10, 30))}


def test_ltm_is_fy_plus_ytd_minus_prior_ytd():
    s = mstmt("IS", [
        mrow(REV, {"FY2025": 400.0, "FY2025 9M": 300.0, "FY2026 Q3": 120.0,
                   "FY2026 9M": 330.0, "LTM FY2026 Q3": None}),
        mrow("Partial", {"FY2025": 4.0, "FY2025 9M": None, "FY2026 Q3": 1.0,
                         "FY2026 9M": 3.0, "LTM FY2026 Q3": None}),
        mrow(SH, {"FY2025": 600.0, "FY2025 9M": 600.0, "FY2026 Q3": 610.0,
                  "FY2026 9M": 605.0, "LTM FY2026 Q3": None}, unit="shares"),
    ], LTM_PERIODS, dict(LTM_SOURCES))
    d = fill_derived(s)
    assert by_label(d, REV)["LTM FY2026 Q3"] == 400.0 + 330.0 - 300.0
    assert by_label(d, "Partial")["LTM FY2026 Q3"] is None
    assert by_label(d, SH)["LTM FY2026 Q3"] is None
    ltm = d.sources["LTM FY2026 Q3"]
    assert ltm.accession == "K-2025+Q-26+Q-3"
    assert ltm.filing_date == date(2026, 10, 30) and ltm.form == "derived"
    assert ltm.scale_text == "derived: FY2025 + FY2026 9M − FY2025 9M"


def test_ltm_balance_sheet_copies_the_latest_quarter():
    s = mstmt("BS", [mrow("Assets", {"FY2025": 1000.0, "FY2025 9M": 950.0,
                                     "FY2026 Q3": 1100.0, "FY2026 9M": 1100.0,
                                     "LTM FY2026 Q3": None})],
              LTM_PERIODS, dict(LTM_SOURCES))
    d = fill_derived(s)
    assert by_label(d, "Assets")["LTM FY2026 Q3"] == 1100.0
    assert d.sources["LTM FY2026 Q3"].accession == "Q-26"
    assert d.sources["LTM FY2026 Q3"].scale_text == "derived: = FY2026 Q3"


def test_no_source_when_a_component_period_has_none():
    s = mstmt("IS", [mrow(REV, {"FY2025": 400.0, "FY2025 9M": None, "FY2026 Q3": 120.0,
                                "FY2026 9M": 330.0, "LTM FY2026 Q3": None})],
              LTM_PERIODS, {k: v for k, v in LTM_SOURCES.items() if k != "FY2025 9M"})
    d = fill_derived(s)
    assert by_label(d, REV)["LTM FY2026 Q3"] is None
    assert "LTM FY2026 Q3" not in d.sources


def test_annual_only_statement_is_unchanged():
    s = mstmt("IS", [mrow(REV, {"FY2024": 1.0, "FY2025": 2.0})],
              [P["FY2024"], P["FY2025"]], {"FY2025": src("K-2025", date(2026, 2, 20))})
    d = fill_derived(s)
    assert d == s


# ---- OKE end to end: 10-K FY2025 + 10-Q FY2026 Q3 fixtures ------------------------------
FIX = Path(__file__).parent / "fixtures"
OKE_REV = "us-gaap_RevenueFromContractWithCustomerExcludingAssessedTax"


def _parse(folder, stype):
    return parse_rfile((FIX / folder / f"{stype}.htm").read_text(encoding="utf-8"), stype,
                       f"http://r/{folder}/{stype}")


def _cell(ps, key, end, months):
    i = next(i for i, c in enumerate(ps.columns) if c.end == end and c.months == months)
    return next(r for r in ps.rows if r.key == key).values[i]


def test_oke_end_to_end_quarter_ltm_and_missing_6m():
    k = Filing(1039684, "0001039684-26-000006", "10-K", date(2026, 2, 24), FYE_25, "k.htm")
    q = Filing(1039684, "0001039684-26-000039", "10-Q", date(2026, 11, 4), E26, "q.htm")
    # Metadata-only FY2025 Q3 10-Q: gives the FY2025 Q3/9M periods (and so the LTM); its
    # statements are not fetched -- the FY2026 10-Q carries the FY2025 9M comparatives.
    q_prior = Filing(1039684, "0001039684-25-000040", "10-Q", date(2025, 11, 5), Q3, "p.htm")
    annual = annual_periods(["FY2024", "FY2025"], FY_ENDS)
    periods = select_periods(annual, quarterly_periods([q_prior, q], annual, 12, 31, 2))
    assert [p.label for p in periods] == ["FY2024", "FY2025", "FY2025 Q3", "FY2025 9M",
                                          "FY2025 Q4*", "FY2026 Q3", "FY2026 9M",
                                          "LTM FY2026 Q3"]
    pk = {st: _parse("OKE", st) for st in ("IS", "BS", "CF")}
    pq = {st: _parse("OKE_10Q", st) for st in ("IS", "BS", "CF")}
    sup = designated_suppliers([(k, pk), (q, pq)], periods=periods)
    stm = {st: fill_derived(merge_statements([(k, pk[st]), (q, pq[st])], periods,
                                             suppliers=sup))
           for st in ("IS", "BS", "CF")}

    rev = by_label(stm["IS"], OKE_REV)
    assert rev["FY2026 Q3"] == 12455.0 == _cell(pq["IS"], OKE_REV, E26, 3)
    fy25 = _cell(pk["IS"], OKE_REV, FYE_25, 12)
    ytd26 = _cell(pq["IS"], OKE_REV, E26, 9)
    ytd25 = _cell(pq["IS"], OKE_REV, Q3, 9)
    assert rev["LTM FY2026 Q3"] == fy25 + ytd26 - ytd25
    assert rev["LTM FY2026 Q3"] == rev["FY2025"] + rev["FY2026 9M"] - rev["FY2025 9M"]
    assert rev["FY2025 Q4*"] == fy25 - ytd25
    assert stm["IS"].sources["LTM FY2026 Q3"].accession == f"{k.accession}+{q.accession}"

    # No 6M ytd anywhere: the FY2026 Q3 cash flow cannot be derived and stays None.
    cf = stm["CF"]
    assert all(r.values["FY2026 Q3"] is None for r in cf.rows)
    assert "FY2026 Q3" not in cf.sources
    da = by_label(cf, "us-gaap_DepreciationDepletionAndAmortization")
    assert da["FY2025 Q4*"] == _cell(pk["CF"], "us-gaap_DepreciationDepletionAndAmortization",
                                     FYE_25, 12) - \
        _cell(pq["CF"], "us-gaap_DepreciationDepletionAndAmortization", Q3, 9)
    # BS: Q4* = the 10-K balance sheet; LTM = the latest quarter's.
    assets = by_label(stm["BS"], "us-gaap_Assets")
    assert assets["FY2025 Q4*"] == assets["FY2025"] == 66641.0
    assert assets["LTM FY2026 Q3"] == assets["FY2026 Q3"] == 74292.0


@pytest.mark.parametrize("recipe", [("plus", "A", "B"), ("ltm", "A")])
def test_unknown_or_malformed_recipe_raises(recipe):
    p = Period(FYE_25, 3, "X", "derived_q", 2025, 4, recipe=recipe)
    s = mstmt("IS", [mrow(REV, {"FY2025": 1.0, "X": None})], [P["FY2025"], p], {})
    with pytest.raises(ValueError):
        fill_derived(s)
