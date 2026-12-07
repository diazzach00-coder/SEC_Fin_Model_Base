from datetime import date

from sec_model.periods import (annual_periods, fiscal_quarter, quarterly_periods,
                               select_periods)
from sec_model.types import Filing


def test_fiscal_quarter_december_fye():
    assert fiscal_quarter(date(2026, 9, 30), 12, 31) == (2026, 3)
    assert fiscal_quarter(date(2026, 3, 31), 12, 31) == (2026, 1)
    assert fiscal_quarter(date(2025, 12, 31), 12, 31) == (2025, 4)


def test_fiscal_quarter_may_fye():
    assert fiscal_quarter(date(2026, 2, 28), 5, 31) == (2026, 3)
    assert fiscal_quarter(date(2025, 8, 31), 5, 31) == (2026, 1)
    assert fiscal_quarter(date(2025, 11, 30), 5, 31) == (2026, 2)


def test_fiscal_quarter_53_week():
    assert fiscal_quarter(date(2026, 1, 2), 12, 31) == (2025, 4)
    assert fiscal_quarter(date(2025, 9, 27), 12, 31) == (2025, 3)
    assert fiscal_quarter(date(2025, 6, 28), 12, 31) == (2025, 2)
    assert fiscal_quarter(date(2025, 3, 29), 12, 31) == (2025, 1)


def q(acc, report, form="10-Q"):
    return Filing(cik=1, accession=acc, form=form, filing_date=report,
                  report_date=report, primary_doc="a.htm")


def test_quarterly_periods_labels_and_recipes():
    annual = annual_periods(["FY2024", "FY2025"], {"FY2024": date(2024, 12, 31),
                                                   "FY2025": date(2025, 12, 31)})
    assert [(p.label, p.kind, p.months, p.recipe) for p in annual] == [
        ("FY2024", "annual", 12, None), ("FY2025", "annual", 12, None)]
    tenq = [q("a", date(2025, 3, 31)), q("b", date(2025, 6, 30)), q("c", date(2025, 9, 30)),
            q("d", date(2026, 3, 31)), q("e", date(2026, 6, 30)), q("f", date(2026, 9, 30)),
            q("g", date(2025, 9, 30), "10-Q/A"),
            q("h", date(2024, 3, 31)), q("i", date(2024, 9, 30))]  # FY2024 outside window
    ps = quarterly_periods(tenq, annual, 12, 31, q_years=1)
    # window: fy > 2025 - 1 -> FY2025 and later
    assert [p.label for p in ps] == [
        "FY2025 Q1", "FY2025 3M", "FY2025 Q2", "FY2025 6M", "FY2025 Q3", "FY2025 9M",
        "FY2025 Q4*",
        "FY2026 Q1", "FY2026 3M", "FY2026 Q2", "FY2026 6M", "FY2026 Q3", "FY2026 9M",
        "LTM FY2026 Q3"]
    by = {p.label: p for p in ps}
    assert by["FY2025 Q4*"].recipe == ("minus", "FY2025", "FY2025 9M")
    assert by["FY2025 Q4*"].kind == "derived_q" and by["FY2025 Q4*"].end == date(2025, 12, 31)
    assert by["FY2025 Q4*"].is_derived and by["FY2025 Q4*"].months == 3
    assert by["FY2026 Q3"].fallback_recipe == ("minus", "FY2026 9M", "FY2026 6M")
    assert by["FY2026 Q2"].fallback_recipe == ("minus", "FY2026 6M", "FY2026 3M")
    assert by["FY2026 Q1"].fallback_recipe == ("copy", "FY2026 3M")
    assert (by["FY2026 9M"].kind, by["FY2026 9M"].months, by["FY2026 9M"].q) == ("ytd", 9, 3)
    assert (by["FY2026 Q3"].kind, by["FY2026 Q3"].months) == ("quarter", 3)
    ltm = by["LTM FY2026 Q3"]
    assert ltm.recipe == ("ltm", "FY2025", "FY2026 9M", "FY2025 9M")
    assert (ltm.kind, ltm.months, ltm.end, ltm.q, ltm.fy) == ("ltm", 12, date(2026, 9, 30), 3, 2026)
    assert ltm.is_derived
    assert [p.label for p in select_periods(annual, ps)][:3] == ["FY2024", "FY2025", "FY2025 Q1"]


def test_no_q4_without_q3_and_no_ltm_without_prior_year():
    annual = annual_periods(["FY2025"], {"FY2025": date(2025, 12, 31)})
    ps = quarterly_periods([q("a", date(2025, 3, 31)), q("b", date(2025, 6, 30))],
                           annual, 12, 31, q_years=3)
    assert [p.label for p in ps] == ["FY2025 Q1", "FY2025 3M", "FY2025 Q2", "FY2025 6M"]


def _ann(*years):
    return annual_periods([f"FY{y}" for y in years], {f"FY{y}": date(y, 12, 31) for y in years})


def test_ltm_only_when_latest_quarter_after_latest_annual():
    base = [q("a", date(2024, 3, 31)), q("b", date(2024, 6, 30)), q("c", date(2024, 9, 30)),
            q("d", date(2025, 3, 31)), q("e", date(2025, 6, 30)), q("f", date(2025, 9, 30))]
    ps = quarterly_periods(base, _ann(2024, 2025), 12, 31, q_years=3)
    assert not any(p.kind == "ltm" for p in ps)
    ps = quarterly_periods(base + [q("g", date(2026, 3, 31))], _ann(2024, 2025), 12, 31, q_years=3)
    assert ps[-1].label == "LTM FY2026 Q1"
    assert ps[-1].recipe == ("ltm", "FY2025", "FY2026 3M", "FY2025 3M")


def test_no_q4_when_annual_missing():
    tenq = [q("a", date(2026, 3, 31)), q("b", date(2026, 6, 30)), q("c", date(2026, 9, 30))]
    ps = quarterly_periods(tenq, _ann(2025), 12, 31, q_years=3)
    assert not any(p.kind == "derived_q" for p in ps)


def test_10q_amendment_replaces_slot():
    tenq = [q("a", date(2025, 3, 31)), q("a2", date(2025, 4, 1), "10-Q/A")]
    ps = quarterly_periods(tenq, _ann(2024), 12, 31, q_years=3)
    assert [(p.label, p.end) for p in ps if p.kind == "quarter"] == [("FY2025 Q1", date(2025, 4, 1))]


def test_select_periods_drops_duplicate_label():
    ann = _ann(2025)
    assert [p.label for p in select_periods(ann, ann + ann)] == ["FY2025"]


def test_covered_periods_drops_quarters_no_income_statement_column_covers():
    # FY2026 Q1-Q3 10-Qs are on file but only the Q3 one (with its 9M comparatives) was
    # parsed: Q1/Q2 and their ytd periods go, Q3/9M stay, Q4* needs its 9M, LTM its parts.
    from sec_model.periods import covered_periods
    from sec_model.types import Column, ParsedStatement
    annual = annual_periods(["FY2024", "FY2025"],
                            {"FY2024": date(2024, 12, 31), "FY2025": date(2025, 12, 31)})
    tenq = [q("a", date(2025, 9, 30)), q("b", date(2026, 3, 31)), q("c", date(2026, 6, 30)),
            q("d", date(2026, 9, 30))]
    quarterly = quarterly_periods(tenq, annual, 12, 31, 2)
    assert [p.label for p in quarterly] == [
        "FY2025 Q3", "FY2025 9M", "FY2025 Q4*", "FY2026 Q1", "FY2026 3M", "FY2026 Q2",
        "FY2026 6M", "FY2026 Q3", "FY2026 9M", "LTM FY2026 Q3"]

    def ps(cols):
        return ParsedStatement("IS", "t", "USD", 1, 1, [Column(e, m, "") for e, m in cols],
                               [], "u")
    k = ps([(date(2025, 12, 31), 12), (date(2024, 12, 31), 12)])
    q3 = ps([(date(2026, 9, 30), 3), (date(2025, 9, 30), 3), (date(2026, 9, 30), 9),
             (date(2025, 9, 30), 9)])
    kept = covered_periods(quarterly, [k, q3])
    assert [p.label for p in kept] == ["FY2025 Q3", "FY2025 9M", "FY2025 Q4*", "FY2026 Q3",
                                       "FY2026 9M", "LTM FY2026 Q3"]
    # A filer with 9M-only income statements (no 3-month column) keeps the quarter: it is
    # derived from the year-to-date columns.
    ytd_only = ps([(date(2026, 9, 30), 9), (date(2025, 9, 30), 9)])
    assert "FY2026 Q3" in [p.label for p in covered_periods(quarterly, [k, ytd_only])]
    # Without the 10-K the Q4* and the LTM have no FY2025 component.
    assert [p.label for p in covered_periods(quarterly, [q3])] == ["FY2025 Q3", "FY2025 9M",
                                                                   "FY2026 Q3", "FY2026 9M"]


def test_quarterly_slots_newest_filed_first_and_amendment_shares_the_slot():
    from sec_model.periods import quarterly_slots
    annual = annual_periods(["FY2025"], {"FY2025": date(2025, 12, 31)})
    orig = Filing(1, "0000000001-26-000039", "10-Q", date(2026, 11, 4), date(2026, 9, 30), "a.htm")
    amend = Filing(1, "0000000001-26-000045", "10-Q/A", date(2026, 11, 20), date(2026, 9, 30), "b.htm")
    q2 = Filing(1, "0000000001-26-000030", "10-Q", date(2026, 8, 5), date(2026, 6, 30), "c.htm")
    slots = quarterly_slots([orig, q2, amend], annual, 12, 31, 3)
    assert list(slots) == [(2026, 2), (2026, 3)]
    assert [f.accession for f in slots[(2026, 3)]] == [amend.accession, orig.accession]
