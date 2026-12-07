from datetime import date

import pytest

from sec_model.merge import merge_statements
from sec_model.types import (Column, Filing, ParsedStatement, Row,
                             UserFacingError)

FY_ENDS = {"FY2023": date(2023, 12, 31), "FY2024": date(2024, 12, 31),
           "FY2025": date(2025, 12, 31)}


def filing(year, accession=None, filing_date=None, form="10-K"):
    return Filing(cik=1, accession=accession or f"0000000001-{year % 100}-000001",
                  form=form, filing_date=filing_date or date(year + 1, 2, 20),
                  report_date=date(year, 12, 31), primary_doc="x.htm")


def row(key, label, values, **kw):
    return Row(key=key, tag=key.split("|")[0], label=label, indent=kw.get("indent", 0),
               is_abstract=kw.get("is_abstract", False), unit=kw.get("unit", "money"),
               values=values)


def stmt(columns, rows, stype="IS", currency="USD", url="http://r/R4.htm"):
    return ParsedStatement(stype=stype, title="CONSOLIDATED STATEMENTS - USD ($) $ in Millions",
                           currency=currency, money_scale=1, share_scale=1,
                           columns=[Column(end=e, months=m, label="") for e, m in columns],
                           rows=rows, source_url=url)


def cols(*years, months=12):
    return [(date(y, 12, 31), months) for y in years]


def test_restated_value_from_newest_filing_wins():
    old = stmt(cols(2024, 2023), [row("us-gaap_Revenues", "Revenues", [100.0, 90.0])])
    new = stmt(cols(2025, 2024, 2023), [row("us-gaap_Revenues", "Revenues", [120.0, 105.0, 95.0])])
    m = merge_statements([(filing(2024), old), (filing(2025), new)],
                         ["FY2023", "FY2024", "FY2025"], FY_ENDS)
    assert len(m.rows) == 1
    assert m.rows[0].values == {"FY2023": 95.0, "FY2024": 105.0, "FY2025": 120.0}
    assert m.rows[0].still_reported is True


def test_label_change_same_tag_is_one_row():
    old = stmt(cols(2024), [row("us-gaap_Revenues", "Revenues", [100.0])])
    new = stmt(cols(2025), [row("us-gaap_Revenues", "Total revenues", [120.0])])
    m = merge_statements([(filing(2024), old), (filing(2025), new)],
                         ["FY2024", "FY2025"], FY_ENDS)
    assert len(m.rows) == 1
    assert m.rows[0].label == "Total revenues"
    assert m.rows[0].values == {"FY2024": 100.0, "FY2025": 120.0}


def test_dropped_row_inserted_after_predecessor_and_flagged():
    old = stmt(cols(2024), [row("A", "A", [1.0]), row("B", "B", [2.0]), row("C", "C", [3.0])])
    new = stmt(cols(2025), [row("A", "A", [10.0]), row("C", "C", [30.0])])
    m = merge_statements([(filing(2024), old), (filing(2025), new)],
                         ["FY2024", "FY2025"], FY_ENDS)
    assert [r.key for r in m.rows] == ["A", "B", "C"]
    b = m.rows[1]
    assert b.still_reported is False
    assert b.values == {"FY2024": 2.0, "FY2025": None}
    assert m.rows[0].still_reported and m.rows[2].still_reported


def test_non_12_month_column_ignored():
    # 1-month stub shares the fiscal year end; only the 12-month column may supply the value
    s = stmt([(date(2025, 12, 31), 1), (date(2025, 12, 31), 12)],
             [row("us-gaap_Revenues", "Revenues", [5.0, 120.0])])
    m = merge_statements([(filing(2025), s)], ["FY2025"], FY_ENDS)
    assert m.rows[0].values == {"FY2025": 120.0}


def test_sources_record_filing_per_year():
    old = stmt(cols(2024, 2023), [row("A", "A", [1.0, 2.0])], url="http://r/old")
    new = stmt(cols(2025, 2024), [row("A", "A", [3.0, 4.0])], url="http://r/new")
    f_old, f_new = filing(2024), filing(2025)
    m = merge_statements([(f_old, old), (f_new, new)],
                         ["FY2023", "FY2024", "FY2025"], FY_ENDS)
    assert m.sources["FY2023"].accession == f_old.accession
    assert m.sources["FY2023"].r_url == "http://r/old"
    assert m.sources["FY2024"].accession == f_new.accession
    assert m.sources["FY2025"].filing_date == f_new.filing_date
    assert m.sources["FY2025"].form == "10-K"
    assert "$ in Millions" in m.sources["FY2025"].scale_text
    assert m.fy_labels == ["FY2023", "FY2024", "FY2025"]


def test_balance_sheet_instant_columns_match():
    s = stmt([(date(2025, 12, 31), None), (date(2024, 12, 31), None)],
             [row("us-gaap_Assets", "Assets", [9.0, 8.0])], stype="BS")
    m = merge_statements([(filing(2025), s)], ["FY2024", "FY2025"], FY_ENDS)
    assert m.stype == "BS"
    assert m.rows[0].values == {"FY2024": 8.0, "FY2025": 9.0}


def test_duration_column_without_months_does_not_match():
    s = stmt([(date(2025, 12, 31), None)], [row("A", "A", [7.0])])
    m = merge_statements([(filing(2025), s)], ["FY2025"], FY_ENDS)
    assert m.rows[0].values == {"FY2025": None}
    assert "FY2025" not in m.sources


def test_currency_change_raises():
    old = stmt(cols(2024), [row("A", "A", [1.0])], currency="USD")
    new = stmt(cols(2025), [row("A", "A", [1.0])], currency="CAD")
    with pytest.raises(UserFacingError, match="USD→CAD"):
        merge_statements([(filing(2024), old), (filing(2025), new)],
                         ["FY2024", "FY2025"], FY_ENDS)


def test_same_filing_date_tie_breaks_by_accession():
    a = stmt(cols(2025), [row("A", "A", [1.0])])
    b = stmt(cols(2025), [row("A", "A", [2.0])])
    d = date(2026, 2, 20)
    fa = filing(2025, accession="0000000001-26-000001", filing_date=d)
    fb = filing(2025, accession="0000000001-26-000002", filing_date=d, form="10-K/A")
    m = merge_statements([(fb, b), (fa, a)], ["FY2025"], FY_ENDS)
    assert m.rows[0].values == {"FY2025": 2.0}
    assert m.sources["FY2025"].form == "10-K/A"


def test_dropped_row_value_comes_from_older_filing_for_its_year():
    old = stmt(cols(2024), [row("A", "A", [1.0]), row("B", "B", [2.0]), row("C", "C", [3.0])])
    new = stmt(cols(2025, 2024), [row("A", "A", [10.0, 1.5]), row("C", "C", [30.0, 3.5])])
    m = merge_statements([(filing(2024), old), (filing(2025), new)],
                         ["FY2024", "FY2025"], FY_ENDS)
    b = next(r for r in m.rows if r.key == "B")
    assert b.values == {"FY2024": 2.0, "FY2025": None}
    # primary supplier for FY2024 is still the newest filing with that column
    assert m.sources["FY2024"].accession == filing(2025).accession
    assert next(r for r in m.rows if r.key == "A").values["FY2024"] == 1.5


def test_overlapping_year_newer_value_wins_when_both_have_key():
    old = stmt(cols(2024), [row("A", "A", [1.0])])
    new = stmt(cols(2025, 2024), [row("A", "A", [10.0, 1.5])])
    m = merge_statements([(filing(2024), old), (filing(2025), new)],
                         ["FY2024", "FY2025"], FY_ENDS)
    assert m.rows[0].values == {"FY2024": 1.5, "FY2025": 10.0}


def test_none_cell_in_newer_filing_does_not_fall_through():
    old = stmt(cols(2024), [row("A", "A", [1.0])])
    new = stmt(cols(2025, 2024), [row("A", "A", [10.0, None])])
    m = merge_statements([(filing(2024), old), (filing(2025), new)],
                         ["FY2024", "FY2025"], FY_ENDS)
    assert m.rows[0].values["FY2024"] is None


def test_empty_parsed_raises():
    with pytest.raises(UserFacingError, match="No parsed statements to merge."):
        merge_statements([], ["FY2025"], FY_ENDS)


def test_label_missing_from_fy_ends_yields_none_and_no_source():
    s = stmt(cols(2025), [row("A", "A", [1.0])])
    m = merge_statements([(filing(2025), s)], ["FY2025", "FY2026"], FY_ENDS)
    assert m.rows[0].values == {"FY2025": 1.0, "FY2026": None}
    assert "FY2026" not in m.sources


def test_short_row_values_yield_none():
    s = stmt(cols(2025, 2024), [row("A", "A", [1.0])])
    m = merge_statements([(filing(2025), s)], ["FY2024", "FY2025"], FY_ENDS)
    assert m.rows[0].values == {"FY2024": None, "FY2025": 1.0}


# ---- one designated supplier filing per fiscal year (KNTK predecessor recast) ----
def test_designated_supplier_is_newest_filing_covering_all_three_statements():
    from sec_model.merge import designated_suppliers
    f24, f25 = filing(2024), filing(2025)
    s24 = {"IS": stmt(cols(2024, 2023), []), "CF": stmt(cols(2024, 2023), [], stype="CF"),
           "BS": stmt(cols(2024, 2023, months=None), [], stype="BS")}
    # The FY2025 10-K has FY2023 IS/CF columns but its BS stops at FY2024.
    s25 = {"IS": stmt(cols(2025, 2024, 2023), []), "CF": stmt(cols(2025, 2024, 2023), [], stype="CF"),
           "BS": stmt(cols(2025, 2024, months=None), [], stype="BS")}
    sup = designated_suppliers([(f24, s24), (f25, s25)], FY_ENDS)
    assert sup == {"FY2023": f24.accession, "FY2024": f25.accession, "FY2025": f25.accession}


def test_supplier_filing_values_first_and_lacking_keys_from_others():
    old = stmt(cols(2024, 2023), [row("us-gaap_Revenues", "Revenues", [148.0, 136.0]),
                                  row("Legacy", "Legacy", [5.0, 4.0])])
    new = stmt(cols(2025, 2024, 2023), [row("us-gaap_Revenues", "Revenues", [1213.0, 662.0, 410.0])])
    f24, f25 = filing(2024), filing(2025)
    m = merge_statements([(f24, old), (f25, new)], ["FY2023", "FY2024", "FY2025"], FY_ENDS,
                         suppliers={"FY2023": f24.accession})
    rev = next(r for r in m.rows if r.key == "us-gaap_Revenues")
    assert rev.values == {"FY2023": 136.0, "FY2024": 662.0, "FY2025": 1213.0}
    assert rev.value_src == {"FY2023": f24.accession, "FY2024": f25.accession,
                             "FY2025": f25.accession}
    assert m.sources["FY2023"].accession == f24.accession
    assert m.sources["FY2024"].accession == f25.accession
    legacy = next(r for r in m.rows if r.key == "Legacy")   # key fallback still works
    assert legacy.values["FY2024"] == 5.0 and legacy.value_src["FY2024"] == f24.accession


# ---- merge by period (10-Q quarter / year-to-date columns) ----
from sec_model.merge import designated_suppliers  # noqa: E402
from sec_model.periods import annual_periods  # noqa: E402
from sec_model.types import Period  # noqa: E402

Q3_26, Q3_25, FYE_25 = date(2026, 9, 30), date(2025, 9, 30), date(2025, 12, 31)
P_FY25 = Period(FYE_25, 12, "FY2025", "annual", 2025, None)
P_Q3_25 = Period(Q3_25, 3, "FY2025 Q3", "quarter", 2025, 3,
                 fallback_recipe=("minus", "FY2025 9M", "FY2025 6M"))
P_9M_25 = Period(Q3_25, 9, "FY2025 9M", "ytd", 2025, 3)
P_Q4_25 = Period(FYE_25, 3, "FY2025 Q4*", "derived_q", 2025, 4,
                 recipe=("minus", "FY2025", "FY2025 9M"))
P_Q3_26 = Period(Q3_26, 3, "FY2026 Q3", "quarter", 2026, 3,
                 fallback_recipe=("minus", "FY2026 9M", "FY2026 6M"))
P_9M_26 = Period(Q3_26, 9, "FY2026 9M", "ytd", 2026, 3)
P_LTM = Period(Q3_26, 12, "LTM FY2026 Q3", "ltm", 2026, 3,
               recipe=("ltm", "FY2025", "FY2026 9M", "FY2025 9M"))
PERIODS = [P_FY25, P_Q3_25, P_9M_25, P_Q4_25, P_Q3_26, P_9M_26, P_LTM]


def tenq(year, accession=None):
    return Filing(cik=1, accession=accession or f"0000000001-{year % 100}-000039", form="10-Q",
                  filing_date=date(year, 10, 30), report_date=date(year, 9, 30),
                  primary_doc="q.htm")


def tenq_is(rev_q, rev_q_prior, rev_9m, rev_9m_prior, year=2026):
    return stmt([(date(year, 9, 30), 3), (date(year - 1, 9, 30), 3),
                 (date(year, 9, 30), 9), (date(year - 1, 9, 30), 9)],
                [row("us-gaap_Revenues", "Revenues", [rev_q, rev_q_prior, rev_9m, rev_9m_prior])])


def test_merge_by_period_matches_ytd_and_quarter():
    k25 = stmt([(FYE_25, 12), (date(2024, 12, 31), 12)],
               [row("us-gaap_Revenues", "Revenues", [400.0, 380.0])])
    q26 = tenq_is(110.0, 99.0, 320.0, 290.0)
    f_k, f_q = filing(2025), tenq(2026)
    m = merge_statements([(f_k, k25), (f_q, q26)], PERIODS)
    rev = m.rows[0]
    assert rev.values == {"FY2025": 400.0, "FY2025 Q3": 99.0, "FY2025 9M": 290.0,
                          "FY2025 Q4*": None, "FY2026 Q3": 110.0, "FY2026 9M": 320.0,
                          "LTM FY2026 Q3": None}
    assert rev.value_src == {"FY2025": f_k.accession, "FY2025 Q3": f_q.accession,
                             "FY2025 9M": f_q.accession, "FY2026 Q3": f_q.accession,
                             "FY2026 9M": f_q.accession}
    assert set(m.sources) == {"FY2025", "FY2025 Q3", "FY2025 9M", "FY2026 Q3", "FY2026 9M"}
    assert m.sources["FY2026 9M"].form == "10-Q"
    assert m.periods == PERIODS and m.labels() == [p.label for p in PERIODS]
    assert m.fy_labels == ["FY2025"] and m.fy_ends == {"FY2025": FYE_25}


def test_merge_by_period_bs_instant_matches_every_period_with_that_end():
    # The 10-Q's instant column at its quarter end supplies the quarter and the 9M period;
    # its prior-FYE comparative does NOT supply the annual FY2025 cell (annual periods are
    # filled from annual forms only), which stays None without a 10-K.
    bs = stmt([(Q3_26, None), (FYE_25, None)], [row("us-gaap_Assets", "Assets", [9.0, 8.0])],
              stype="BS")
    m = merge_statements([(tenq(2026), bs)], PERIODS)
    assert m.rows[0].values == {"FY2025": None, "FY2025 Q3": None, "FY2025 9M": None,
                                "FY2025 Q4*": None, "FY2026 Q3": 9.0, "FY2026 9M": 9.0,
                                "LTM FY2026 Q3": None}
    assert "FY2025" not in m.sources


def test_merge_by_period_derived_never_matches_a_column():
    # A 10-K with a 3-month column at year end must not fill the derived Q4*.
    k = stmt([(FYE_25, 3), (FYE_25, 12)], [row("A", "A", [1.0, 4.0])])
    m = merge_statements([(filing(2025), k)], [P_FY25, P_Q4_25])
    assert m.rows[0].values == {"FY2025": 4.0, "FY2025 Q4*": None}
    assert "FY2025 Q4*" not in m.sources


def test_merge_by_period_newest_10q_wins_and_supplier_first():
    q25 = tenq_is(95.0, 90.0, 280.0, 270.0, year=2025)
    q26 = tenq_is(110.0, 99.0, 320.0, 290.0)
    f25, f26 = tenq(2025), tenq(2026)
    m = merge_statements([(f25, q25), (f26, q26)], [P_Q3_25, P_9M_25, P_Q3_26])
    assert m.rows[0].values == {"FY2025 Q3": 99.0, "FY2025 9M": 290.0, "FY2026 Q3": 110.0}
    m = merge_statements([(f25, q25), (f26, q26)], [P_Q3_25, P_9M_25, P_Q3_26],
                         suppliers={"FY2025 9M": f25.accession})
    assert m.rows[0].values == {"FY2025 Q3": 99.0, "FY2025 9M": 280.0, "FY2026 Q3": 110.0}
    assert m.sources["FY2025 9M"].accession == f25.accession


def _tenq_set(year, cf_3m=False, cf_9m=True):
    e, p = date(year, 9, 30), date(year - 1, 9, 30)
    cf_cols = ([(e, 3)] if cf_3m else []) + ([(e, 9), (p, 9)] if cf_9m else [])
    return {"IS": tenq_is(1.0, 1.0, 1.0, 1.0, year=year),
            "CF": stmt(cf_cols, [], stype="CF"),
            "BS": stmt([(e, None), (date(year - 1, 12, 31), None)], [], stype="BS")}


def test_quarter_period_supplier_needs_is_and_bs_only():
    f26 = tenq(2026)
    # CF has no 3-month column: the quarter still gets its supplier, the ytd needs the 9M CF.
    sup = designated_suppliers([(f26, _tenq_set(2026))], periods=[P_Q3_26, P_9M_26, P_LTM])
    assert sup == {"FY2026 Q3": f26.accession, "FY2026 9M": f26.accession}
    sup = designated_suppliers([(f26, _tenq_set(2026, cf_9m=False))],
                               periods=[P_Q3_26, P_9M_26])
    assert sup == {"FY2026 Q3": f26.accession}


def test_ytd_supplier_is_newest_filing_with_the_balance_sheet():
    # The FY2026 10-Q has FY2025 9M IS/CF comparatives but its BS stops at 2025-12-31,
    # so the FY2025 9M supplier is the FY2025 10-Q.
    f25, f26 = tenq(2025), tenq(2026)
    sup = designated_suppliers([(f25, _tenq_set(2025)), (f26, _tenq_set(2026))],
                               periods=[P_9M_25, P_Q3_25, P_9M_26])
    assert sup == {"FY2025 9M": f25.accession, "FY2025 Q3": f25.accession,
                   "FY2026 9M": f26.accession}


def test_old_fy_call_shape_unchanged():
    old = stmt(cols(2024, 2023), [row("A", "A", [1.0, 2.0]), row("B", "B", [5.0, 6.0])])
    new = stmt(cols(2025, 2024), [row("A", "A", [3.0, 4.0])])
    f_old, f_new = filing(2024), filing(2025)
    parsed = [(f_old, old), (f_new, new)]
    labels = ["FY2023", "FY2024", "FY2025"]
    legacy = merge_statements(parsed, labels, FY_ENDS, {"FY2024": f_old.accession})
    kw = merge_statements(parsed, fy_labels=labels, fy_ends=FY_ENDS,
                          suppliers={"FY2024": f_old.accession})
    by_period = merge_statements(parsed, annual_periods(labels, FY_ENDS),
                                 suppliers={"FY2024": f_old.accession})
    assert legacy == kw == by_period
    assert [r.values for r in legacy.rows] == [{"FY2023": 2.0, "FY2024": 1.0, "FY2025": 3.0},
                                               {"FY2023": 6.0, "FY2024": 5.0, "FY2025": None}]
    assert legacy.fy_labels == labels and legacy.fy_ends == FY_ENDS
    assert legacy.periods == annual_periods(labels, FY_ENDS)
    assert legacy.labels() == labels
    assert legacy.sources["FY2024"].accession == f_old.accession
    assert (designated_suppliers([(f_new, {"IS": new})], FY_ENDS)
            == designated_suppliers([(f_new, {"IS": new})],
                                    periods=annual_periods(list(FY_ENDS), FY_ENDS)) == {})


def test_merged_statement_built_directly_gets_annual_periods():
    from sec_model.types import MergedStatement
    m = MergedStatement("IS", "USD", ["FY2024", "FY2025"], FY_ENDS, [], {})
    assert m.labels() == ["FY2024", "FY2025"]
    assert m.periods == annual_periods(["FY2024", "FY2025"], FY_ENDS)


# ---- rulings after the Task 2 review ----
def test_row_order_labels_and_still_reported_come_from_newest_annual_filing():
    # The condensed 10-Q is the newest filing: it renames A, drops C and adds X. The 10-K
    # still sets the order and labels; no 10-K row is "no longer reported"; X (10-Q only)
    # sits after its 10-Q predecessor B and counts as reported.
    k25 = stmt([(FYE_25, 12)], [row("A", "Revenues", [400.0]), row("B", "Cost", [300.0]),
                                row("C", "Other", [5.0]), row("D", "Net", [95.0])])
    q26 = stmt([(Q3_26, 3), (Q3_26, 9)], [row("A", "Total revenues", [110.0, 320.0]),
                                          row("B", "Cost of sales", [80.0, 240.0]),
                                          row("X", "Quarter-only item", [1.0, 2.0]),
                                          row("D", "Net", [29.0, 78.0])])
    m = merge_statements([(filing(2025), k25), (tenq(2026), q26)], [P_FY25, P_Q3_26, P_9M_26])
    assert [r.key for r in m.rows] == ["A", "B", "X", "C", "D"]
    assert all(r.still_reported for r in m.rows)
    assert [r.label for r in m.rows] == ["Revenues", "Cost", "Quarter-only item", "Other", "Net"]
    x = m.rows[2]
    assert x.values == {"FY2025": None, "FY2026 Q3": 1.0, "FY2026 9M": 2.0}
    assert m.rows[0].values == {"FY2025": 400.0, "FY2026 Q3": 110.0, "FY2026 9M": 320.0}


def test_older_annual_only_row_still_flagged_when_a_10q_is_newest():
    k24 = stmt(cols(2024), [row("A", "A", [1.0]), row("L", "Legacy", [2.0])])
    k25 = stmt([(FYE_25, 12), (date(2024, 12, 31), 12)], [row("A", "A", [3.0, 1.0])])
    q26 = stmt([(Q3_26, 3)], [row("A", "A", [4.0]), row("L", "Legacy", [0.5])])
    m = merge_statements([(filing(2024), k24), (filing(2025), k25), (tenq(2026), q26)],
                         [Period(date(2024, 12, 31), 12, "FY2024", "annual", 2024, None),
                          P_FY25, P_Q3_26])
    assert [r.key for r in m.rows] == ["A", "L"]
    legacy = m.rows[1]
    assert legacy.still_reported is False          # dropped from the newest 10-K
    assert m.rows[0].still_reported is True


def test_only_10qs_newest_10q_sets_order():
    q25 = tenq_is(95.0, 90.0, 280.0, 270.0, year=2025)
    q25.rows.append(row("Old", "Old", [1.0, 1.0, 1.0, 1.0]))
    q26 = tenq_is(110.0, 99.0, 320.0, 290.0)
    m = merge_statements([(tenq(2025), q25), (tenq(2026), q26)], [P_Q3_25, P_Q3_26])
    assert [r.key for r in m.rows] == ["us-gaap_Revenues", "Old"]
    assert m.rows[1].still_reported is False


def test_legacy_label_missing_from_fy_ends_gets_no_period():
    s = stmt(cols(2025), [row("A", "A", [1.0])])
    m = merge_statements([(filing(2025), s)], ["FY2025", "FY2026"], FY_ENDS)
    assert m.labels() == ["FY2025"]
    assert all(p.end is not None for p in m.periods)
    assert m.fy_labels == ["FY2025", "FY2026"]
    assert m.rows[0].values == {"FY2025": 1.0, "FY2026": None}
    assert list(m.rows[0].values) == ["FY2025", "FY2026"]


def test_rows_differing_only_by_a_footnote_marker_merge_into_one_row():
    # Two R-pages whose ending-cash labels differ only by a trailing "(a)" marker.
    from sec_model.rfile import parse_rfile
    from test_rfile import _cash_page
    old = parse_rfile(_cash_page("Cash at end of period"), "CF", "u1")
    new = parse_rfile(_cash_page("Cash at end of period (a)"), "CF", "u2")
    merged = merge_statements([(filing(2025), new), (filing(2024), old)],
                              ["FY2024", "FY2025"], FY_ENDS)
    end_rows = [r for r in merged.rows if "end of period" in r.label]
    assert len(end_rows) == 1
    assert end_rows[0].values == {"FY2024": 4.0, "FY2025": 3.0}
    assert end_rows[0].label == "Cash at end of period (a)"


def test_annual_cells_are_never_supplied_by_a_10q_comparative():
    # The 10-Q (filed later) carries a prior-FYE balance-sheet comparative with a different
    # rounding and a line the 10-K lacks. Annual periods take values from annual forms only:
    # the 10-K's figure stays, and the 10-Q-only line has no FY2025 value while its own quarter
    # is supplied. (Numbers here are synthetic; in the real OKE FY2022 intangibles case the
    # 10-K reads 752.867 and the 10-Q comparative 753.0.)
    from sec_model.periods import annual_periods, quarterly_periods, select_periods
    fye, q3 = date(2025, 12, 31), date(2026, 9, 30)
    annual = annual_periods(["FY2025"], {"FY2025": fye})
    tenq = filing(2026, accession="0000000001-26-000039", filing_date=date(2026, 11, 4), form="10-Q")
    tenq = Filing(cik=1, accession=tenq.accession, form="10-Q", filing_date=tenq.filing_date,
                  report_date=q3, primary_doc="q.htm")
    periods = select_periods(annual, quarterly_periods([tenq], annual, 12, 31, 1))
    k = stmt([(fye, None)], [row("us-gaap_Assets", "Total assets", [753.0])], stype="BS")
    q = stmt([(q3, None), (fye, None)],
             [row("us-gaap_Assets", "Total assets", [800.0, 752.867]),
              row("us-gaap_OtherAssetsNoncurrent", "Other", [5.0, 4.0])], stype="BS")
    merged = merge_statements([(filing(2025), k), (tenq, q)], periods)
    by = {r.key: r.values for r in merged.rows}
    assert by["us-gaap_Assets"]["FY2025"] == 753.0
    assert by["us-gaap_Assets"]["FY2026 Q3"] == 800.0
    assert by["us-gaap_OtherAssetsNoncurrent"]["FY2025"] is None
    assert by["us-gaap_OtherAssetsNoncurrent"]["FY2026 Q3"] == 5.0
    assert merged.sources["FY2025"].form == "10-K"
