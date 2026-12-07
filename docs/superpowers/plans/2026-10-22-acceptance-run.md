# Acceptance run: 2026-10-22/23 (final, after the final-review fix wave)

Command (warm `.cache/`, after all fixes below, including section 5):

```
python scripts/regress.py --excel --ua "SEC-Model-Framework regression admin@secmodelframework.dev" \
    OKE EPD ET KMI WMB MPLX TRGP KNTK ENB AAPL CVX JPM TRP XOM
```

Result: **13 of 14 pass; exit code 0.** XOM is a documented failure, reported as KNOWN
(section 4). Every cash roll-forward on the list passes; the only exception is TRGP
FY2016, which is SKIP because an input is missing.

`regress.py` now asserts the following by default, in addition to the brief's assertions:
- The default interest rate is 0-15%. JPM, a bank, gets a NOTE instead of a failure.
- The default tax rate is 0-40%, and within 10 points of the last-3-year effective rate
  (sum of tax / sum of pretax) for filers whose effective rate is above 10%.
- Distributions and DistributionsToNCI are not the same row in the latest year.
- Receivables and Payables are mapped in the latest year when the balance sheet has a
  receivable / payable row. JPM, a bank, gets a NOTE instead of a failure.
- Last-year diluted units are within 0.5x-2x of dei shares outstanding.
- No expense concept has the opposite sign to its XBRL fact.

With `--excel` it also recalculates each workbook in Excel, asserts there are no error
cells, and prints the DCF value per unit.

## 1. Final table

`P/W/F/S` = PASS/WARN/FAIL/SKIP checks. `cov` = coverage warnings (required concept
unmapped in the latest year). `bal` = max |BAL_CHECK| over the forecast years. `s` = warm
build seconds (cold builds take 35-58 s, CVX 54 s). `value/unit` = DCF perpetuity / exit
multiple from Excel, with no price entered (equity weight 55%); `before` is the run at
e2b4231, ahead of the final-review fixes (section 5).

| Ticker | Result | Years | Cur | Stmts | P/W/F/S | cov | bal | s | KB | value/unit | before |
|---|---|---|---|---|---|---|---|---|---|---|---|
| OKE | ok | 10 FY2016-FY2025 | USD | 10/10 | 160/0/0/93 | 0 | 1.5e-11 | 7.7 | 77 | 113.02 / 150.37 | 169.81 / 158.20 |
| EPD | ok | 10 FY2016-FY2025 | USD | 10/10 | 150/10/0/123 | 0 | 1.5e-11 | 6.9 | 75 | 26.01 / 20.67 | 25.02 / 20.49 |
| ET | ok | 10 FY2016-FY2025 | USD | 10/10 | 160/0/0/105 | 0 | 2.9e-11 | 8.5 | 82 | 26.95 / 17.04 | 27.55 / 17.20 |
| KMI | ok | 10 FY2016-FY2025 | USD | 10/10 | 151/9/0/135 | 0 | 1.5e-11 | 8.5 | 78 | 17.66 / 14.58 | 20.35 / 15.29 |
| WMB | ok | 10 FY2016-FY2025 | USD | 10/10 | 160/0/0/70 | 0 | 1.5e-11 | 8.7 | 76 | 30.46 / 36.88 | 39.85 / 38.45 |
| MPLX | ok | 10 FY2016-FY2025 | USD | 10/10 | 158/2/0/142 | 0 | 0.0 | 9.6 | 96 | 130.13 / 73.16 | 130.16 / 73.17 |
| TRGP | ok | 10 FY2016-FY2025 | USD | 10/10 | 159/0/0/99 | 0 | 7.3e-12 | 8.5 | 77 | 21.22 / 66.18 | 37.90 / 69.89 |
| KNTK | ok | 9 FY2017-FY2025 | USD | 9/9 | 143/1/0/90 | 0 | 1.8e-12 | 9.0 | 84 | -6.71 / 94.08 | -1.29 / 94.28 |
| ENB | ok | 10 FY2016-FY2025 | CAD | 10/10 | 147/10/0/100 | 0 | 2.9e-11 | 7.4 | 77 | 57.15 / 65.66 | 71.79 / 67.77 |
| AAPL | ok | 10 FY2016-FY2025 | USD | 10/10 | 155/5/0/88 | 0 | 1.2e-10 | 6.1 | 70 | 260.74 / 111.22 | 260.74 / 111.22 |
| CVX | ok | 10 FY2016-FY2025 | USD | 10/10 | 137/19/0/104 | 1 (Cash) | 5.8e-11 | 6.7 | 72 | 113.88 / 101.23 | 104.80 / 99.70 |
| JPM | ok | 10 FY2016-FY2025 | USD | 10/10 | 121/29/0/90 | 2 (Revenue, Receivables) | 0.0 | 8.0 | 78 | -199.01 / -199.01 | -199.01 / -199.01 |
| TRP | ok (40-F message, as expected) | - | - | - | - | - | - | 0.0 | - | - | - |
| XOM | KNOWN (documented) | - | - | - | - | - | - | 0.0 | - | - | - |

Notes:
- **SKIPs** are mostly subtotal checks ("no indented children"), a known limitation.
- **WARNs** are mostly "CF cash vs BS cash" (restricted cash), which is WARN by design.
- **JPM:** Revenue is UNMAPPED, as expected for a bank. Receivables is UNMAPPED too
  ("Accrued interest and accounts receivable"): a coverage warning, and a NOTE in the
  working-capital sanity assertion. Its default interest rate (20.5%,
  deposit interest over debt) is a NOTE, not a failure. Its DCF value (-199) is
  meaningless because the model is not built for banks. JPM is in the list only to show
  that the build does not assume an industrial income statement.
- **CVX:** `Cash: UNMAPPED in FY2025` is a coverage WARN. CVX builds, balances and has no
  FAIL.
- **KNTK:** FY2016 has no filing with all three statements and is dropped. Its perpetuity
  value is about -6.71 because default capex is 23.5% of revenue at 13.5% growth, which
  leaves terminal UFCF near zero (the effective tax rate, 5.8% instead of 0.6%, pushes it
  further below). The exit-multiple value is 94.08.
- **Value per unit:** the defaults are mechanical (3-year revenue CAGR capped at ±15%,
  tax rate = 3-year average effective rate tax / pretax, spec 7.2). The final-review fixes
  moved the C-corps most: OKE 169.81 -> 113.02 (tax 1.5% -> 23.7%), KMI, WMB, TRGP and ENB
  likewise; the partnerships barely move (EPD 0.3% -> 0.7%, MPLX 0.1% -> 0.2%). The cash
  rate (tax - deferred) / pretax stays on the Model as "Cash tax rate (info)". Analysts are
  expected to overwrite the placeholder asset row and the drivers.

## 2. Fixes

Each fix has its own commit and a unit test that fails without it. The round-1 fixes are
kept: Uncategorized MenuCategory (OKE), R-file currency (ENB), per-year API tag (TRGP), NI
incl. NCI tag (ENB), restricted-cash net change tag (MPLX), NCI nonredeemable tag and label
regex (ET), pretax "before tax" element (ET), SalesRevenueNet anchor (AAPL).

Round 2:

| Ticker(s) | Symptom | Root cause and fix | Module | Test |
|---|---|---|---|---|
| OKE EPD ET KMI WMB TRGP KNTK ENB | Default interest rate -4% to -6%; tax rate clamped to 0; NI to common = NI + NCI; WACC pre-tax cost of debt negative. OKE: $3,121/unit, WACC 2.89% without a price. | R-pages show negated-label rows with the presentation sign. **Fix:** `normalize_expense_signs()` runs after `resolve()`. It puts TotalCostsAndExpenses, DA, Impairments, InterestExpense, IncomeTax and NIToNCI in expense-positive form. Companyfacts is the sign authority per (tag, year) when the tag is in the concept's own list. Custom tags with no fact are flipped only when negative, and only for the never-negative concepts (tax and NCI are excluded). A label-fallback hit on another us-gaap element is left as reported (KMI "(Gain) loss on divestitures and impairments"). `ConceptValue.sign` records the flip and the Mapping sheet writes `-INDEX(...)` per cell. | `mapping`, `types`, `workbook/mapping_sheet`, `pipeline` | `test_negated_label_expense_flipped_to_xbrl_sign`, `test_tax_benefit_matching_fact_sign_is_kept`, `test_custom_tag_without_fact_flipped_only_for_never_negative_concepts`, `test_label_fallback_on_other_us_gaap_element_left_as_reported`, `test_mapping_sheet_applies_per_year_cell_sign` |
| KMI | InterestExpense UNMAPPED ("Interest, net") | Added `InterestIncomeExpenseNonoperatingNet` and `InterestIncomeExpenseNet`, each with tag-level sign -1 (`Concept.tag_signs`). | `concepts`, `mapping` | `test_interest_net_tag_is_income_positive` |
| OKE, EPD (magnitude check) | The coordinator noted OKE $3,121 and EPD $183 as about 100x too high. | **Root cause: the sign defect, not units.** UNITS are correct (OKE 629.8 MM, EPD 2,161.8 MM). OKE's negative cost of debt (-5.50%) made WACC 2.89%, almost equal to g = 2.5%, so the terminal value was about 263x UFCF. After the fix: OKE WACC 7.80%, value per unit 169.81 / 158.20; EPD WACC 7.26%, 25.02 / 20.49 (final run). | - | regress UNITS and rate assertions |
| KNTK | Cash roll-forward FAIL FY2020-21. FY2021 revenue was Altus's 160.6, not BCP's recast 662.0. | **Fix (ruling 2):** each year has one designated supplier, the newest filing with 12-month IS and CF columns and a BS column for that year (`merge.designated_suppliers`). Its values come first, other filings fill only keys it lacks, and `sources[fy]` is that filing. `MergedRow.value_src` records which filing supplied each value. The literal rule still let Altus-only keys win the mapping, so I extended it: tag and label resolution now run on the supplier's rows before anyone else's. | `merge`, `types`, `mapping`, `pipeline` | `test_designated_supplier_is_newest_filing_covering_all_three_statements`, `test_supplier_filing_values_first_and_lacking_keys_from_others`, `test_mapping_prefers_rows_supplied_by_the_years_source_filing` |
| KNTK | After the supplier rule: API cross-check FAIL for NetIncome and OCF in FY2020 (Altus 81.7 vs companyfacts' newest, BCP's recast -1,155.8). | A year's supplier need not be the newest filing. `fy_values(..., accessions)` now prefers the fact from the year's supplier accession and falls back to the newest one. | `companyfacts`, `pipeline` | `test_api_cross_check_reads_the_fact_from_the_years_supplier_filing` |
| ENB, JPM | After the supplier rule: cash roll FAIL FY2016. | Their supplier filings' cash rows use tags outside the CF cash lists (ENB `...IncludingDiscontinuedOperations`, JPM `CashAndDueFromBanks`). Beginning and ending cash therefore came from another filing on a different basis. **Fix:** both the tag and label passes run on the supplier's rows first. | `mapping` | `test_supplier_label_match_beats_tag_match_in_another_filings_row` |
| MPLX (ruling 3, kept) | - | If CFBeginningCash and CFEndingCash resolve to the same row key, the beginning is re-resolved without that row. If they still coincide, the check is SKIP "beginning and ending cash share one row". This does not change MPLX (section 4). | `mapping`, `checks` | `test_beginning_cash_never_shares_the_ending_cash_row`, `test_cash_roll_forward_skips_when_both_ends_share_one_row` |
| CVX (new) | Sanity: default interest rate 45%. | Total debt was 977 (short-term only). CVX/JPM tag long-term debt as `...IncludingCurrentMaturities`, which was missing from the long-term sum group. Long-term totals now close that group and skip the current-maturities group. A one-row sum keeps its As-Reported link. CVX total debt is 40,758. | `concepts`, `mapping` | `test_total_debt_long_term_including_current_plus_short_term_borrowings` |
| JPM | Sanity: default interest rate -162%. | FY2024+ "Interest expense" is `InterestExpenseOperating`, which was missing, so "Net interest income" was taken with sign -1. **Fix:** add it before the net-interest elements. | `concepts` | `test_interest_expense_operating_before_net_interest_income` |
| TRGP, AAPL | Value/unit 793 and 699. Default operating cost was -1.3% (TRGP) and 12% (AAPL) of revenue. | `OperatingExpenses` / `OperatingCostsAndExpenses` were taken as total costs, but they were one line (TRGP) or opex excluding COGS (AAPL). **Fix:** total costs more than 10% away from revenue - operating income are UNMAPPED, so the Model derives cost from revenue - operating income. After the fix: TRGP 37.90 / 69.89, AAPL 260.74 / 111.22 (final run). | `mapping` | `test_total_costs_that_do_not_reconcile_to_revenue_less_operating_income_are_dropped` |
| MPLX | InterestExpense UNMAPPED, so the cost of debt was 0% and the perpetuity value 232. | "Net interest and other financial costs" is `InterestAndDebtExpense`. **Fix:** add it to the tag list. Value per unit is now 130.16 / 73.17. | `concepts` | `test_interest_and_debt_expense_maps_to_interest_expense` |
| MPLX, then KMI/ENB/CVX/JPM/KNTK (ruling: option c) | MPLX FY2017-FY2019 cash roll FAIL: its FY2018-FY2020 10-Ks render the "beginning" row with end-of-period values. Applied literally (opening = prior year's mapped CFEndingCash), the rule turned FY2017 into a FAIL for KMI, ENB, CVX, JPM and MPLX, and FY2021 for KNTK. In those years the ending cash is on a different basis from the prior year's mapped close: restricted cash added by ASU 2016-18 in the FY2018 10-Ks, or KNTK's recast. | The opening balance is the prior fiscal year's ending cash whenever a prior year is in the run. It is read from the **same row** as this year's ending cash (its prior-year comparative, so on the same basis), falling back to the prior year's mapped CFEndingCash. The reported beginning-cash row is used only for the first year. If the prior close does not tie but the year's own reported opening does, the result is WARN ("cash basis changed between source filings"). FAIL only when neither ties. Tolerance, FAIL level and the same-row guard are unchanged. | `checks` | `test_cash_roll_opening_is_prior_year_ending_cash` (beginning row = end values, passes), `test_cash_roll_genuine_mismatch_in_year_two_still_fails`, `test_cash_roll_basis_change_between_source_filings_is_warn_not_fail`, `test_cash_roll_prior_close_read_from_this_years_ending_cash_row` |
| (review) | A TotalCostsAndExpenses row presented negative was compared, still negative, against revenue - operating income and always dropped, so the sign normalisation never reached it. The same-row SKIP returned before the prior-close path ran. | The reconciliation compares absolute values; the later normalisation flips a kept negated total to positive. The same-row SKIP now applies only when there is no prior close (first year). A pinning test covers the one-component sum (status OK, row key and tag kept). `TotalCostsAndExpenses` was added to `regress.py`'s sign assertions. Cached builds of all 12 buildable tickers show identical mapping values and check results before and after this change. | `mapping`, `checks`, `scripts/regress.py` | `test_negated_total_costs_that_reconcile_are_kept_and_flipped_positive`, `test_shared_row_skip_only_without_prior_close`, `test_total_debt_single_component_sum_keeps_the_row_link` |
| XOM (ruling 4) | - | `build(..., cik_override=)`, the app sidebar input "CIK override (advanced)" (0 = none), and `regress.py --cik TICKER=CIK`. | `pipeline`, `edgar`, `app` | `test_cik_override_skips_ticker_resolution`, `test_cik_override_unknown_cik_user_facing`, `test_cik_override_zero_means_none_and_value_is_passed` |

## 3. Manual Excel check (COM, `Visible=False`, `CalculateFull`, closed without saving)

Method: open with `DisplayAlerts=False` (a repaired file shows "[Repaired]" in its
caption) and scan every used cell on every sheet for `#NULL! #DIV/0! #VALUE! #REF! #NAME?
#NUM! #N/A`. Then set `Asset Inputs` row 1 FY2026E revenue to 1.10x its value,
recalculate and read again. Finally type a realistic price into `WACC!J6`.

Both workbooks (regression output after the final-review fixes): no repair, **zero error
cells** after all three recalculations.

| FY2026E | OKE before | OKE after | EPD before | EPD after |
|---|---|---|---|---|
| Asset Inputs revenue | 38,673.35 | 42,540.69 | 51,207.40 | 56,328.14 |
| Model EBITDA | 8,729.25 | 9,563.58 (up) | 9,135.07 | 10,012.48 (up) |
| Model Cash | 78.00 | 78.00 (held at min cash) | 969.00 | 969.00 (held at min cash) |
| Model Total debt | 32,816.00 | 32,816.00 (input) | 34,395.00 | 34,395.00 |
| Model Revolver | 673.54 | 523.08 (down: repays) | 1,367.77 | 1,819.37 (up, see below) |
| Balance check | 0.00 | 0.00 | 0.00 | 0.00 |
| DCF value/unit, perpetuity | 113.02 | 127.17 (up) | 26.01 | 29.73 (up) |
| DCF value/unit, exit | 150.37 | 169.71 (up) | 20.67 | 24.01 (up) |

EPD's revolver now rises with the revenue edit. Before the fixes its working capital was
unmapped (AR and AP days 0), so extra revenue was pure cash. Now AR is 45 days of revenue,
inventory 33 days and AP 10 days of cost, so the +5,121 revenue ties up 890 of working
capital and 433 of capex against +877 EBITDA: year-1 cash from operations falls 19 and
the revolver draws 452 more (the Python model gives the same 1,367.8 -> 1,819.4). The DCF
value still rises because later years keep the higher run-rate.

With no price, WACC is 7.25% for both OKE and EPD (before the fixes: 7.80% and 7.26%; the
after-tax cost of debt now uses the effective tax rate). Drivers year 1 is now a formula
over the Model; after `CalculateFull` every year-1 driver and the MIN_CASH scalar equal
`forecast.driver_defaults` / `scalar_defaults` (OKE max |diff| 1.4e-17, EPD 0.0). The
valuation date is `TODAY()`, so values move slightly from day to day.

After typing a price, "% over / (under) valued" (= price / value - 1) changed from "enter
price" to a number. These readings are taken after the +10% revenue edit, and the price
also moves WACC to market weights:
- OKE at $95: WACC 7.78%, value/unit 108.68 / 205.88, over/under -12.6% / -53.9%.
- EPD at $32: WACC 7.94%, value/unit 24.07 / 25.93, over/under +32.9% / +23.4%.

## 4. Remaining failures and limitations

**MPLX: resolved (ruling: option c).** The FY2018-FY2020 10-Ks render the "beginning"
cash row with end-of-period values. That is a filer XBRL presentation error, verified in
the raw R-pages. The roll-forward now opens from the prior year's close, so the broken row
is not used and all ten years pass.

**XOM: documented limitation.** The ticker now resolves to ExxonMobil Holdings Corp
(CIK 2115436). It became the successor issuer on 2026-07-01 (Form 8-K12B) and has filed no
10-K yet. The history is under Exxon Mobil Corp (CIK 34088). `regress.py` reports XOM as
KNOWN while the failure reads "No 10-K filings found for XOM". It turns into a failure
once XOM starts building, so the documentation cannot go stale silently.
`--cik XOM=34088` (or the app's CIK override) builds FY2016-FY2025 with 0 FAIL and value
per unit 241.65 / 150.74 (147/11/0/90 checks, 1 coverage warning: DilutedUnits). Once the holding company files its FY2026 10-K, a build without
the override will hit TOO_FEW_YEARS.

**KNTK: predecessor break.** FY2017-FY2020 are Altus Midstream as originally reported.
FY2021 onward are BCP, the accounting predecessor recast in the 2022 merger. Each year is
internally consistent, but growth rates across FY2020 to FY2021 are not meaningful.

**Supplier rule trade-off.** A year's three statements now come from one filing. A
restatement that appears only in a later filing's IS/CF comparatives (when that filing's
BS no longer covers the year) is not used. The year comes from the filing that has its
balance sheet, and the API cross-check compares against that same filing's facts.

**Other:**
- Subtotal checks are nearly all SKIP.
- ET counts only nonredeemable NCI.
- AAPL has no interest-expense line (NOTE).
- Default revenue growth hits the ±15% cap for acquisitive names (OKE).
- Banks: the model is not built for them (JPM).

## 5. Final-review fixes (2026-10-23)

A whole-branch review found one Critical and five Important items and two must-fix minors.
Each has its own commit and a test that fails without it.

| Item | Symptom | Fix | Commit |
|---|---|---|---|
| C1 tax rate | TAX_RATE default was the cash rate (tax - deferred) / pretax: OKE 1.5%, KMI 0.9%, WMB 2.9%, TRGP 0.7%, so the forecast and the DCF were nearly untaxed. | Spec 7.2: `TAX_RATE_HIST = MAX(0, MIN(0.35, TAX / PRETAX))`, the driver averages 3 years. A visible RATIO line "Cash tax rate (info)" keeps the cash rate, fed by the hidden DEFTAX helper. OKE 23.7%, KMI 21.1%, WMB 22.6%, TRGP 19.9%, ENB 22.1%. | 1d5ae47 |
| I1 TRGP distributions | Common distributions FY2021-FY2025 were the NCI row ("Distributions to noncontrolling interests", FY2025 -33.5 instead of -818.3); DistributionsToNCI took "Contributions from noncontrolling interests" (an inflow), KNTK's took "Net income including noncontrolling interest". | Distributions label excludes noncontrolling/minority and admits "dividends paid"; DistributionsToNCI's label must name a payout; a post-step UNMAPs whichever concept does not own a shared row. | 350791c |
| I2 working capital | EPD and ET (FY2023/24 on) and ENB (FY2025) had Receivables and Payables UNMAPPED, so the forecast had no working capital; ENB's earlier years were its affiliate rows (90 / 22). | A listed tag with no consolidated row resolves as the DERIVED sum of its member rows (one declared axis, money rows only). Receivables adds `AccountsAndOtherReceivablesNetCurrent` and CVX's `AccountsNotesAndLoansReceivableNetCurrent`; Payables adds `AccountsPayableAndOtherAccruedLiabilitiesCurrent`, `AccountsPayableAndAccruedLiabilitiesCurrent`; labels exclude affiliate/related. Coverage WARN when either is UNMAPPED while the BS shows such a row. EPD AR 6,495 / AP 1,238, ENB 7,081 / 7,555, CVX AR 18,075. | 9b6adcf |
| I3 Drivers year 1 | Year-1 driver defaults were pasted numbers. | `to_excel(default, ctx)` on the Model's last history column, sheet-qualified: `=AVERAGE(Model!$K$36:$M$36)`, `=Model!M34`, `=N(Model!M80)` for MIN_CASH; constants stay values; input style kept. COM: equal to `forecast.driver_defaults` (max |diff| 1.4e-17). | 2b14d67 |
| I4 unmapped pretax | With PretaxIncome unmapped OTHER_INC became -EBIT + interest and the forecast lost its pretax income (toy: FY2026E NI 59.2 instead of 328.3). | OTHER_INC uses `IF(PRETAX_RPT=0, NI_RPT + TAX, PRETAX_RPT)`; PretaxIncome is REQUIRED (coverage warning). No ticker on the list hits it. | 6ee185e |
| I5 equity investments | KMI, WMB (FY2021+) and ENB had EquityInvestments UNMAPPED. | `LongTermInvestments`, `Investments` and the label "^investments$" are accepted only in years where EquityEarnings is mapped (`Concept.gate`). KMI 7,532, WMB 4,559, ENB 21,264 (FY2025). | 2bedaf9 |
| I6 toggles | JV_TOGGLE, WC_HOLD and the DCF mid-year cell accepted any value. | List validation "1,0", no blanks. | 3eecaac |
| Minors | README said the latest filing wins across comparatives and pointed at an untracked notebook; pandas unpinned. | README describes the supplier rule; `pandas>=2.1`. | 4d3b2d6 |
| regress | - | Tax-vs-effective-rate, distinct distribution rows and mapped working capital assertions. On the pre-fix mappings they flag OKE, TRGP, EPD and ENB; on the final builds nothing. | f494b8c |

Mapping changes on the list beyond those above: none. A per-ticker diff of every concept,
year, driver default, coverage warning and check status before and after shows only the
rows named here, and no check changed status.

## 6. 2026-10-25 general-purpose release

Branch `general-purpose` at 919505a (87def9a after it changes only the README): revolver
commitment, per-year minimum cash, revolver rate and opening balance; entity-aware labels;
Revenue Streams sheet; first-year artefacts blanked; mapping guards. Same command as
section 1 (warm `.cache/`, `--excel --out out/`); `pytest tests -W error`: 324 passed.

Result: **13 of 14 pass; exit code 0.** XOM is KNOWN (section 4), TRP gives the 40-F
message. No FAIL check, no exception, every `bal` below 1e-6, no Excel error cell. The
P/W/F/S counts are identical to section 1 for every ticker. Nothing needed fixing.

`entity` = `labels.detect_entity_type` (the DCF reads "Value per share" or "Value per
unit"). `value` = DCF perpetuity / exit multiple from Excel, no price entered; `10-23` is
section 1.

| Ticker | Entity | Years | P/W/F/S | cov | bal | s | value | 10-23 |
|---|---|---|---|---|---|---|---|---|
| OKE | corporation | 10 FY2016-FY2025 | 160/0/0/93 | 0 | 1.5e-11 | 9.4 | 105.28 / 148.23 | 113.02 / 150.37 |
| EPD | partnership | 10 FY2016-FY2025 | 150/10/0/123 | 0 | 1.5e-11 | 8.8 | 23.72 / 19.84 | 26.01 / 20.67 |
| ET | partnership | 10 FY2016-FY2025 | 160/0/0/105 | 0 | 2.9e-11 | 11.7 | 25.99 / 16.80 | 26.95 / 17.04 |
| KMI | corporation | 10 FY2016-FY2025 | 151/9/0/135 | 0 | 1.5e-11 | 11.6 | 14.12 / 13.72 | 17.66 / 14.58 |
| WMB | corporation | 10 FY2016-FY2025 | 160/0/0/70 | 0 | 1.5e-11 | 11.7 | 21.08 / 33.66 | 30.46 / 36.88 |
| MPLX | partnership | 10 FY2016-FY2025 | 158/2/0/142 | 0 | 0.0 | 13.1 | 118.22 / 69.78 | 130.13 / 73.16 |
| TRGP | corporation | 10 FY2016-FY2025 | 159/0/0/99 | 0 | 3.6e-12 | 10.6 | 20.82 / 66.89 | 21.22 / 66.18 |
| KNTK | corporation | 9 FY2017-FY2025 | 143/1/0/90 | 0 | 1.8e-12 | 11.8 | 25.36 / 100.09 | -6.71 / 94.08 |
| ENB | corporation | 10 FY2016-FY2025 | 147/10/0/100 | 0 | 2.9e-11 | 9.7 | 47.61 / 64.43 | 57.15 / 65.66 |
| AAPL | corporation | 10 FY2016-FY2025 | 155/5/0/88 | 0 | 1.2e-10 | 8.3 | 260.82 / 111.25 | 260.74 / 111.22 |
| CVX | corporation | 10 FY2016-FY2025 | 137/19/0/104 | 1 (Cash) | 5.8e-11 | 10.0 | 135.87 / 123.21 | 113.88 / 101.23 |
| JPM | corporation | 10 FY2016-FY2025 | 121/29/0/90 | 1 (Revenue) | 0.0 | 11.5 | -198.39 / -198.39 | -199.01 / -199.01 |
| TRP | - | 40-F message, as expected | - | - | - | 0.1 | - | - |
| XOM | - | KNOWN (section 4) | - | - | - | 0.0 | - | - |

**What moved, and why.**
- **Value.** The only driver or scalar default that changed is `JV_TOGGLE`, 1 -> 0 (the
  new keys `MIN_CASH` as a per-year driver, `REV_RATE`, `REV_CAP` and `GROWTH_CAP` aside). A
  default-by-default diff of OKE, EPD, KNTK, CVX, KMI and WMB against main (d47d3cb) shows
  nothing else. Setting `JV_TOGGLE` back to 1 in Excel gives the 10-23 values for all 12
  built tickers to within 0.05 (the valuation date is `TODAY()`), e.g. OKE 113.05 / 150.42,
  EPD 26.01 / 20.67, KNTK -6.70 / 94.13, CVX 113.89 / 101.23. With the toggle at 0 the DCF
  leaves affiliate distributions out of UFCF and adds equity investments at book in the
  bridge. Most JV holders fall, because PV of distributions exceeds book. KNTK and CVX rise,
  because their book investments exceed it. AAPL and JPM have no JVs and move only by the date.
- **DEBT** is term debt without a tagged revolver. The revolver's history has its own row
  and the forecast draws it to hold minimum cash; no balance check or value moved because of it.
- **JPM coverage** 2 -> 1: the Receivables coverage warning is gone (the bank row is
  still a NOTE in the working-capital assertion), from the coverage-noise guard in ba8c9a2.

### COM check (`Visible=False`, `CalculateFull`, closed without saving)

`out/OKE.xlsx` (corporation) and `out/EPD.xlsx` (partnership), opened read-only with
`DisplayAlerts=False`. No "[Repaired]" caption.

- **Error cells:** zero on every sheet in both workbooks, and zero again in EPD after the
  REV_CAP edit.
- **Labels:** in Model, Drivers, WACC and DCF, EPD has no "share(s)", "shareholder(s)",
  "dividend(s)", "per share" or "EPS"; OKE has no "unit(s)", "unitholder(s)",
  "partner(s)", "per unit", "Distributions paid", "Distribution per unit" or "Distribution
  coverage". The two hits for "unit" in OKE are the column header "Unit" (unit of measure) in
  Model!C4 and Drivers!C4, which is neutral. "Distributions to NCI" and "Distributions from
  affiliates" are the same for both entity types.
- **Drivers year 1 == `forecast.driver_defaults`:** all 15 drivers, max |diff| 1.4e-17 (OKE,
  CAPEX_PCT) and 0.0 (EPD). The scalars equal `scalar_defaults` exactly.
- **Revolver commitment (EPD).** The default (REV_CAP 0, unlimited) draws the revolver to
  1,367.77 / 3,146.16 / 5,360.21 / 8,036.60 / 11,203.75 (FY2026E-FY2030E). Cash holds at
  969 and the shortfall is 0. Then `REV_CAP` (Drivers!C24) is set to 2,801, a quarter of the
  peak need. The revolver caps at 2,801 from FY2027E; FY2027E draws 1,433.23 and then 0.
  Cash goes 969.00 / 623.84 / -1,575.73 / -4,144.75 / -7,092.26. `LIQ_SHORTFALL` reads 0 /
  345.16 / 2,544.73 / 5,113.75 / 8,061.26 (> 0 from FY2027E on). Max |BAL_CHECK| stays
  0.0. Value per unit is unchanged (23.72 / 19.84), because UFCF is unlevered.
- **Red revolver:** the Model revolver row N92:R92 has one expression rule `=N101>0.5`
  (row 101 = `LIQ_SHORTFALL`, relative column) and the shortfall row N101:R101 has
  `greaterThan 0.5`, in both workbooks. As a check beyond the rule,
  `DisplayFormat.Interior.Color` on the revolver cells reads 0xF4CCCC (the fail fill) for
  FY2027E-FY2030E and the normal forecast fill for FY2026E, which matches the shortfall years.
- **Value per share / unit, before -> after this release:** OKE 113.02 / 150.37 -> 105.28 /
  148.23; EPD 26.01 / 20.67 -> 23.72 / 19.84. The whole move is the `JV_TOGGLE` default.

## 7. 2026-12-06 Stage A: quarterly history, notes, AI sheets (branch `quarterly-notes`)

Branch `quarterly-notes` at 16b8163 and after (Task 6 of the Stage A plan). `pytest tests -W
error -m "not network"`: 488 passed (after the 2026-12-07 fix round, section 7.3). The
`.cache/` had expired (7-day TTL), so every build below re-fetched its pages; the seconds are
cold-fetch times. Warm (cached) rebuilds measured on 2026-12-07: OKE 125.0 s with
`--quarters 3 --excel`, ENB 156 s, TRGP 194 s (`--quarters 3`), KNTK 14 s annual only.

### 7.1 Annual-only (`--quarters 0`) must match section 6

```
python scripts/regress.py --quarters 0 --ua "SEC-Model-Framework regression admin@secmodelframework.dev" \
    OKE EPD ET KMI WMB MPLX TRGP KNTK ENB AAPL CVX JPM TRP XOM
```

Result: **13 of 14 pass; exit code 0.** XOM KNOWN (section 4), TRP the 40-F message.
No FAIL check, every `bal` below 1e-6, no `#REF!`. `10-25` is the section 6 column.

| Ticker | Years | P/W/F/S | 10-25 | cov | bal | s | KB |
|---|---|---|---|---|---|---|---|
| OKE | 10 FY2016-FY2025 | 160/0/0/93 | 160/0/0/93 | 0 | 1.5e-11 | 11.0 | 230 |
| EPD | 10 FY2016-FY2025 | 150/10/0/123 | 150/10/0/123 | 0 | 1.5e-11 | 75.9 | 216 |
| ET | 10 FY2016-FY2025 | 160/0/0/105 | 160/0/0/105 | 0 | 2.9e-11 | 81.8 | 251 |
| KMI | 10 FY2016-FY2025 | 151/9/0/135 | 151/9/0/135 | 0 | 1.5e-11 | 81.1 | 241 |
| WMB | 10 FY2016-FY2025 | 160/0/0/70 | 160/0/0/70 | 0 | 1.5e-11 | 80.3 | 235 |
| MPLX | 10 FY2016-FY2025 | 158/2/0/142 | 158/2/0/142 | 0 | 0.0 | 263.2 | 291 |
| TRGP | 10 FY2016-FY2025 | 159/0/0/99 | 159/0/0/99 | 0 | 3.6e-12 | 77.2 | 230 |
| KNTK | 9 FY2017-FY2025 | 143/1/0/90 (see note) | 143/1/0/90 | 0 | 1.8e-12 | 14.3 | 251 |
| ENB | 10 FY2016-FY2025 | 147/10/0/100 | 147/10/0/100 | 0 | 2.9e-11 | 78.0 | 235 |
| AAPL | 10 FY2017-FY2026 | 155/5/0/90 | 155/5/0/88 (FY2016-FY2025) | 0 | 1.2e-10 | 70.5 | 193 |
| CVX | 10 FY2016-FY2025 | 137/19/0/104 | 137/19/0/104 | 1 (Cash) | 5.8e-11 | 72.8 | 207 |
| JPM | 10 FY2016-FY2025 | 121/29/0/90 | 121/29/0/90 | 1 (Revenue) | 0.0 | 179.0 | 229 |
| TRP | 40-F message, as expected | - | - | - | - | 1.5 | - |
| XOM | KNOWN (section 4) | - | - | - | - | 1.4 | - |

- **PASS/WARN/FAIL counts are identical to section 6 for every ticker**, KNOWN_FAILURES
  unchanged (`XOM`). The workbooks are larger (Facts, Notes, Filings and AI Guide sheets
  are written in annual mode too, Facts with annual rows only; Notes has headers only).
- **AAPL** gained its FY2026 10-K (fiscal year ended September 2026, filed after the
  2026-10-25 run), so the 10-year window moved to FY2017-FY2026; P/W/F unchanged at
  155/5/0, two more SKIPs. Data, not code.
- **KNTK** read 142/2/0/89 on its first, cold pass (95.5 s, workbook 247 KB). An immediate
  rerun from the freshly filled cache gave 143/1/0/90 (14.3 s, 251 KB), equal to section 6,
  and the pipeline at 010d329 and at HEAD produce byte-identical check lists and row keys
  for KNTK from the same cache (`q_years=0, notes=False`). The first pass is a transient
  fetch difference during the cold run (a page or the companyfacts file that failed and was
  skipped), not a code change. Recorded here; nothing to fix.
- The `rfile` row-key change (trailing footnote markers dropped from the key, kept in the
  label) moved no annual count: no ticker's 10-K pages repeat a tag with marker-only label
  differences, and the golden annual snapshot test still passes.

### 7.2 Quarterly history (`--quarters 3 --excel`)

```
python scripts/regress.py --quarters 3 --excel --ua "SEC-Model-Framework regression admin@secmodelframework.dev" \
    OKE EPD ET KMI WMB MPLX TRGP KNTK ENB AAPL CVX JPM TRP XOM
```

Result: **13 of 14 pass; exit code 0.** XOM KNOWN, TRP the 40-F message. Every quarterly
assertion holds for every built ticker: each `ytd` period has IS/BS/CF values, a derived
Q4* exists for every fiscal year with a 10-K and a 9M 10-Q, the LTM is present (AAPL: `LTM =
FY`, its latest filing is the FY2026 10-K), zero FAIL checks, >= 5 notes per 10-K and >= 3 per
10-Q, Facts and Notes sheets with rows, no `#REF!`, and **zero Excel error cells in all 12
workbooks** (`--excel`). The WARN count of every ticker equals its annual-only count: the
quarterly checks (BS balances / NI tie / cash roll per year-to-date period, `9M = Q1+Q2+Q3`,
derived-Q4 outlier, discrete-quarter cash roll) added PASS and SKIP rows only.

`10-Q/qp` = 10-Qs read / quarterly periods (quarter, ytd, Q4*, LTM). `notes` = NoteRecords
(notes + MD&A + risk factors over all 10-Ks and 10-Qs used). `s` = cold seconds (the cache
had expired; SEC returned 502/504 on some pages and one DNS failure, each retried with
back-off, which is where OKE's 81 minutes and JPM's 7.9 hours went: see "Transient fetch
failures" below). `value` = DCF perpetuity / exit from Excel, no price.

| Ticker | Years | 10-Q/qp | notes | P/W/F/S | annual P/W/F/S | s | KB | value |
|---|---|---|---|---|---|---|---|---|
| OKE | 10 FY2016-FY2025 | 12/28 | 366 | 234/0/0/93 | 160/0/0/93 | 4,840 | 1,653 | 105.97 / 149.27 |
| EPD | 10 FY2016-FY2025 | 12/28 | 451 | 224/10/0/123 | 150/10/0/123 | 1,154 | 2,194 | 23.78 / 19.88 |
| ET | 10 FY2016-FY2025 | 12/28 | 366 | 234/0/0/107 | 160/0/0/105 | 952 | 2,987 | 26.09 / 16.82 |
| KMI | 10 FY2016-FY2025 | 12/28 | 355 | 225/9/0/135 | 151/9/0/135 | 668 | 1,943 | 14.16 / 13.76 |
| WMB | 10 FY2016-FY2025 | 12/28 | 361 | 230/0/0/74 | 160/0/0/70 | 804 | 1,924 | 21.21 / 33.88 |
| MPLX | 10 FY2016-FY2025 | 12/28 | 452 | 232/2/0/142 | 158/2/0/142 | 1,050 | 2,101 | 118.64 / 69.81 |
| TRGP | 10 FY2016-FY2025 | 12/28 | 479 | 233/0/0/99 | 159/0/0/99 | 1,232 | 1,840 | 20.98 / 67.43 |
| KNTK | 9 FY2017-FY2025 | 12/28 | 397 | 217/1/0/90 | 143/1/0/90 | 993 | 1,408 | 25.60 / 101.00 |
| ENB | 10 FY2016-FY2025 | 12/28 | 459 | 221/10/0/100 | 147/10/0/100 | 1,161 | 1,560 | 47.93 / 64.88 |
| AAPL | 10 FY2017-FY2026 | 9/21 | 252 | 212/5/0/90 | 155/5/0/90 | 516 | 892 | 410.00 / 177.91 |
| CVX | 10 FY2016-FY2025 | 12/28 | 535 | 211/19/0/104 | 137/19/0/104 | 1,216 | 1,438 | 135.95 / 123.20 |
| JPM | 10 FY2016-FY2025 | 12/28 | 664 | 188/29/0/97 | 121/29/0/90 | 28,475 | 2,922 | -185.09 / -185.09 |
| TRP | 40-F message, as expected | - | - | - | - | 0.1 | - | - |
| XOM | KNOWN (section 4) | - | - | - | - | 0.0 | - | - |

28 quarterly periods for a December filer: FY2023, FY2024 and FY2025 each give Q1, 3M, Q2,
6M, Q3, 9M and Q4* (7 x 3 = 21); FY2026 gives Q1, 3M, Q2, 6M, Q3 and 9M (no 10-K yet, so no
Q4*) = 6; plus `LTM FY2026 Q3` = 28. They come from 12 10-Qs (FY2023 Q1 to FY2026 Q3; FY2023
is in the window because `fy > 2025 - 3`). AAPL (September year end, latest filing the FY2026
10-K): 9 10-Qs (FY2024 Q1 to FY2026 Q3), 21 periods, no LTM.

**Deleveraging join (Review Focus 5, narrowed).** Controller ruling (2026-12-07), verbatim:
"The regress join is the "deleveraging" test from the user's own question, so it keeps the largest total-debt DECREASE (not absolute change) — for OKE that is FY2026 Q3 (−4,502), whereas absolute change would pick the FY2023 Q3 Magellan acquisition (+9,208), which is the wrong question. Name the function/assertion `deleveraging_join` and say in §7 that it intentionally narrows Review Focus 5 to decreases. Restore `subsequent` to `DEBT_NOTE_RE` per spec (`debt|credit|liquidity|subsequent`). Also guard double counting: if a line whose label matches `total debt|total borrowings` exists, use it alone instead of summing components."
So `regress.deleveraging_join` intentionally narrows Review Focus 5's "largest change" to the
largest decrease, `DEBT_NOTE_RE` is `debt|credit|liquidity|subsequent`, and a `Total debt` /
`Total borrowings` line, when the balance sheet has one, stands alone instead of the
component sum (`TOTAL_DEBT_RE`). Asserted for OKE, reported for the others (the run below
used `debt|credit|liquidity`; `subsequent` only widens the matches):

| Ticker | Largest total-debt decrease | To | Matching notes (title `debt|credit|liquidity`) |
|---|---|---|---|
| OKE | -4,502 | 2026-09-30 (FY2026 Q3) | Debt |
| EPD | -1,240 | 2022-12-31 (FY2022) | Debt Obligations |
| ET | -1,736 | 2021-12-31 (FY2021) | Debt Obligations |
| KMI | -2,631 | 2019-12-31 (FY2019) | Debt (Notes) |
| WMB | -2,567 | 2017-12-31 (FY2017) | Debt, Banking Arrangements, and Leases; Fair Value Measurements, Guarantees, and Concentration of Credit Risk |
| MPLX | -1,193 | 2025-06-30 (FY2025 Q2) | Debt |
| TRGP | -4,470 | 2019-12-31 (FY2019) | Debt Obligations |
| KNTK | -342 | 2025-12-31 (FY2025) | Debt and Financing Costs |
| ENB | -2,060 | 2025-06-30 (FY2025 Q2) | Debt |
| AAPL | -9,830 | 2024-12-28 (FY2025 Q1) | Debt |
| CVX | -37,781 | 2018-12-31 (FY2018) | Short-Term Debt; Long-Term Debt |
| JPM | -18,889 | 2019-12-31 (FY2019) | Credit Risk Concentrations; Allowance for Credit Losses; Long-term Debt |

Every ticker's join lands on a filing whose notes include a debt note: the Facts -> Notes
join the AI Guide describes works on all twelve.

### COM check (`Visible=False`, `CalculateFull`, closed without saving)

`OKE.xlsx` and `EPD.xlsx` from the `--quarters 3` run, opened read-only with
`DisplayAlerts=False` (script in the task 6 report; the regression's `--excel` had already
asserted zero error cells on all twelve).

- **Error cells:** OKE 16 sheets, 92,359 non-empty cells, 0 error cells; EPD 16 sheets,
  95,538 non-empty cells, 0 error cells.
- **Derived Q4* revenue, by hand** (IS (As Reported), row "Total revenues (Note Q)" for
  OKE, "Revenues" for EPD; the cell formula is `=IF(OR(FY="",9M=""),"",N(FY)-N(9M))`):
  - OKE FY2023 Q4* = 17,677 - 12,442 = **5,235** (Excel 5,235.0); FY2024 Q4* = 21,698 -
    14,698 = **7,000**; FY2025 Q4* = 33,629 - 24,564 = **9,065**.
  - EPD FY2023 Q4* = 49,715 - 35,093 = **14,622**; FY2024 Q4* = 56,219 - 42,018 =
    **14,201**; FY2025 Q4* = 52,596 - 38,803 = **13,793**.
- **LTM revenue, by hand** (`=IF(OR(FY="",YTD="",PRIOR=""),"",N(FY)+N(YTD)-N(PRIOR))`):
  OKE `LTM FY2026 Q3` = 33,629 + 34,122 - 24,564 = **43,187** (Excel 43,187.0); EPD =
  52,596 + 50,603 - 38,803 = **64,396** (Excel 64,396.0).
- **DCF (annual, unchanged by the quarterly columns):** OKE value per share 105.99 /
  149.29 (section 6: 105.28 / 148.23, the move is the valuation date `TODAY()`); EPD value
  per unit 23.79 / 19.88 (23.72 / 19.84).

### Fixes from this run

| Ticker(s) | Symptom | Root cause and fix | Test |
|---|---|---|---|
| OKE | The 10-Q's ending-cash row "Cash and cash equivalents at end of period (a)" and the 10-K's "... end of period" merged as two rows, so the derived cash copies filled each from its own filing. | `rfile._unique_key` drops trailing footnote markers (`(a)`, `(1)`, `(iv)`, `(a)(b)`) from the label part of the key; the label keeps them. | `test_trailing_footnote_marker_is_not_part_of_the_row_key`, `test_rows_differing_only_by_a_footnote_marker_merge_into_one_row` |
| ENB (every 10-Q) | WARN "MD&A not found in primary document" although `ITEM 2. MANAGEMENT'S DISCUSSION ...` is in the body. | The MD&A body cites "Part I, Item 1. Financial Statements" with the reference starting a line 249 characters in; `extract_mdna` took any Item line as the section's end. **Fix:** the end is the next PART heading or the next Item numbered above the section's own (`_section_end`); a lower Item is a cross-reference. ENB FY2024 Q1 MD&A: 53,013 chars. | `test_extract_mdna_cross_reference_to_a_lower_item_does_not_end_the_section` |
| TRGP (10-Ks), EPD FY2023 | WARN "Risk factors not found" (TRGP), both sections affected on other filers. | Inline XBRL renders the heading as adjacent `<span>`s (`Item 1A. Ris` + `k Factors`) and `html_to_text` used `get_text("\n")`, which put every text node on its own line. **Fix:** `html_to_text` walks the tree: inline elements never break a line, table cells are joined with a space, other elements start a line, an empty block is a blank line. The fixture round trip (`PRIMARY.txt`) is unchanged. TRGP FY2025 risk factors: 119,282 chars; EPD FY2023 risk factors found. | `test_html_to_text_keeps_inline_elements_on_one_line`, `test_extract_mdna_heading_split_across_inline_spans` |
| KNTK (annual) | 142/2/0/89 on the cold pass. | Transient (section 7.1); reproduces the baseline on rerun. | - |

Rerun after the two `notes` fixes (`--quarters 3 ENB TRGP`, warm cache): ENB 221/10/0/100,
482 NoteRecords (was 459), **no note warning**; TRGP 233/0/0/99, 496 NoteRecords (was 479),
**no note warning** (the five "Risk factors not found" are gone, FY2017 and FY2022 included).

### 7.3 Fix round (2026-12-07, after review)

| Item | Symptom | Fix | Test |
|---|---|---|---|
| Expense signs (real bug) | `normalize_expense_signs` keyed companyfacts by FY label, so annual IncomeTax (and EPD/KMI NIToNCI) cells were flipped (`-INDEX(...)`) while every quarterly / 9M / Q4* / LTM cell of the same tag fell to the never-negative rule (`+INDEX(...)`): OKE As-Reported FY2025 -1,028 vs FY2025 9M -754 in opposite model signs. | Each non-annual label inherits the flip decision of its fiscal year's annual label for the same tag (`mapping._reference_annual`: the latest 10-K's for the year in progress and the LTM); a different tag keeps the fallback rule. The Mapping row's sign prefix is now uniform across all period columns. | `test_quarterly_labels_follow_the_annual_sign_decision_for_the_same_tag`, `test_quarterly_label_with_another_tag_keeps_its_own_rule`, `test_mapping_sheet_sign_prefix_is_uniform_across_period_columns`; openpyxl check on `out/stage_a/OKE.xlsx` (below) |
| Discrimination gaps | `_annual_subset` as identity and oldest-first 10-Q selection passed every test. | `assert okeq.coverage == oke.coverage`; `quarterly_slots` newest-first test; FakeClient 10-Q/A tests (the amendment wins with all three statements, the original when it lacks them). | `test_quarterly_slots_newest_filed_first_and_amendment_shares_the_slot`, `test_newest_filing_in_a_quarter_slot_wins_when_it_has_all_three_statements` |
| Join ruling | - | `subsequent` restored; `Total debt` line stands alone. | `test_debt_note_regex_includes_subsequent_events_per_spec`, `test_deleveraging_join_uses_a_total_debt_line_alone_when_present` |
| Dropped quarter | Only a progress line. | Also `BuildResult.warnings` ("FY2025 Q3: no 10-Q with all three statements; quarter skipped"): app expander, regress NOTE lines. | `test_quarterly_build_periods_statements_and_checks` |
| Connection failure on a 10-Q | `locate_statements` caught `HTTPError` only, so a DNS / connection failure on one 10-Q failed the build. | Catches `requests.RequestException`; the quarter is skipped with a warning. | `test_connection_failure_on_one_10q_is_a_warning_not_a_failed_build` |
| Deep nesting | `_document_text` recursed per element. | Iterative walk with an explicit stack. | `test_html_to_text_survives_very_deep_nesting` (1,500 levels) |
| Marker case | `(A)` in "Series (A)" was dropped from the row key. | `_TRAILING_MARKER` without `re.I`: lower-case letters, roman numerals, digits only. | `test_uppercase_series_letter_is_not_a_footnote_marker` |

OKE regenerated on the warm cache (`--quarters 3 --excel --out out/stage_a OKE`): 125.0 s warm (103.5 s on an earlier rerun), 234/0/0/93, 12 10-Qs / 28 periods, 370 NoteRecords, zero Excel error cells, join -4,502 to FY2026 Q3 -> `Debt`. openpyxl on `out/stage_a/OKE.xlsx`, Mapping sheet: the IncomeTax row reads `-INDEX(` in all 38 period columns (FY2016-FY2025 and the 28 quarterly columns), InterestExpense `-INDEX(` in all 38, NIToNCI and Revenue `INDEX(` in all 38: no mixed row.

### 7.4 Final whole-branch review fixes (2026-12-07)

- **AI Guide follows the join ruling.** Example 1 now asks for the quarter with the largest
  total-debt *decrease* (deleveraging), says to take the maximum for increases, to use a
  `total debt` / `total borrowings` line alone when the balance sheet has one and otherwise to
  sum the debt / borrowing / commercial paper / notes payable lines excluding debt issuance
  costs, to keep one row per line_key and period_end preferring `reported`, and to report the
  span between the two balance-sheet dates. "Largest absolute change" is gone.
- **Facts labels disambiguated.** A dimension-member row (line_key `...|oke_CommoditySalesMember`)
  carries the member in its label (`Total revenues (Note Q) [CommoditySales]`); the 18 columns
  are unchanged. The guide says rows can share a label, that `|...Member` marks a breakdown,
  never to sum rows that share a label, to select by line_key / xbrl_tag, and that totals are
  the rows without a member. OKE had 197 (statement, label, period) groups with more than one
  line_key, EPD 225, AAPL 165; the member rows are the bulk of them (current / non-current
  lines sharing a label remain, distinguished by line_key).
- **Golden snapshot on the pipeline's call shape.** The golden test is parametrised over the
  plain call (no `periods`) and the pipeline's annual-only call (`periods` = the annual
  periods, `notes=[]`, `model_values`); both reproduce the golden sheets. `oke_build.annual_only`
  now injects one companyfacts fact (`IncomeTaxExpenseBenefit` FY2024 +998 / FY2025 +1,028,
  `oke_build.golden_facts`), which flips IncomeTax in both years; the Mapping row reads
  `-INDEX(` in both fiscal-year columns. That changed exactly two cells of the digest (Mapping
  D14 and E14, the IncomeTax FY2024 / FY2025 formulas gained the `-`), so the golden was
  regenerated from a `git worktree` of 28d5f29 with the same fact injected (same command as
  the file's docstring); every other cell, width, hidden column and freeze pane is unchanged.
- **Minors.** Cover / AI Guide quarterly window adds "LTM: none — FY<latest> is the latest
  twelve months" when the latest filing is a 10-K; `companions.period_dict` carries
  `fallback_recipe`; a quarter is reported "skipped" only when no column at all survives
  (its 9M / Q3 periods covered by a later filing's comparatives are not a skip); a located 10-Q
  statement page without a report table (`parse_rfile` ValueError) is a warning and skips that
  filing; annual As-Reported cells are filled from annual forms only, so a 10-Q's prior-FYE
  comparative (753.0 against the 10-K's 752.867 for OKE FY2022 intangibles) never supplies an annual cell; the AI Guide
  units paragraph says "per unit" / "MM units" for a partnership; `write_md` always titles the
  file with the ticker; README/regress/acceptance wording as listed in the review.

### Known limitations (documented, not fixed)

- **CVX 10-Ks and JPM (all 22 filings, 10-Ks and 10-Qs): "MD&A not found".** CVX's 10-Qs
  are found; JPM's 10-Qs point to the MD&A the same way as its 10-Ks. Their Item 7 (10-Q:
  Item 2) holds only a pointer ("The index
  to Management's Discussion and Analysis ... is on page 25"; JPM: "appears on pages
  48-163") and the MD&A body follows later under the bare title, interleaved with page
  headers repeating it, with no Item heading of its own. The spec's ruling (section 7 and
  Review Focus 4) is best effort with a WARN; the notes from the R-pages are the guaranteed
  path and are complete for both (CVX 535 NoteRecords, JPM 664). Risk factors are found for
  both. A pointer-aware rule (take the bare-title section after a short Item 7) was not
  added: on JPM it would also swallow the financial statements that follow the MD&A in the
  same document.
- **Transient fetch failures.** The run met several `502 Bad Gateway` / `504 Gateway
  Time-out` responses and one DNS failure from `www.sec.gov`; each note page that failed
  after the client's three retries is a warning (`note 13 'INCOME TAXES' not fetched`) and
  the build goes on. The 7.9-hour JPM build is the cost of the back-off on a 10-year, 12
  10-Q, 664-note filer during an SEC slow spell, not of the parser (a warm rebuild is under
  a minute). The notes count per filing is still >= 5 / >= 3 everywhere.
- **A quarter with no readable 10-Q** keeps its periods only when a later filing's
  comparatives cover them; otherwise the quarter is recorded as a warning
  (`BuildResult.warnings`, the app's note-warnings expander, a regress NOTE line).
- **The model stays annual** (Stage A); quarterly data lives on the As-Reported, Facts and
  Notes sheets and in the companions.
