# SEC 3-Statement Model Builder

Type a US stock ticker and get a linked, formula-driven Excel model built from the company's
own SEC filings: income statement, balance sheet and cash flow statement, a forecast, a cost
of capital (WACC) and a discounted cash flow (DCF) valuation. The app reads the as-reported
financial statements from each 10-K and 10-Q on SEC EDGAR, lines them up across years and
quarters, checks that they tie out, captures every note to the financial statements with the
MD&A, and writes the workbook. It works for any US-GAAP filer, whether a corporation
(shares, dividends) or a partnership (units, distributions); the words in the workbook follow
the entity type. No API key or paid data is needed.

The forecast is a mechanical starting point built from the company's history. It is meant to be
edited by an analyst, not trusted as it comes.

## Quick start

1. Clone the repository (`git clone https://github.com/diazzach00-coder/SEC_Fin_Model_Base.git`,
   or download the ZIP from GitHub) and open a terminal in it. You need Python 3.10 or newer.
2. Install the dependencies: `pip install -r requirements.txt`
3. Start the app: `streamlit run app.py`, then open `http://localhost:8501`.
4. In the sidebar type a **ticker** (for example `AAPL`) and your **name and email**
   (for example `Jane Doe jane@example.com`). The SEC requires requests to identify the person
   making them, so use your real details.
5. Click **Build model** and wait for the progress log to finish. A first (cold) run with
   three years of quarterly history and notes fetches some 600 pages per ticker under the
   SEC's request throttle and took 9 to 20 minutes per ticker in our runs (longer when the SEC
   returns 502/504 errors, which are retried); a rerun from the disk cache takes about 2 to 3
   minutes; annual only, under a minute warm. Then click **Download model bundle (.zip)**. The zip is named `{TICKER}_3Stmt_{YYYY-MM-DD}.zip`
   and holds `{TICKER}_model.xlsx`, `{TICKER}_data.json` and `{TICKER}_notes.md` (see
   "Quarterly history, notes and the AI sheets"). With "Write companion JSON/MD" off the
   button downloads the `.xlsx` alone.

Other sidebar settings: years of history (2 to 15, default 10), **quarterly history** in
fiscal years (0 to 5, default 3; 0 = annual only), forecast years (3 to 7, default 5),
**Include notes and MD&A** (default on), **Write companion JSON/MD** (default on), a
**Market inputs** box (share or unit price, beta, risk-free rate, market risk premium; leave
the price at 0 to enter it later in the workbook), and **CIK override (advanced)** (a CIK is
the SEC's company ID number) for the case described under Limitations. Downloaded SEC pages
are cached in `.cache/`, so running the same ticker again is fast.

## What you get

| Sheet | Contents |
|---|---|
| **Cover** | Company, CIK, fiscal year end, currency, entity type (corporation or partnership), years pulled, the quarterly window, the filings used, a count of check results, and links to every sheet |
| **AI Guide** | One screen written for an assistant reading the workbook: what each sheet holds, the period labels, the units and how to join numbers to notes |
| **Checks** | Every data check with the two numbers compared, the tolerance and a note |
| **Model** | Income statement, balance sheet and cash flow on one sheet, history then forecast, all linked, with ratios underneath and a balance check row |
| **Revenue Streams** | 25 rows each for revenue and operating cost by stream (segment, product, region, asset), by forecast year; row 1 is a placeholder that grows the company total |
| **Drivers** | Forecast assumptions by year (growth, margins, capex, tax, interest, working-capital days, payout, minimum cash) plus the model switches |
| **WACC** | Cost of equity (CAPM, the standard risk-and-return formula), cost of debt, capital weights, beta selection and a sensitivity grid; the share or unit price lives here |
| **DCF** | Unlevered free cash flow, terminal value, bridge to equity, value per share or unit, and sensitivity grids made of ordinary formulas (no Excel Data Tables) |
| **Facts** | Every number in the workbook as one flat row per statement, line and period (values snapshotted at build time), with the XBRL tag, the filing and a link to the SEC page |
| **Notes** | Every note to the financial statements, the MD&A and the risk factors of every filing used, as text, one row per note (long notes split into parts) |
| **Filings** | One row per filing used: form, accession, filing date, period end, fiscal year and quarter, statements found, notes count, whether the MD&A was found |
| **Mapping** | One row per model concept, with the as-reported line it was taken from in each period, and an editable key to repoint it |
| **Income Statement, Balance Sheet, Cash Flow (As Reported)** | Every line of the filing in its original order and indentation, with the SEC's numbers: the fiscal years, then the quarterly columns |
| **Sources** | Form, accession number, filing date and link to the SEC report page (R-file) for each statement and fiscal year (annual columns; the quarterly provenance is in Facts and Filings) |

Colour legend, used on every sheet:

- **Blue text**: a number taken from the SEC data (reached through the Mapping sheet) or typed in.
- **Black text**: a formula.
- **Yellow fill**: an input you can overwrite.
- **Green fill**: a key result, such as value per share or unit.
- **Light-blue fill**: forecast columns.
- **Red**: a failed check or a cash shortfall.

The file has formulas and no stored results, so you need Excel (or another spreadsheet app that
calculates formulas) to see numbers: previewers and readers that do not calculate (for example
`openpyxl` with `data_only=True`) show empty cells.

## Quarterly history, notes and the AI sheets

**Quarterly window.** "Quarterly history (fiscal years)" pulls the 10-Qs of the last N
completed fiscal years plus the year in progress (default 3) and adds their columns to the
three As-Reported sheets after the annual ones, in this order for each fiscal year: `FY2026 Q1`, `FY2026 3M`, `FY2026 Q2`, `FY2026 6M`,
`FY2026 Q3`, `FY2026 9M`, `FY2026 Q4*`. The `3M`/`6M`/`9M` columns are the year-to-date
figures exactly as filed (a 10-Q cash flow statement is cumulative). The `Q` columns are
discrete quarters: the filed three-month column where the filing has one (income statement),
otherwise the difference of two year-to-date columns (cash flow, Q2 = 6M − 3M, Q3 = 9M − 6M).
`Q4*` is derived as the 10-K year less the 9M column, and `LTM FY2026 Q3` (last twelve
months) as FY + YTD − prior YTD; both appear only when the filings allow them. Every derived
cell is a live formula over the As-Reported cells on the same sheet (the `*` in the header and
the legend line mark them), so repointing a key still flows through. The quarterly checks
(balance sheet balances, net income tie and cash roll on the year-to-date columns, `9M =
Q1+Q2+Q3`, a derived-Q4 outlier warning, a discrete-quarter cash roll) are listed on the
Checks sheet with the annual ones. The Model, Drivers, WACC and DCF sheets stay annual in this
release; a quarter whose 10-Q cannot be read is skipped (the progress log says so) unless a
later filing's comparative columns cover it.

**Notes and MD&A.** With "Include notes and MD&A" on, every note to the financial statements
of every 10-K and 10-Q used (the filing's "Notes" pages on EDGAR) is captured as plain text,
tables flattened to `| label | 2025 | 2024 |` rows, plus the MD&A (Management's Discussion and
Analysis) and, from 10-Ks, the risk factors, read from the filing's main document. MD&A
capture is best effort: when a document's section headings cannot be found the build goes on
with a warning (listed under "note warnings" in the app). A note longer than Excel's cell
limit is split into consecutive rows (`part 1 of 3` and so on) with nothing lost. Past 40 MB
of note text, notes older than the quarterly window keep only their first 2,000 characters in
the workbook; the companion JSON always has the full text.

**The four AI sheets.** `Facts`, `Notes`, `Filings` and `AI Guide` exist so an assistant
(Claude in Excel, or any tool that reads a sheet) can join numbers to filing text without
understanding the model's layout:

- `Facts` — one row per statement, line and period, with `period_label`, `period_end`,
  `fiscal_year`, `fiscal_quarter`, `value`, `unit`, `source` (`reported`, `derived` or
  `forecast`), the XBRL tag, the filing's accession and the link to the SEC page. The Model
  lines (history and forecast) are included as `statement = Model`. Values are numbers
  written at build time; the Model sheet is the live one. Rows can share a label: a
  `line_key` ending in `|...Member` is a segment or dimension breakdown and its label carries
  the member in brackets (`Total revenues [CommoditySales]`); never sum rows that share a
  label, select by `line_key` or `xbrl_tag`.
- `Notes` — one row per note (or part): `fiscal_year`, `fiscal_quarter` (blank for a 10-K),
  `note_no` (0 for the MD&A and risk factors), `title`, `text`, `accession`, `r_file_url`.
- `Filings` — one row per filing used.
- `AI Guide` — the conventions above in plain words, with worked example questions.

Join `Facts` to `Notes` on `fiscal_year` + `fiscal_quarter` (or on `accession`). Example, in
Claude in Excel with the workbook open: *"I noticed a major deleveraging spike — is there
anything in the notes for those quarters about it?"* The assistant filters `Facts` to the
balance sheet's debt lines, finds the quarter with the largest decrease by `period_end`, takes
that row's `fiscal_year` and `fiscal_quarter`, and reads the `Notes` rows for the same quarter
whose title matches debt, credit, liquidity or subsequent events (plus the MD&A row,
`note_no` 0). This is the "deleveraging" join the regression script asserts for OKE: it keeps
the largest total-debt *decrease*, not the largest absolute change (for OKE the absolute
change would be the 2023 Magellan acquisition, which is the wrong question), and when the
balance sheet has a "Total debt" / "Total borrowings" line it uses that line alone instead of
summing the components.

**Companions.** With "Write companion JSON/MD" on, the download is a zip:
`{TICKER}_model.xlsx` (the workbook), `{TICKER}_data.json` (`ticker`, `built_at`, `periods`,
`facts`, `notes` with full text, `filings`; dates as ISO strings) and `{TICKER}_notes.md`
(one `## FY2026 Q3 10-Q (filed 2026-11-04)` section per filing, the MD&A and risk factors
first, then `### Note 5 — Debt` and its text). The JSON and Markdown are for tools that read
files rather than spreadsheets.

**Limitations of this part.** Q4 is always derived, even when a 10-K prints a fourth-quarter
table. Quarterly columns exist only where a 10-Q was read or a later filing's comparatives
cover the quarter, so a company's first quarters in the window can be missing. Discrete cash
flow quarters and the LTM compound two filings' rounding, so their cash roll is a WARN-level
check. Note text is the filing's XBRL rendering: footnote markers are removed and tables are
flattened, so wide tables read best in the companion files. The MD&A is found by its
heading; filings whose headings only appear in the table of contents, or whose Item 7 holds
only a pointer to an MD&A printed later under a bare title (Chevron's and JPMorgan's 10-Ks),
yield no MD&A row (a note warning says so; the notes themselves are still complete).

## How to use the model

**Revenue Streams.** Overwrite row 1 ("Total company (placeholder)") or add your own streams
in the rows below it, in both the revenue block and the operating cost block, for each forecast
year. Blank rows count as zero. The Model sheet uses the two totals. Row 1 grows last year's
revenue by the Drivers revenue growth and sets cost as a percent of revenue, so with no edits
you get a consolidated forecast. A reconciliation block under the tables compares your
streams with the last reported year.

**Drivers.** Year 1 of each driver is a formula over the company's history (for example a
three-year average or last year's value); later years copy the year before. Overwrite any cell.
Revenue growth and cost percent drive only the placeholder row. Debt issuance and other
operating items start at zero. Minimum cash defaults to last year's cash, and the revolver
(the company's revolving credit line) interest rate defaults to the term-debt rate.

**The switches** (at the bottom of the Drivers sheet; the first two are a 1/0 dropdown):

- **JV toggle** (`JV_TOGGLE`): 1 counts equity-method earnings (the share of profit from
  joint ventures and other affiliates) inside EBITDA (earnings before interest, tax,
  depreciation and amortization), which suits partnerships and joint-venture-heavy companies;
  0 (default) keeps them below EBITDA.
- **Hold working capital flat** (`WC_HOLD`): 1 keeps receivables, inventory and payables at last
  year's balances so working capital does not move cash; 0 (default) uses the day-count drivers.
- **Revolver commitment** (`REV_CAP`): the most the revolver can borrow. It draws to keep cash
  at the minimum cash driver and repays when cash is above it. 0 (default) means unlimited. If a commitment is too small, cash falls below the minimum and the shortfall
  row on the Model sheet turns red.
- **Cap on default growth rates** (`GROWTH_CAP`, default 15%) limits the default revenue and
  payout growth drivers.

**Price and beta.** On the WACC sheet, enter the share or unit price in the yellow box in the
right-hand block, and the risk-free rate and market risk premium on the left. The beta you
type is "Observed beta" in the beta selection block further down (cell C34); the "Beta" cell
at the top is a formula that follows the "Select beta for model" dropdown (Observed or
Industry). The DCF sheet reads all of these from the WACC sheet. With no price
the WACC uses a 55% equity weight, which you can change, and the value-versus-price line says
"enter price".

**Reading the Checks sheet.** Filter the Status column. PASS is fine, WARN is worth a look
and FAIL means two figures that should agree do not. A failed check does not stop the build:
it is counted on the Cover sheet and shown in red. SKIP means a check could not be evaluated
(an input was missing); SKIPs are not problems by themselves.

**Repointing a Mapping key.** Each concept (for example Revenue or Receivables) is matched to
a line of the filing by its XBRL tag (the standard name filers attach to each figure), or by
its label when the tag is unusual. If the match is wrong or missing, go to the Mapping sheet,
find the concept, and in the yellow "Key" cell of the year paste the row key of the right line
from column A of the matching As-Reported sheet (column A is hidden: unhide it first by
selecting columns A-B, right-clicking and choosing Unhide). The value and everything
downstream update. A status of UNMAPPED means no line was found.

## Checks

Run on every build for each fiscal year. Differences are measured against a tolerance of the
larger of 1 (in millions) or 0.5% of the larger figure, to allow for rounding.

| Check | What it tests | Level when it fails |
|---|---|---|
| BS balances | Total assets equal total liabilities and equity | FAIL |
| NI ties IS=CF | Net income on the income statement equals the first line of the cash flow statement | FAIL |
| Cash roll-forward | Opening cash plus the net change equals ending cash; opening is the prior year's ending cash | FAIL (WARN if only the cash definition changed between filings) |
| CF cash vs BS cash | Cash flow ending cash equals balance sheet cash | WARN (the cash flow figure often includes restricted cash, cash held back for a specific purpose) |
| Subtotal | The indented lines above a "Total ..." row add up to it | WARN |
| API cross-check | Revenue, net income, total assets and operating cash flow against the SEC's companyfacts data (its XBRL facts API) | WARN, FAIL if more than 5% apart |
| Coverage | All three statements are present each year and the key lines (revenue, operating income, D&A, cash, total debt) are mapped | WARN |

## Limitations

- **The model is annual.** Quarterly history appears on the As-Reported, Facts and Notes
  sheets; the Model, Drivers, WACC and DCF sheets use the fiscal years only. Quarterly history
  covers 10-Qs; no 8-Ks or proxy statements are read.
- **The "deleveraging" join looks for decreases only.** The regression script's OKE check finds the quarter with the largest total-debt *decrease*, not the largest absolute change (for OKE that is FY2026 Q3, −4,502; absolute change would pick the FY2023 Q3 Magellan acquisition, a debt increase). It prefers a "Total debt" line when the balance sheet has one, and matches note titles on debt, credit, liquidity or subsequent events. Ask Claude for increases explicitly if that is what you want.
- **Foreign filers (Forms 40-F and 20-F) are not supported.** They have no US-GAAP XBRL
  statements; the app says so and stops.
- **Non-US-dollar reporters are shown unconverted.** The currency is read from the filing and
  labelled on every sheet (for example "CAD MM"); any price you enter must use that currency.
- **Banks are not modelled.** Their statements have no revenue or receivables in the usual
  sense, so the forecast and DCF are not meaningful.
- **Predecessor history.** After a merger or reorganisation, older years may belong to the
  predecessor company. Each year is consistent on its own, but growth across the break is not
  meaningful.
- **A new holding company can have no filings yet.** If a ticker now points to a successor
  that has filed no 10-K (ExxonMobil was one), find the old company's CIK number on EDGAR and
  enter it in "CIK override (advanced)".
- **Each year's three statements come from one filing**: the newest that covers all three for
  that year. A restatement that appears only in a later filing's comparative columns is not used.
- **Subtotal checks are mostly SKIP**, because many statements do not indent the lines under a
  total. Treat the other checks as the real tests.
- **Unusual tagging can leave a concept UNMAPPED.** The Mapping sheet and the coverage
  warnings show where; repoint it as described above.
- Market inputs are typed in by hand; no live market data is used.

## For developers

```bash
pip install -r requirements-dev.txt
python -m pytest tests -W error
```

`requirements-dev.txt` includes `requirements.txt` plus pytest, so one install covers both.

Tests marked `network` read real SEC pages from the `.cache/` folder and are skipped when it is
absent. The code is in `sec_model/` (reading and merging filings, `mapping.py` and
`concepts.py` for the concept matching, `model_spec.py` for the model written once as
formulas, `checks.py`, and `workbook/` for the Excel sheets); `app.py` is the Streamlit
interface and `streamlit_app.py` a one-line entry point for hosting.

The regression script builds live workbooks for a list of tickers and asserts sanity limits
(balance, interest and tax rates, working capital, unit counts); add `--excel` to recalculate
each file in Excel on Windows and check for error cells:

```bash
python scripts/regress.py --ua "Jane Doe jane@example.com" AAPL CVX OKE
python scripts/regress.py --ua "Jane Doe jane@example.com" --cik XOM=34088 XOM
```

Design and plans are in `docs/superpowers/`: the original design spec (historical) in `specs/`,
and the general-purpose release plan, the build plans and the acceptance-run results (per-ticker
results and known limitations) in `plans/`.

## Data source and fair use

All data comes from SEC EDGAR, free and without a key: the ticker list
(`sec.gov/files/company_tickers.json`), each company's filing list (`data.sec.gov/submissions`),
the financial-report pages of each 10-K (`sec.gov/Archives/edgar/data`), and the companyfacts
API (`data.sec.gov/api/xbrl/companyfacts`) for cross-checks only. The app follows the SEC's
[fair-access policy](https://www.sec.gov/os/accessing-edgar-data): it sends your name and
email as the User-Agent, limits its request rate and caches pages on disk. Please keep it that
way if you change the code.

Built with Streamlit, pandas, openpyxl and Beautiful Soup.

For education and research only; not financial advice. Check the data against the official
filings before relying on it.
