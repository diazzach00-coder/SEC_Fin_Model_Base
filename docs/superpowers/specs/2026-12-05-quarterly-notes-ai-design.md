# Quarterly history, filing notes, and AI-readable tables — Design

Date: 2026-12-05
Status: approved 2026-12-05 — shipping in two stages (A: history + notes + AI sheets; B: quarterly forecast + DCF)
Builds on: `2026-10-22-three-statement-model-design.md` (annual model) and
`../plans/2026-10-25-general-purpose.md` (sector-neutral release).

## 1. Intent

The user now works in equity research. Three things the current tool lacks:

1. **Quarterly history.** The model runs on 10-Ks only. ER work is quarterly:
   the last twelve quarters with Q4 derived from the fiscal year, an LTM
   column, and a forecast that starts with the next eight quarters.
2. **The notes.** The numbers are in the workbook; the explanations are not.
   An analyst who sees a debt balance drop 30% in one quarter wants the debt
   note, the subsequent-events note and the liquidity discussion for that
   quarter, in the same file.
3. **AI-readable tables.** Claude in Excel (and any model reading the
   workbook) must be able to answer "I noticed a deleveraging spike in Q3 —
   is there anything in the notes for those quarters about it?" That needs
   every number and every note keyed by the same period and filing, laid out
   as flat tables rather than formatted statements.

The demo moment: open the workbook, ask Claude in Excel the question above,
and get back the note text for the right quarters with the filing cited.

## 2. Goals, non-goals, anti-goals

**Goals**
- Pull every 10-K and 10-Q in the chosen window (default: 10 fiscal years
  annual, last 3 fiscal years quarterly), in order.
- Quarterly statements: as-reported, by tag, with Q4 derived; an LTM column;
  tie-outs per quarter (BS balances, NI ties, cash roll, 9M = Q1+Q2+Q3
  where the filing gives both).
- A forecast of 8 quarters then 3 annual years, balancing by construction,
  driven by the same Revenue Streams block (now quarterly) and drivers.
- Every note to the financial statements from every pulled filing, plus
  MD&A and risk factors when they can be located, stored per filing per
  note.
- Flat tables (`Facts`, `Notes`, `Filings`) designed for an AI assistant
  reading the open workbook, plus companion `.json` and `.md` files.
- Everything that exists today keeps working: annual-only mode is the
  quarterly mode with 0 quarterly years.

**Non-goals**
- 8-K / earnings releases, transcripts, press releases.
- Segment-level *history* from the segment note (text is captured; numbers
  are not parsed into the model).
- Banks, insurers, REITs (unchanged).
- A quarterly WACC/DCF: valuation stays annual, built off the annual
  out-years and the LTM.

**Anti-goals**
- A quarterly model that only "balances annually". Each forecast quarter's
  balance sheet ties.
- Q4 shown as if it were reported. Derived Q4 is labelled derived and shows
  which 10-K and which 9-month 10-Q it came from.
- Notes text silently truncated. Excel cells hold 32,767 characters; long
  notes are chunked with a visible `part 2 of 3` marker, and the full text
  is always in the companion files.
- Notes that cannot be matched to a period. Every note row carries the
  filing's period end and fiscal quarter label.

## 3. Constraints

- Same stack and SEC fair-access rules. The per-ticker fetch count grows to
  roughly 40 filings × (1 summary + 3 statements + ~12 notes) ≈ 650 pages;
  cold builds of a 10-year/3-quarter-year ticker may take 3–4 minutes. The
  app shows per-filing progress; the disk cache makes re-runs fast.
- Workbook size: notes for 10 years of 10-Ks and 12 10-Qs can be 2–5 MB of
  text. Hard cap per workbook: 40 MB; above it, notes older than the
  quarterly window keep only their first 2,000 characters in the workbook
  (full text stays in the companion `.json`).
- Excel cell text limit 32,767 characters (chunking).

## 4. User flow (changes only)

Sidebar additions: **Quarterly history (fiscal years)** slider 0–5 default
3; **Forecast quarters** fixed at 8 and **Forecast years after** 3 (not
user-editable in this release); a checkbox **Include notes and MD&A**
(default on); a checkbox **Write companion JSON/MD** (default on).

Progress shows each filing as it is parsed (`FY2026 Q3 10-Q 0001039684-26-000039
→ IS R4, BS R2, CF R6, 12 notes`). The download bundle is a `.zip` when
companions are on (`{TICKER}_model.xlsx`, `{TICKER}_notes.md`,
`{TICKER}_data.json`), else the `.xlsx` alone.

A new preview tab **Notes** lists notes by filing with a search box.

## 5. Data pipeline (changes)

### 5.1 Filings
`list_filings(client, cik)` returns 10-K/10-K/A/10-KT **and** 10-Q/10-Q/A.
Quarterly selection: the last `q_years` fiscal years' 10-Qs plus the 10-K
that closes each of those years. Fiscal quarters are labelled from the
company's fiscal year end: a filing whose `reportDate` is 3 months after
FYE is Q1, etc. (`fiscal_quarter(report_date, fye_month) -> (fy, q)`); 52/53-week
filers are placed by nearest month.

### 5.2 Statement pages on a 10-Q
Same `FilingSummary.xml` route. 10-Q statement pages carry two column groups
(`3 Months Ended`, `9 Months Ended`) for the IS and one (`9 Months Ended`)
for the CF; the BS is instant. The existing parser already keys columns by
`(end, months)`; nothing changes there.

### 5.3 Periods and merge
A **period** is `(end: date, months: int | None)`; labels: `FY2025`,
`FY2025 Q3`, `LTM FY2025 Q3`. `merge_statements` is generalised from
`fy_labels/fy_ends` to `periods: list[Period]`; a column matches a period
exactly on `(end, months)`. The supplier rule stays: each period's three
statements come from one filing (the newest that covers that period's IS
and CF columns and its BS).

Derived quarters (`derive_q4`): for each fiscal year with a 10-K and a
9-month 10-Q, Q4 (3-month) = FY − 9M for every IS and CF row; BS Q4 = the
10-K balance sheet. Q4 rows carry `source="derived"` with both accessions.
Where a company reports 6-month and 3-month (not 9M) cumulative columns the
same subtraction applies at each quarter (Q2 = 6M − 3M, Q3 = 9M − 6M) when
the filing lacks a discrete 3-month column.

LTM: for the latest quarter, LTM = last FY + YTD(this year) − YTD(last
year) per IS/CF row; BS = latest quarter. Labelled `LTM`, `source="derived"`.

### 5.4 Checks (quarterly)
Per quarter: BS balances; NI ties IS=CF (CF is cumulative on a 10-Q, so
the tie uses the cumulative column); cash roll on the cumulative column;
`9M = Q1+Q2+Q3` (WARN) where discrete quarters exist; derived Q4 sanity:
|Q4| ≤ 2 × max(|Q1..Q3|) for revenue, else WARN "derived Q4 outlier".

### 5.5 Notes
From each filing's `FilingSummary.xml`, every report with
`MenuCategory == "Notes"` (not Policies, Tables, Details) is fetched and
parsed to plain text: headings kept as lines, tables flattened to
pipe-separated rows (`| label | 2025 | 2024 |`), footnote markers removed,
whitespace collapsed. Each note record:

```
NoteRecord(ticker, accession, form, filing_date, period_end, fy, q (None for 10-K),
           note_no (1-based order in the filing), title, text, r_file_url,
           chars, truncated_in_workbook: bool)
```

**MD&A and risk factors** come from the primary document: the HTML is
converted to text and split on `Item N.` headings found in the body (not the
table of contents: take the *last* occurrence of each heading that is
followed by ≥ 2,000 characters before the next Item heading). Captured items:
10-K Items 1A and 7; 10-Q Items 2 and 1A (Part II). Stored as `NoteRecord`s
with `note_no = 0` and titles `MD&A` / `Risk factors`. If the split fails
the filing gets a WARN and the primary document is skipped (never the whole
build).

### 5.6 Model (quarterly)
Columns, left to right: annual history (`FY2016 … FY2025`, as today), then
quarterly history (`FY2023 Q1 … FY2026 Q3`, derived Q4s marked), `LTM`,
then forecast quarters (`FY2026 Q4E … FY2028 Q3E`, 8), then annual
forecast years (`FY2029E … FY2031E`). The model spec gains a period type per
column; a line's formula may differ by period type:

- Quarterly forecast formulas (new): revenue stream rows grow off the
  **same quarter a year earlier** (`Line(key, lag=4)`) by the driver
  `REV_GROWTH` (seasonality is inherited); costs as % of revenue; D&A and
  capex % of revenue (quarterly); interest = `INT_RATE/4 × opening debt`;
  tax = rate × pretax; distributions per quarter = DPU/4 × units (or the
  declared quarterly DPU if the latest 10-Q gives it); working capital days
  on a 91.25-day quarter; revolver and minimum cash as today per column.
- Annual forecast years: the existing annual formulas, with the first
  annual year's opening balances = the last forecast quarter's balance
  sheet and its growth base = the trailing four forecast quarters summed.
- Ratios: quarterly margins and YoY growth (`lag=4`); LTM ratios.
- The balance check holds in every column.

Drivers: one column per forecast period (8 quarters + 3 years); year-1
defaults from history as today; quarterly defaults = annual defaults for
rates and percentages (interest and D&A quarterly formulas divide by 4 where
the driver is an annual rate).

Python evaluator: columns become `Period` objects; `Line(key, lag)` steps
columns of the same period type (a quarterly lag of 4 steps four quarterly
columns; an annual lag of 1 steps one annual column; the first annual
forecast year's `lag=1` reads the "trailing four quarters" helper line).

### 5.7 AI-readable tables (new sheets)

**`Facts`** — one row per (statement, line, period): `ticker, statement,
line_key, label, xbrl_tag, period_label, period_end, months, fiscal_year,
fiscal_quarter, value, unit, currency, source (reported|derived|forecast),
accession, form, filing_date, r_file_url`. Includes every As-Reported row
(all periods) and every Model line (history and forecast), so a question
about "debt in Q3 2024" can be answered from one sheet. Values are numbers
(not formulas) written at build time; a note on the sheet says forecast
values are a snapshot of the defaults at build time and the Model sheet is
live.

**`Notes`** — one row per note (chunked): `ticker, accession, form,
filing_date, period_end, fiscal_year, fiscal_quarter, note_no, title,
part, parts, chars, text, r_file_url`. Sorted by period then note number.
An Excel table with autofilter and frozen header; text column width 120,
wrap off.

**`Filings`** — one row per filing: `accession, form, filing_date,
period_end, fiscal_year, fiscal_quarter, statements_found (IS/BS/CF),
notes_count, mdna_found, primary_doc_url`.

**`AI Guide`** — a one-screen sheet, first after Cover, written for an
assistant reading the workbook: what each sheet holds, the column meanings,
period label conventions (`FY2025 Q3`, derived Q4, LTM), how to join
`Facts` to `Notes` (on `fiscal_year` + `fiscal_quarter`, or on `accession`),
units ($MM), and three worked example questions with the join to use.

**Companions**: `{TICKER}_data.json` (`{"ticker", "built_at", "periods":[…],
"facts":[…], "notes":[…], "filings":[…]}`) and `{TICKER}_notes.md`
(filings in order, `## FY2026 Q3 10-Q (filed 2026-11-04)` then
`### Note 5 — Debt` and the text).

## 6. Workbook layout (changes)
Sheet order: Cover, AI Guide, Checks, Model, Revenue Streams, Drivers, WACC,
DCF, Facts, Notes, Filings, Mapping, IS/BS/CF (As Reported), Sources. The
As-Reported sheets gain the quarterly columns after the annual ones with a
visual divider column; derived Q4 and LTM headers are italic with a `*`
and a legend line.

## 7. Decisions made here (my calls)
- Quarterly window default 3 fiscal years; annual window unchanged (10).
- Q4 is derived, never fetched from a "fourth quarter" 10-K page (none
  exists). Companies that report discrete Q4 figures in the 10-K are still
  derived for consistency.
- Forecast: 8 quarters + 3 annual years, fixed in this release.
- Valuation stays annual: DCF year 1 = the first annual forecast year's
  figures built from the trailing four forecast quarters; LTM multiples are
  shown.
- MD&A/risk factors are best-effort with a WARN; notes from R-pages are
  the guaranteed path.
- Workbook cap 40 MB with the truncation rule in §3.
- Companion files are opt-out, zipped with the workbook.
- The regression script gains `--quarters` and asserts per-quarter checks,
  notes count ≥ 5 per 10-K, and the Facts/Notes sheets' row counts.

## 7a. Builder-check rulings (2026-12-05)

- **Cash flow quarters are discrete, derived from year-to-date.** A 10-Q cash
  flow statement is cumulative (3M, 6M, 9M). The As-Reported sheets carry
  the year-to-date columns exactly as filed, labelled `FY2026 3M / 6M / 9M`;
  the Model's quarterly columns use discrete quarters: Q1 = 3M, Q2 = 6M −
  3M, Q3 = 9M − 6M, Q4 = FY − 9M, computed as live formulas over the
  As-Reported columns (so they are `source="derived"` with both accessions
  recorded). The IS uses the filed 3-month columns where they exist and the
  same subtraction where they do not. Checks: the NI tie and the cash roll
  run on the year-to-date column (what the filing asserts); a second cash
  roll runs on the derived discrete quarters (WARN level, since it compounds
  two filings' rounding).
- **Derived figures are live formulas, never typed numbers.** Q4, LTM and
  the discrete cash-flow quarters are formulas over As-Reported cells on the
  Mapping sheet, so repointing a key still flows through. The `Facts` sheet
  is the one place values are snapshotted (by design, for the AI reader),
  and its `AI Guide` says so.
- **Forecast quarters run to a fiscal year end.** Eight quarters, extended
  to the end of the fiscal year that contains the eighth (8–11 columns), so
  every quarterly forecast year is a whole year and the annual columns start
  on a clean fiscal year. The remaining quarters of the current fiscal year
  are the stub year.
- **DCF uses the quarters.** Valuation date = today; net debt and units from
  the latest balance sheet (the last 10-Q when quarterly mode is on). DCF
  year 1 = the stub (remaining quarters of the current fiscal year, summed,
  with the stub fraction = months remaining / 12); year 2 = the next full
  quarterly fiscal year summed; later years = the annual forecast columns.
  The template's stub mechanics already exist; the stub cash flow now comes
  from real quarters instead of a fraction of a full year.
- **Annual-only mode is unchanged.** With 0 quarterly years the forecast is
  today's N annual years (slider 3–7, default 5) and today's DCF; the
  regression baselines for that mode must not move. The 8-quarter forecast
  applies only when quarterly history is on.
- **Shipping in stages is the user's call** (see the question put to him):
  Stage A = quarterly history + notes + `Facts`/`Notes`/`Filings`/`AI Guide`
  sheets + companions (what the Claude-in-Excel demo needs); Stage B =
  quarterly forecast + DCF stub. Stage A alone keeps today's annual forecast
  and DCF untouched.

## 8. Testing and acceptance
- Parser: 10-Q IS with 3M/9M groups (OKE fixture to add), CF 9M-only, BS.
- Merge: periods keyed `(end, months)`; supplier rule per period; Q4
  derivation; LTM; the 52/53-week quarter placement.
- Forecast: quarterly balance by construction across 8 quarters then annual;
  `lag=4` seasonality; the annual hand-off from the trailing four quarters.
- Notes: a 10-Q `FilingSummary` + three note R-pages as fixtures; chunking
  at 32,767; MD&A split on one real 10-K and one 10-Q primary document.
- Acceptance: the existing 14-ticker list with `--quarters 3`; OKE and
  EPD workbooks opened in Excel; one scripted "Claude in Excel" style
  check: given the Facts sheet, find the quarter with the largest debt
  change and pull the Notes rows for that quarter's filing whose title
  matches `debt|credit|liquidity|subsequent` — the regression asserts
  those rows exist and are non-empty.

## 9. Left to the builder
- Exact text-flattening rules for note tables; the MD&A heading regex.
- Column widths, dividers and legend wording on the As-Reported sheets.
- JSON schema details beyond the top-level keys above.
- How the Drivers sheet presents 11 forecast columns (quarters then years)
  readably.
