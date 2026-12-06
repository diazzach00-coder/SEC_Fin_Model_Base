# Stage A: Quarterly History, Notes, AI Tables — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Pull every 10-K and 10-Q in the window, show quarterly as-reported history (with derived discrete cash-flow quarters, Q4 and LTM as live formulas), capture every note plus MD&A/risk factors, and add flat `Facts`/`Notes`/`Filings`/`AI Guide` sheets and companion JSON/MD so Claude in Excel can join numbers to filing text. The annual Model/Drivers/WACC/DCF sheets and annual-only mode are untouched.

**Architecture:** Periods replace fiscal-year labels in merge/mapping/as-reported (`Period(end, months, label, kind)`); derived periods carry a recipe (`minus(a, b)` or `ltm(fy, ytd, ytd_prior)`) that the As-Reported writer renders as formulas; a new `sec_model/notes.py` fetches and flattens note R-pages and best-effort MD&A; a new `sec_model/workbook/ai_sheets.py` writes the four flat sheets; the pipeline builds annual periods exactly as today and appends quarterly periods when `q_years > 0`.

**Tech Stack:** unchanged.

**Spec:** `docs/superpowers/specs/2026-12-05-quarterly-notes-ai-design.md` (§7a rulings bind; Stage A scope = §5.1–5.5, §5.7, §6, companions; NOT §5.6).

## Global Constraints

- All earlier Global Constraints (deps, SEC client, millions, Excel styling, no Data Tables, no `#REF!`, `UserFacingError` only, no sector words, Excel == Python where a Model cell exists).
- **Annual-only mode is byte-for-byte unchanged in behaviour**: with `q_years=0` and `notes=False`, `build()` produces the same mapping, checks, forecast and sheet set as `main` today (the regression on the 14-ticker list must pass unchanged; the two new flags default to `q_years=3`, `notes=True` in the app but the regression runs both modes).
- Period labels (exact): annual `FY2025`; quarter `FY2026 Q3`; year-to-date as filed `FY2026 9M` (`3M`/`6M`/`9M`); derived quarter `FY2026 Q4*`; LTM `LTM FY2026 Q3`. Derived labels carry `*` in sheet headers and `source="derived"` in data.
- Excel cell text ≤ 32,767 chars: notes are chunked; `part`/`parts` columns.
- Workbook cap 40 MB: see spec §3 truncation rule.
- Commit trailer `Co-Authored-By: Claude Fable 5.1 <noreply@anthropic.com>`.

## Review Focus

1. A 10-Q with `3 Months Ended` and `9 Months Ended` IS groups and a 9M-only CF → quarterly IS reads the 3M column directly, CF Q3 = 9M − 6M across two filings, both accessions recorded. Test in Task 3.
2. Q4 derived = 10-K FY − Q3 10-Q 9M for every IS/CF row; BS Q4 = 10-K BS; a derived Q4 revenue 3× the other quarters triggers the WARN. Test in Task 3.
3. A note longer than 32,767 characters lands as consecutive rows `part 1 of n … part n of n` with no character lost (concatenation equals the original). Test in Task 4.
4. A primary document whose Item headings only appear in the table of contents (no body split possible) → WARN, build continues, no MD&A rows. Test in Task 4.
5. Claude-in-Excel style join: given `Facts`, the quarter with the largest total-debt change; given `Notes`, the rows for that quarter's filing with `debt|credit|liquidity|subsequent` in the title — exist and are non-empty for OKE. Test in Task 6 (regression assertion).

## Shared types (added to `sec_model/types.py` in Task 1)

```python
@dataclass(frozen=True)
class Period:
    end: date
    months: int | None          # None = instant (BS); 3/6/9/12 durations
    label: str                  # "FY2025", "FY2026 Q3", "FY2026 9M", "FY2026 Q4*", "LTM FY2026 Q3"
    kind: str                   # "annual" | "quarter" | "ytd" | "derived_q" | "ltm"
    fy: int
    q: int | None               # 1-4 for quarter/derived_q, None for annual/ytd(=q of the ytd end)/ltm(q of latest)
    recipe: tuple | None = None # ("minus", label_a, label_b) | ("ltm", fy_label, ytd_label, ytd_prior_label) | None
    @property
    def is_derived(self) -> bool: ...

@dataclass
class NoteRecord:
    ticker: str; accession: str; form: str; filing_date: date; period_end: date
    fy: int; q: int | None; note_no: int; title: str; text: str; r_file_url: str
    chars: int; truncated_in_workbook: bool = False
```
`MergedStatement` gains `periods: list[Period]` (ordered as the sheets show them) while keeping `fy_labels`/`fy_ends` (annual subset) for every existing caller; `MergedRow.values` is keyed by `Period.label`; `sources` keyed by label and, for derived periods, `SourceRec` lists both accessions in `accession` joined by `+`.

---

### Task 1: Periods, 10-Q filings, fiscal-quarter labels

**Files:** Modify `sec_model/types.py`, `sec_model/edgar.py`. Create `sec_model/periods.py`. Tests: `tests/test_periods.py`, `tests/test_edgar.py`.

**Interfaces:**
- `edgar.list_filings(client, cik, forms=("10-K","10-K/A","10-KT","10-Q","10-Q/A")) -> list[Filing]` (same reading of `recent` + paginated files; `list_annual_filings` becomes a thin wrapper and keeps its 40-F rule).
- `periods.fiscal_quarter(report_date: date, fye_month: int, fye_day: int) -> tuple[int, int]` → `(fy, q)` where fy = the fiscal year the quarter belongs to (year of the fiscal year end that follows the report date) and q by months after the prior FYE, nearest month (52/53-week safe).
- `periods.annual_periods(fy_labels, fy_ends) -> list[Period]` (kind annual, `recipe=None`).
- `periods.quarterly_periods(filings: list[Filing], fye_month, fye_day, q_years: int, latest_fy: int) -> list[Period]` → for each 10-Q in the last `q_years` fiscal years (fy > latest_fy − q_years): the `ytd` period of that 10-Q (`FY2026 9M`, months = 3·q) and the `quarter` period (`FY2026 Q3`, months 3) for q in 1..3; plus for each fiscal year that has a 10-K and a Q3 10-Q the `derived_q` period `FY2026 Q4*` with recipe `("minus", "FY2026", "FY2026 9M")`; discrete quarters whose 3M column may be absent (CF) get `recipe=("minus", "FY2026 9M", "FY2026 6M")` as the fallback recipe stored on the period; Q1's fallback recipe is None (3M == Q1). Finally the `ltm` period for the latest quarter with recipe `("ltm", "FY2025", "FY2026 9M", "FY2025 9M")`. Ordered oldest → newest, quarters before their ytd twin, Q4* after Q3, LTM last.
- `select_periods(annual: list[Period], quarterly: list[Period]) -> list[Period]` = annual + quarterly (annual first).

- [ ] **Step 1: Failing tests** — `test_fiscal_quarter_december_fye` (2026-09-30 → (2026, 3)); `test_fiscal_quarter_may_fye` (ORCL: 2026-02-28 with FYE May 31 → (2026, 3); 2025-08-31 → (2026, 1)); `test_fiscal_quarter_53_week` (Jan 2 report date, FYE Dec → Q4 of prior fy); `test_quarterly_periods_labels_and_recipes` (hand-built filings → the exact label list and recipes above); `test_list_filings_includes_10q_and_keeps_40f_rule`.
- [ ] **Step 2–4: FAIL → implement → PASS (full suite)** → **Step 5: Commit** `feat: periods, fiscal-quarter labels, 10-Q filing list`

---

### Task 2: 10-Q fixtures and merge by period

**Files:** Modify `scripts/fetch_fixtures.py` (add `--quarterly` to also save the latest 10-Q: `FilingSummary.xml`, `IS.htm`, `BS.htm`, `CF.htm`, the first three note R-pages as `NOTE_01.htm`…, and the first 300 KB of the primary document as `PRIMARY.htm` trimmed at a tag boundary), `sec_model/merge.py`, `sec_model/types.py` (MergedStatement.periods). Fixtures: `tests/fixtures/OKE_10Q/…`, `tests/fixtures/EPD_10Q/…`. Tests: `tests/test_rfile.py` (10-Q columns), `tests/test_merge.py`.

**Interfaces:**
- `merge_statements(parsed, periods: list[Period], *, fy_labels=None, fy_ends=None) -> MergedStatement`: when `periods` is given, a parsed column matches a period on `(end, months)` exactly (`ytd` periods match 3/6/9-month columns; `quarter` periods match 3-month columns with that end; `annual` 12; BS instant for all duration periods of the same end); the supplier rule is per period (newest filing covering that period's IS and CF columns and its BS; for `ytd` periods the CF column is the ytd column; for `quarter` periods a CF column is not required — a quarter's CF is derived in Task 3). Derived periods (`derived_q`, `ltm`) are left with `None` values here (Task 3 fills them). `fy_labels`/`fy_ends` still accepted for the old call shape and converted via `annual_periods`.
- `MergedStatement.periods`, `.labels()`; `fy_labels`/`fy_ends` remain the annual subset.

- [ ] **Step 1: Fetch fixtures** for OKE and EPD latest 10-Q; commit them.
- [ ] **Step 2: Failing tests** — `test_10q_is_has_3m_and_9m_columns` (OKE_10Q IS: columns include (2026-09-30, 3), (2025-09-30, 3), (2026-09-30, 9), (2025-09-30, 9)); `test_10q_cf_is_9m_only`; `test_merge_by_period_matches_ytd_and_quarter`; `test_quarter_period_supplier_needs_is_and_bs_only`; `test_old_fy_call_shape_unchanged` (same result as before for an annual-only input).
- [ ] **Step 3–5: FAIL → implement → PASS** → **Step 6: Commit** `feat: merge statements by period; 10-Q fixtures`

---

### Task 3: Derived quarters, LTM, quarterly checks

**Files:** Create `sec_model/derive.py`. Modify `sec_model/checks.py`. Tests: `tests/test_derive.py`, `tests/test_checks.py`.

**Interfaces:**
- `derive.fill_derived(stmt: MergedStatement) -> MergedStatement`: for each period with a recipe, compute every non-abstract row's value: `minus` → `a − b` when both present (None if either missing); `ltm` → `fy + ytd − ytd_prior`; BS statements: `derived_q` copies the 10-K BS (recipe target `FY2026`), `ltm` copies the latest quarter BS. Quarter periods whose matched 3M column was absent (CF, and IS when a filer omits 3M) use their fallback recipe. Sets `sources[label] = SourceRec(accession="<a>+<b>", form="derived", ...)`.
- `checks.run_checks(..., periods=None)`: when periods are present, per `ytd` period: BS balances, NI ties (IS 3M? no — the CF NI is ytd, so the tie uses the IS **ytd** column), cash roll on the ytd column; per `quarter` period: BS balances; per fiscal year with Q1..Q3 quarters and a 9M ytd: `9M = Q1+Q2+Q3` WARN for revenue and net income; per `derived_q`: `derived Q4 outlier` WARN when |Q4 revenue| > 2 × max(|Q1..Q3|); a discrete-quarter cash roll (WARN) `CF beginning(Q) + net change(Q) = CF ending(Q)` using derived quarters. Check names (exact): existing ones with the period label in `fy`, plus `"YTD = sum of quarters"`, `"Derived Q4 outlier"`, `"Cash roll-forward (discrete quarter)"`.

- [ ] **Step 1: Failing tests** — Review Focus 1 and 2 cases on hand-built merged statements shaped like OKE_10Q; LTM arithmetic; BS copy rules; the three new checks' PASS/WARN/SKIP.
- [ ] **Step 2–4: FAIL → implement → PASS** → **Step 5: Commit** `feat: derived discrete quarters, Q4 and LTM; quarterly checks`

---

### Task 4: Notes and MD&A extraction

**Files:** Create `sec_model/notes.py`. Modify `sec_model/edgar.py` (`note_reports(reports) -> list[ReportEntry]` = `MenuCategory == "Notes"` in filing order, excluding titles matching `^(insider trading|pay vs|cybersecurity)`), `scripts/fetch_fixtures.py` (already saves NOTE_*.htm and PRIMARY.htm in Task 2). Tests: `tests/test_notes.py`.

**Interfaces:**
- `notes.parse_note_page(html, *, ticker, filing: Filing, fy, q, note_no, r_file_url) -> NoteRecord`: title = the page's first bold/heading text or the FilingSummary ShortName (caller passes it); text = headings as lines, paragraphs separated by blank lines, tables flattened `| cell | cell |` one row per line, `[n]` markers and `&nbsp;` removed, whitespace collapsed, `defref` anchors' text kept.
- `notes.chunk(text, limit=32000) -> list[str]` splitting at paragraph boundaries, never mid-word; `"".join(chunks) == text`.
- `notes.extract_mdna(primary_html, form) -> dict[str, str]` → `{"MD&A": text, "Risk factors": text}` (10-K: Item 7, Item 1A; 10-Q: Part I Item 2, Part II Item 1A): normalise to text, find all matches of `(?im)^\s*item\s+(1a|2|7)\.?\s`, keep the LAST match for each that is followed by ≥ 2,000 characters before the next `^\s*item\s+\d` heading; return `{}` when nothing qualifies.
- `notes.collect(client, filing, reports, *, ticker, fy, q, include_mdna=True, progress) -> tuple[list[NoteRecord], list[str]]` (records, warnings).

- [ ] **Step 1: Failing tests** — parse the three OKE_10Q note fixtures (titles match the FilingSummary ShortNames; the Debt note text contains "revolving" or "senior notes"; a table row flattened with pipes); chunking round-trip on a 100k synthetic text (Review Focus 3); MD&A split on `OKE_10Q/PRIMARY.htm` (finds Item 2 with > 2,000 chars) and on a synthetic TOC-only document (returns `{}`, Review Focus 4); `note_reports` filter.
- [ ] **Step 2–4: FAIL → implement → PASS** → **Step 5: Commit** `feat: notes and MD&A extraction`

---

### Task 5: Workbook — periods on As-Reported/Mapping; Facts, Notes, Filings, AI Guide; companions

**Files:** Modify `sec_model/workbook/asreported.py`, `mapping_sheet.py`, `meta.py` (Cover: quarterly window, notes count; Filings table gains form/quarter), `build.py` (sheet order; `notes`, `facts` args; size cap). Create `sec_model/workbook/ai_sheets.py`, `sec_model/companions.py`. Tests: `tests/test_workbook_asreported.py`, `tests/test_ai_sheets.py`, `tests/test_companions.py`.

**Interfaces:**
- `write_as_reported(wb, stmt, sheet_name, entity_type)`: columns = `stmt.periods` in order; annual block, a 2-char divider column, then quarterly block; headers for `ytd` normal, `quarter` normal, `derived_q`/`ltm` italic with `*`; derived period cells are **formulas** over the sheet's own cells per the recipe (`=IFERROR(N(F12)-N(E12),"")` style with blank-safety; BS copies reference the source column); a legend line under the title: "* derived: Q4 = FY − 9M; discrete quarters = YTD differences; LTM = FY + YTD − prior YTD".
- `write_mapping(...)`: value and key columns per period (same formulas as today, per period column).
- `ai_sheets.write_facts(wb, facts_rows)`, `write_notes(wb, note_rows)`, `write_filings(wb, filing_rows)`, `write_ai_guide(wb, info)` with the exact column lists from spec §5.7; `facts_rows` built by `ai_sheets.facts_from(statements, model_values, periods, meta)` where `model_values` is the `forecast.compute` output (annual, unchanged) and the annual Model lines are included with `source="forecast"` for forecast labels; every As-Reported row for every period with `source` reported/derived.
- `companions.write_json(path, payload)`, `companions.write_md(path, notes, filings)`, `companions.bundle_zip(xlsx_bytes, json_bytes, md_bytes, ticker) -> bytes`.
- `build_workbook(..., periods, notes: list[NoteRecord], facts_rows, filings_rows, q_years, notes_on)`: sheet order per spec §6; size cap: after writing, if the in-memory estimate (sum of cell text lengths) exceeds 40 MB, rewrite `Notes` keeping full text only for notes whose period is inside the quarterly window and the first 2,000 chars otherwise, set `truncated_in_workbook`.

- [ ] **Step 1: Failing tests** — As-Reported quarterly layout and a derived cell formula string; Mapping per-period; Facts row count = Σ rows×periods + model lines×columns and a spot row (OKE_10Q revenue FY2026 Q3 value, accession); Notes chunk rows and sheet headers; Filings rows; AI Guide contains the three example questions and the join columns; companions JSON round-trips and MD has one `##` per filing; the cap rule with a synthetic 45 MB notes set.
- [ ] **Step 2–4: FAIL → implement → PASS** → **Step 5: Commit** `feat: period-aware As-Reported/Mapping; Facts, Notes, Filings, AI Guide sheets; companion files`

---

### Task 6: Pipeline, app, regression, acceptance

**Files:** Modify `sec_model/pipeline.py` (`build(..., q_years=3, notes=True, companions=True)`; `BuildResult` gains `periods, notes, facts_rows, filings_rows, json_bytes, md_bytes, zip_bytes`), `app.py` (sidebar per spec §4; Notes tab with search; download button serves the zip when companions are on), `scripts/regress.py` (`--quarters N` default 0 → when > 0 asserts: every `ytd` period has IS/BS/CF, derived Q4 present for each full year, LTM present, zero FAIL, notes ≥ 5 per 10-K and ≥ 3 per 10-Q, `Facts`/`Notes` row counts > 0, and the Review Focus 5 join for OKE), `README.md` (quarterly window, notes, the four AI sheets, how to ask Claude in Excel, companions), `docs/superpowers/plans/2026-10-22-acceptance-run.md` (section 7).

- [ ] **Step 1:** Pipeline wiring with the offline fixture test extended (OKE annual fixture + OKE_10Q fixture → 1 quarterly period set, notes parsed, sheets present) and an annual-only test asserting the sheet set and check counts equal today's.
- [ ] **Step 2:** App changes + AppTest updates.
- [ ] **Step 3:** Regression: annual-only (`--quarters 0`) on the 14-ticker list must match the 2026-10-25 table; then `--quarters 3` on the list; fix root causes with tests; COM check on OKE and EPD (zero error cells; derived Q4 formulas compute; LTM = FY + YTD − prior YTD on one row by hand).
- [ ] **Step 4:** Acceptance doc section 7; README; commit.
