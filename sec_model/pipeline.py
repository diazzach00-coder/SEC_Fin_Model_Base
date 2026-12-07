"""Run one ticker end to end: EDGAR -> statements -> mapping -> checks -> model -> .xlsx."""
import logging
import re
from collections.abc import Callable
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import requests

from .checks import API_CONCEPTS, run_checks, summarize
from .companions import bundle_zip, payload, write_json, write_md
from .companyfacts import (dei_shares_outstanding, fill_from_facts, fy_values,
                           load_companyfacts, unit_hint_from_facts)
from .derive import fill_derived
from .edgar import (ANNUAL_FORMS, choose_source_filing, company_for_cik, list_filings,
                    parse_filing_summary, resolve_ticker, select_filings_by_fy)
from .forecast import compute, driver_defaults, scalar_defaults
from .http import SecClient
from .labels import detect_entity_type
from .mapping import coverage_warnings, normalize_expense_signs, resolve
from .merge import designated_suppliers, merge_statements
from .model_spec import build_spec
from .notes import collect as collect_notes
from .periods import annual_periods, covered_periods, quarterly_periods, quarterly_slots, select_periods
from .rfile import parse_rfile
from .types import (CheckResult, Filing, MarketInputs, MergedStatement, NoteRecord, Period,
                    UserFacingError)
from .workbook.ai_sheets import facts_from, filing_row
from .workbook.build import build_workbook, fye_text

log = logging.getLogger(__name__)

STYPES = ("IS", "BS", "CF")
API_STATEMENT = {"Revenue": "IS", "NetIncome": "IS", "TotalAssets": "BS",
                 "OperatingCashFlow": "CF"}
TOO_FEW_YEARS = "Fewer than two fiscal years with full XBRL statements found."
FILL_TAGS = {
    "DilutedUnits": ["WeightedAverageLimitedPartnershipUnitsOutstandingDiluted",
                     "WeightedAverageNumberOfDilutedSharesOutstanding"],
    "UnitsOutstanding": ["dei:EntityCommonStockSharesOutstanding", "CommonStockSharesOutstanding",
                         "LimitedPartnersCapitalAccountUnitsOutstanding"],
}


@dataclass
class BuildResult:
    company: str
    ticker: str
    cik: int
    currency: str
    fy_labels: list[str]
    fcst_labels: list[str]
    statements: dict[str, MergedStatement]
    mapping: dict
    checks: list[CheckResult]
    coverage: list[str]
    forecast: dict
    xlsx: bytes
    log: list[str]
    bal_check_max: float = 0.0
    driver_defaults: dict = field(default_factory=dict)
    scalar_defaults: dict = field(default_factory=dict)
    da_basis: str = ""
    dropped_years: list[str] = field(default_factory=list)
    company_fye: str = ""
    entity_type: str = "corporation"    # "corporation" | "partnership" (labels.detect_entity_type)
    # Quarterly history, notes and companions (Stage A). ``periods`` is every period, annual
    # first; ``notes`` the NoteRecords (10-K and 10-Q notes, MD&A, risk factors);
    # ``facts_rows`` / ``filings_rows`` the Facts / Filings sheet rows; ``warnings`` the
    # non-fatal notes problems (pages not fetched, MD&A not found); the companion bytes are
    # None when companions are off.
    q_years: int = 0
    periods: list[Period] = field(default_factory=list)
    notes: list[NoteRecord] = field(default_factory=list)
    facts_rows: list[dict] = field(default_factory=list)
    filings_rows: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    json_bytes: bytes | None = None
    md_bytes: bytes | None = None
    zip_bytes: bytes | None = None


def build(ticker: str, user_agent: str, n_years: int = 10, n_fcst: int = 5,
          market: MarketInputs = MarketInputs(), progress: Callable[[str], None] = print,
          cache_dir=Path(".cache"), *, client=None, cik_override: int | None = None,
          q_years: int = 3, notes: bool = True, companions: bool = True) -> BuildResult:
    """Build the workbook for ``ticker``. Every failure reaches the caller as a
    ``UserFacingError``; unexpected ones are logged with their traceback first.

    ``client`` (anything with ``get_json``/``get_text``) replaces the SEC client, in which
    case ``user_agent`` and ``cache_dir`` are unused. ``cik_override`` (a positive CIK)
    skips ticker resolution, e.g. for a successor holding company whose ticker maps to a
    CIK with no 10-K yet (XOM in 2026: history is under the predecessor CIK 34088).

    ``q_years`` fiscal years of quarterly history (10-Qs; 0 = annual only), ``notes``
    captures every filing's notes and MD&A / risk factors, ``companions`` writes the JSON
    and Markdown companions and the zip. With ``q_years=0`` and ``notes=False`` the
    statements, mapping, checks and forecast are exactly the annual build's.
    """
    t = ticker.strip().upper()
    try:
        if not t:
            raise UserFacingError("Enter a ticker.")
        if client is None:
            client = SecClient(user_agent, cache_dir)
        return _Run(t, client, progress, cik_override or None).run(
            n_years, n_fcst, market, q_years=max(0, int(q_years)), notes_on=bool(notes),
            companions=bool(companions))
    except UserFacingError:
        raise
    except Exception as e:
        log.exception("Build failed for %s", t)
        raise UserFacingError(f"Build failed for {t}: {type(e).__name__}. See server log.") from e


class _Run:
    def __init__(self, ticker: str, client, progress: Callable[[str], None],
                 cik_override: int | None = None):
        self.ticker, self.client, self.progress = ticker, client, progress
        self.cik_override = cik_override
        self.log: list[str] = []
        self.no_filing: set[str] = set()   # FYs none of whose filings has all three statements
        self.located: dict[str, dict] = {}  # accession -> {stype: ReportEntry} of parsed filings
        self.quarters: dict[str, tuple[int, int]] = {}   # 10-Q accession -> (fy, q)
        self.warnings: list[str] = []      # quarters skipped; notes problems are added later
        self.unread: list[tuple[int, int]] = []   # (fy, q) slots with no readable 10-Q

    def say(self, msg: str) -> None:
        self.log.append(msg)
        self.progress(msg)

    def run(self, n_years: int, n_fcst: int, market: MarketInputs, *, q_years: int = 0,
            notes_on: bool = False, companions: bool = False) -> BuildResult:
        t, client = self.ticker, self.client
        if self.cik_override:
            cik = int(self.cik_override)
            company = company_for_cik(client, cik)
            self.say(f"Using CIK override {cik} -> {company} for {t}")
        else:
            cik, company = resolve_ticker(client, t)
            self.say(f"Resolved {t} -> {company} (CIK {cik})")

        try:
            all_filings = list_filings(client, cik)
        except UserFacingError as e:   # "CIK 123 files Form 40-F ..." -> "OKE files Form 40-F ..."
            raise UserFacingError(re.sub(r"^CIK \d+ ", f"{t} ", str(e))) from None
        filings = [f for f in all_filings if f.form in ANNUAL_FORMS]
        tenq = [f for f in all_filings if f.form not in ANNUAL_FORMS]
        if not filings:
            raise UserFacingError(f"No 10-K filings found for {t}.")
        by_fy = select_filings_by_fy(filings, n_years)
        self.say(f"Found {len(filings)} annual filings; checking {len(by_fy)} fiscal years")

        facts = self._companyfacts(cik)
        unit_hint = unit_hint_from_facts(facts)
        parsed = self._parse_filings(by_fy, unit_hint)
        fy_labels, fy_ends, dropped = self._fiscal_years(parsed, by_fy, n_years)

        used = [(f, s) for f, s in parsed.values() if f.fy_label in fy_ends]
        annual = annual_periods(fy_labels, fy_ends)
        q_used = self._parse_quarterlies(tenq, annual, fy_ends[fy_labels[-1]], q_years,
                                         unit_hint) if q_years > 0 else []
        quarterly = covered_periods(
            quarterly_periods(tenq, annual, fy_ends[fy_labels[-1]].month,
                              fy_ends[fy_labels[-1]].day, q_years),
            [s["IS"] for _, s in used + q_used], annual) if q_years > 0 else []
        periods = select_periods(annual, quarterly)
        covered = {p.label for p in quarterly}
        for fy, qn in self.unread:        # a slot nothing covers, not even comparatives
            if f"FY{fy} Q{qn}" not in covered and f"FY{fy} {3 * qn}M" not in covered:
                self.warnings.append(f"FY{fy} Q{qn}: no 10-Q with all three statements; "
                                     "quarter skipped")
        if quarterly:
            self.say(f"Quarterly periods: {quarterly[0].label} to {quarterly[-1].label} "
                     f"({len(quarterly)} columns)")
            all_used = used + q_used
            suppliers = designated_suppliers(all_used, periods=periods)
            merged = {st: merge_statements([(f, s[st]) for f, s in all_used], periods,
                                           suppliers=suppliers) for st in STYPES}
            pre = resolve(merged)
            statements = {st: fill_derived(m, mapping=pre) for st, m in merged.items()}
        else:
            suppliers = designated_suppliers(used, fy_ends)
            statements = {st: merge_statements([(f, s[st]) for f, s in used], fy_labels,
                                               fy_ends, suppliers)
                          for st in STYPES}
        currency = statements["IS"].currency

        mapping = normalize_expense_signs(
            resolve(statements), lambda tag: fy_values(facts, tag, currency))
        for concept, tags in FILL_TAGS.items():
            mapping[concept] = fill_from_facts(mapping, facts, concept, tags, "shares")
        # Coverage, the API cross-check inputs, the model history and the forecast read the
        # annual subset: the model is annual (Stage A).
        annual_mapping = _annual_subset(mapping, fy_labels)
        coverage = coverage_warnings(annual_mapping, statements)
        self.say(f"Mapping: {len(coverage)} coverage warning{'' if len(coverage) == 1 else 's'}")

        checks = run_checks(statements, mapping,
                            _facts_values(annual_mapping, facts, currency, statements),
                            periods=periods)
        n = summarize(checks)
        self.say(f"Checks: {n['PASS']} PASS, {n['WARN']} WARN, {n['FAIL']} FAIL, {n['SKIP']} SKIP")

        history = {c: {fy: cv.value for fy, cv in years.items()}
                   for c, years in annual_mapping.items()}
        latest_ppe = mapping.get("NetPPE", {}).get(fy_labels[-1])
        da_basis = ("ppe" if latest_ppe is not None and latest_ppe.status != "UNMAPPED"
                    and latest_ppe.value is not None else "revenue")
        entity_type = detect_entity_type(mapping, fy_labels[-1])
        self.say(f"Entity type: {entity_type}")
        spec = build_spec(da_basis, entity_type)
        drivers = driver_defaults(spec, history, fy_labels)
        scalars = scalar_defaults(spec, history, fy_labels)
        last_year = fy_ends[fy_labels[-1]].year
        fcst_labels = [f"FY{last_year + i}E" for i in range(1, n_fcst + 1)]
        forecast = compute(spec, history, fy_labels, fcst_labels)
        bal = max((abs(forecast["BAL_CHECK"].get(fy) or 0.0) for fy in fcst_labels), default=0.0)
        self.say(f"Forecast {'balances' if bal < 1e-6 else 'does NOT balance'} "
                 f"(max |check| {bal:.4f})")

        notes, warnings, filings_rows = self._notes_and_filings(used + q_used, notes_on)
        warnings = self.warnings + warnings
        facts_rows = facts_from(statements, forecast, periods, {
            "ticker": t, "currency": currency, "entity_type": entity_type,
            "fy_labels": list(fy_labels), "fcst_labels": list(fcst_labels),
            "fy_ends": dict(fy_ends), "spec": spec})
        xlsx = build_workbook(
            company=company, ticker=t, cik=cik, currency=currency, fy_labels=fy_labels,
            fcst_labels=fcst_labels, fy_ends=fy_ends, statements=statements, mapping=mapping,
            checks=checks, spec=spec, drivers=drivers, scalars=scalars, market=market,
            basic_units=_basic_units(facts, fy_labels[-1]),
            filings_per_fy=_filings_per_fy(statements, fy_labels),
            periods=periods, notes=notes, facts_rows=facts_rows, filings_rows=filings_rows,
            model_values=forecast, q_years=q_years, notes_on=notes_on)
        self.say(f"Workbook built ({len(xlsx) // 1024} KB)")
        json_bytes = md_bytes = zip_bytes = None
        if companions:
            json_bytes = write_json(payload(t, periods, facts_rows, notes, filings_rows))
            md_bytes = write_md(notes, filings_rows, ticker=t)
            zip_bytes = bundle_zip(t, xlsx, json_bytes, md_bytes)
            self.say(f"Companions: {t}_data.json ({len(json_bytes) // 1024} KB), "
                     f"{t}_notes.md ({len(md_bytes) // 1024} KB); zip "
                     f"{len(zip_bytes) // 1024} KB")

        return BuildResult(
            company=company, ticker=t, cik=cik, currency=currency, fy_labels=fy_labels,
            fcst_labels=fcst_labels, statements=statements, mapping=mapping, checks=checks,
            coverage=coverage, forecast=forecast, xlsx=xlsx, log=self.log,
            bal_check_max=bal, driver_defaults=drivers, scalar_defaults=scalars,
            da_basis=da_basis, dropped_years=dropped, company_fye=fye_text(fy_ends[fy_labels[-1]]),
            entity_type=entity_type, q_years=q_years, periods=periods, notes=notes,
            facts_rows=facts_rows, filings_rows=filings_rows, warnings=warnings,
            json_bytes=json_bytes, md_bytes=md_bytes, zip_bytes=zip_bytes)

    # -- steps ----------------------------------------------------------------
    def _companyfacts(self, cik: int) -> dict:
        try:
            return load_companyfacts(self.client, cik)
        except requests.HTTPError:
            self.say("Companyfacts API unavailable; API cross-checks will be skipped")
            return {}

    def _parse_filings(self, by_fy: dict[str, list[Filing]], unit_hint) -> dict:
        """accession -> (Filing, {stype: ParsedStatement}) for each FY's chosen filing;
        a filing chosen for several years is parsed once."""
        parsed: dict[str, tuple[Filing, dict]] = {}
        for fy, candidates in by_fy.items():
            chosen = choose_source_filing(self.client, candidates)
            if chosen is None:           # reported by _fiscal_years (it may still be covered)
                self.no_filing.add(fy)
                continue
            filing, located = chosen
            self.say(f"{fy}: {filing.form} {filing.accession} -> " + _located_text(located))
            if filing.accession in parsed:
                continue
            parsed[filing.accession] = (filing, self._parse_statements(filing, located, unit_hint))
        self.say(f"Parsed {len(parsed)} filing{'' if len(parsed) == 1 else 's'}")
        return parsed

    def _parse_statements(self, filing: Filing, located: dict, unit_hint) -> dict:
        self.located[filing.accession] = located
        stmts = {}
        for st in STYPES:
            url = filing.folder_url + located[st].html_file
            stmts[st] = parse_rfile(self.client.get_text(url), st, url, unit_hint)
        return stmts

    def _parse_quarterlies(self, tenq: list[Filing], annual: list[Period], fye: date,
                           q_years: int, unit_hint) -> list[tuple[Filing, dict]]:
        """(Filing, {stype: ParsedStatement}) for the newest 10-Q with all three statements
        in each fiscal quarter of the window (``periods.quarterly_slots``). A quarter with
        none is reported; its periods survive only if a later filing's comparatives cover
        them (``periods.covered_periods``)."""
        slots = quarterly_slots(tenq, annual, fye.month, fye.day, q_years)
        self.say(f"Found {len(tenq)} quarterly filings; {len(slots)} fiscal quarters in the "
                 f"last {q_years} fiscal year{'' if q_years == 1 else 's'}")
        out = []
        for (fy, qn), candidates in slots.items():
            chosen = choose_source_filing(self.client, candidates)
            if chosen is None:
                self.say(f"FY{fy} Q{qn}: no 10-Q with all three statements")
                self.unread.append((fy, qn))
                continue
            filing, located = chosen
            self.say(f"FY{fy} Q{qn} {filing.form} {filing.accession} -> " + _located_text(located))
            try:
                stmts = self._parse_statements(filing, located, unit_hint)
            except ValueError as exc:     # a located page without a report table
                self.warnings.append(f"FY{fy} Q{qn} {filing.form} {filing.accession}: statement "
                                     f"page not parsed ({type(exc).__name__}: {exc}); "
                                     "filing skipped")
                self.say(f"FY{fy} Q{qn}: statement page not parsed; filing skipped")
                self.located.pop(filing.accession, None)
                self.unread.append((fy, qn))
                continue
            self.quarters[filing.accession] = (fy, qn)
            out.append((filing, stmts))
        return out

    def _notes_and_filings(self, filings: list[tuple[Filing, dict]], notes_on: bool
                           ) -> tuple[list[NoteRecord], list[str], list[dict]]:
        """Notes (``notes.collect`` per filing when ``notes_on``), their warnings and one
        Filings row per filing used, in (period end, filing date) order."""
        notes: list[NoteRecord] = []
        warnings: list[str] = []
        rows: list[dict] = []
        for filing, _ in sorted(filings, key=lambda fs: (fs[0].report_date, fs[0].filing_date)):
            fy, qn = self.quarters.get(filing.accession, (int(filing.fy_label[2:]), None))
            recs: list[NoteRecord] = []
            if notes_on:
                tag = f"FY{fy} Q{qn} {filing.form}" if qn else f"FY{fy} {filing.form}"
                try:
                    reports = parse_filing_summary(
                        self.client.get_text(filing.folder_url + "FilingSummary.xml"))
                except Exception as exc:   # the summary was readable for the statements
                    warnings.append(f"{tag}: FilingSummary not read ({type(exc).__name__})")
                    reports = []
                recs, warns = collect_notes(self.client, filing, reports, ticker=self.ticker,
                                            fy=fy, q=qn, progress=self.say)
                notes.extend(recs)
                warnings.extend(warns)
            located = self.located.get(filing.accession, {})
            rows.append(filing_row(
                filing, fy=fy, q=qn,
                statements_found="/".join(st for st in STYPES if located.get(st)),
                notes_count=sum(r.note_no > 0 for r in recs),
                mdna_found=any(r.note_no == 0 and r.title == "MD&A" for r in recs)))
        if notes_on:
            self.say(f"Notes captured: {len(notes)} from {len(rows)} filings"
                     + (f"; {len(warnings)} warning{'' if len(warnings) == 1 else 's'}"
                        if warnings else ""))
        return notes, warnings, rows

    def _fiscal_years(self, parsed: dict, by_fy: dict, n_years: int):
        """Years with a full-year IS and CF column and a BS column in the chosen filings
        (a filing's comparative columns can cover a year whose own filing lacks statements),
        newest ``n_years``. Returns (fy_labels, fy_ends, dropped_years)."""
        ends = {st: set() for st in STYPES}
        for _, stmts in parsed.values():
            for st, ps in stmts.items():
                want = None if st == "BS" else 12
                ends[st] |= {c.end for c in ps.columns if c.months == want}
        complete = ends["IS"] & ends["BS"] & ends["CF"]
        qualified: dict[str, date] = {}
        for end in sorted(complete):
            qualified[f"FY{end.year}"] = end
        for filing, _ in parsed.values():   # a filing's own year end wins a label clash
            if filing.report_date in complete:
                qualified[filing.fy_label] = filing.report_date

        kept = sorted(qualified)[-n_years:] if n_years > 0 else []
        seen = set(by_fy) | {f"FY{e.year}" for st in STYPES for e in ends[st]}
        floor = kept[0] if kept and len(kept) == n_years else min(seen, default="")
        dropped = sorted(fy for fy in seen if fy not in qualified and fy >= floor)
        for fy in sorted(set(dropped) | (self.no_filing & set(kept))):
            self.say(f"{fy}: no filing with all three statements; " + (
                "dropped" if fy in dropped else "covered by a later filing's comparative columns"))
        if len(kept) < 2:
            raise UserFacingError(TOO_FEW_YEARS)
        self.say(f"Using {len(kept)} fiscal years: {kept[0]}-{kept[-1]}")
        return kept, {fy: qualified[fy] for fy in kept}, dropped


def _located_text(located: dict) -> str:
    return ", ".join(f"{st} {located[st].html_file.removesuffix('.htm')}" for st in STYPES)


def _annual_subset(mapping: dict, fy_labels: list[str]) -> dict:
    """``mapping`` restricted to the annual labels (the model and coverage are annual)."""
    keep = set(fy_labels)
    return {c: {lb: cv for lb, cv in by.items() if lb in keep} for c, by in mapping.items()}


def _facts_values(mapping: dict, facts: dict, currency: str,
                  statements: dict[str, MergedStatement] | None = None
                  ) -> dict[str, dict[str, float]]:
    """companyfacts values for the API cross-check concepts: each year is read with the
    us-gaap tag the mapping chose for that year (a filer's tag can change, e.g. TRGP's
    FY2016 revenue is ``RevenueFromContractWithCustomer...`` but ``Revenues`` later), and
    from the filing that supplied the year when companyfacts has it (a year's designated
    supplier need not be the newest filing reporting it). Custom, SUM(...) and companyfacts
    tags are skipped."""
    out: dict[str, dict[str, float]] = {}
    for concept in API_CONCEPTS:
        stmt = (statements or {}).get(API_STATEMENT[concept])
        accns = {fy: src.accession for fy, src in stmt.sources.items()} if stmt else None
        by_tag: dict[str, dict[str, float]] = {}
        for fy, cv in (mapping.get(concept) or {}).items():
            tag = cv.tag if cv is not None else None
            if not tag or not re.fullmatch(r"us-gaap_\w+", tag):
                continue
            if tag not in by_tag:
                by_tag[tag] = fy_values(facts, tag.removeprefix("us-gaap_"), currency, accns)
            if fy in by_tag[tag]:
                out.setdefault(concept, {})[fy] = by_tag[tag][fy]
    return out


def _basic_units(facts: dict, last_fy: str) -> float | None:
    """Latest cover-page shares outstanding (MM) for a year no later than ``last_fy``."""
    years = [fy for fy in dei_shares_outstanding(facts).items() if fy[0] <= last_fy]
    return max(years)[1] if years else None


def _filings_per_fy(statements: dict[str, MergedStatement], fy_labels: list[str]) -> list[tuple]:
    """(fy, form, accession, filing_date) of the filing that supplied each year."""
    out = []
    for fy in fy_labels:
        src = next((statements[st].sources[fy] for st in STYPES if fy in statements[st].sources),
                   None)
        if src is not None:
            out.append((fy, src.form, src.accession, src.filing_date))
    return out
