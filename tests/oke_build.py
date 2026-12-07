"""The OKE fixture pipeline for the workbook tests: 10-K FY2025 + 10-Q FY2026 Q3 parsed,
periods, merged, derived (``fill_derived`` with the resolved mapping), then everything
``build_workbook`` needs. ``quarterly()`` adds a hand-built note set: the real parsed
``NOTE_DEBT.htm``, a 70,000-character 10-K note (chunking) and a short MD&A."""
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

from sec_model.checks import run_checks
from sec_model.derive import fill_derived
from sec_model.forecast import compute, driver_defaults, scalar_defaults
from sec_model.labels import detect_entity_type
from sec_model.mapping import normalize_expense_signs, resolve
from sec_model.merge import designated_suppliers, merge_statements
from sec_model.model_spec import build_spec
from sec_model.notes import parse_note_page
from sec_model.periods import annual_periods, quarterly_periods, select_periods
from sec_model.rfile import parse_rfile
from sec_model.types import Filing, MarketInputs, NoteRecord

FIX = Path(__file__).parent / "fixtures"
CIK = 1039684
FYE_24, FYE_25, E26, Q3_25 = date(2024, 12, 31), date(2025, 12, 31), date(2026, 9, 30), date(2025, 9, 30)
FY_LABELS = ["FY2024", "FY2025"]
FY_ENDS = {"FY2024": FYE_24, "FY2025": FYE_25}
OKE_REV = "us-gaap_RevenueFromContractWithCustomerExcludingAssessedTax"
K = Filing(CIK, "0001039684-26-000006", "10-K", date(2026, 2, 24), FYE_25, "oke-20251231.htm")
Q = Filing(CIK, "0001039684-26-000039", "10-Q", date(2026, 11, 4), E26, "oke-20260930.htm")
# Metadata only: gives the FY2025 Q3 / 9M periods (the FY2026 10-Q has their comparatives).
Q_PRIOR = Filing(CIK, "0001039684-25-000040", "10-Q", date(2025, 11, 5), Q3_25, "p.htm")
BIG_NOTE_CHARS = 70_000


def _parse(folder: str, stype: str):
    return parse_rfile((FIX / folder / f"{stype}.htm").read_text(encoding="utf-8"), stype,
                       f"https://www.sec.gov/r/{folder}/{stype}.htm")


@dataclass
class OkeBuild:
    periods: list
    statements: dict
    mapping: dict
    kwargs: dict                       # build_workbook keyword arguments
    notes: list = field(default_factory=list)
    filings_rows: list = field(default_factory=list)
    forecast: dict = field(default_factory=dict)


def big_text(n: int = BIG_NOTE_CHARS) -> str:
    para = ("The Partnership is party to various legal proceedings and commitments arising "
            "in the ordinary course of business. ") * 8
    out, i = [], 0
    while sum(len(p) + 2 for p in out) < n:
        out.append(f"Paragraph {i}. {para}".strip())
        i += 1
    return "\n\n".join(out)[:n]


def make_notes() -> list[NoteRecord]:
    debt = parse_note_page((FIX / "OKE_10Q" / "NOTE_DEBT.htm").read_text(encoding="utf-8"),
                           ticker="OKE", filing=Q, fy=2026, q=3, note_no=5, title="DEBT",
                           r_file_url=Q.folder_url + "R15.htm")
    text = big_text()
    big = NoteRecord("OKE", K.accession, K.form, K.filing_date, FYE_25, 2025, None, 7,
                     "Commitments and Contingencies", text, K.folder_url + "R20.htm", len(text))
    mdna_text = "Results of operations. Revenues increased due to higher NGL volumes."
    mdna = NoteRecord("OKE", Q.accession, Q.form, Q.filing_date, E26, 2026, 3, 0, "MD&A",
                      mdna_text, Q.folder_url + Q.primary_doc, len(mdna_text))
    return [debt, big, mdna]


def _model(statements, mapping, periods, filings_per_fy):
    history = {c: {fy: cv.value for fy, cv in years.items()} for c, years in mapping.items()}
    entity = detect_entity_type(mapping, FY_LABELS[-1])
    spec = build_spec("ppe", entity)
    drivers = driver_defaults(spec, history, FY_LABELS)
    scalars = scalar_defaults(spec, history, FY_LABELS)
    fcst = [f"FY{2025 + i}E" for i in range(1, 6)]
    forecast = compute(spec, history, FY_LABELS, fcst)
    checks = run_checks(statements, mapping, {}, periods)
    kwargs = dict(company="ONEOK INC /NEW/", ticker="OKE", cik=CIK, currency="USD",
                  fy_labels=list(FY_LABELS), fcst_labels=fcst, fy_ends=dict(FY_ENDS),
                  statements=statements, mapping=mapping, checks=checks, spec=spec,
                  drivers=drivers, scalars=scalars, market=MarketInputs(), basic_units=None,
                  filings_per_fy=filings_per_fy)
    return kwargs, forecast


def quarterly() -> OkeBuild:
    annual = annual_periods(FY_LABELS, FY_ENDS)
    periods = select_periods(annual, quarterly_periods([Q_PRIOR, Q], annual, 12, 31, 2))
    pk = {st: _parse("OKE", st) for st in ("IS", "BS", "CF")}
    pq = {st: _parse("OKE_10Q", st) for st in ("IS", "BS", "CF")}
    sup = designated_suppliers([(K, pk), (Q, pq)], periods=periods)
    merged = {st: merge_statements([(K, pk[st]), (Q, pq[st])], periods, suppliers=sup)
              for st in ("IS", "BS", "CF")}
    pre = resolve(merged)
    statements = {st: fill_derived(s, mapping=pre) for st, s in merged.items()}
    mapping = normalize_expense_signs(resolve(statements), lambda tag: {})
    filings_per_fy = [("FY2024", "10-K", K.accession, K.filing_date),
                      ("FY2025", "10-K", K.accession, K.filing_date)]
    kwargs, forecast = _model(statements, mapping, periods, filings_per_fy)
    from sec_model.workbook.ai_sheets import filing_row   # not at import: golden_digest
    notes = make_notes()                                   # runs this module on old commits
    filings_rows = [
        filing_row(K, fy=2025, q=None, statements_found="IS/BS/CF", notes_count=1,
                   mdna_found=False),
        filing_row(Q, fy=2026, q=3, statements_found="IS/BS/CF", notes_count=2,
                   mdna_found=True)]
    return OkeBuild(periods, statements, mapping, kwargs, notes, filings_rows, forecast)


# One companyfacts fact (the sign authority) for the golden path: OKE reports income tax as
# "(1,028)"; the fact is +1,028 (expense positive), so IncomeTax is flipped in every year.
GOLDEN_FACTS = {"IncomeTaxExpenseBenefit": {"FY2024": 998.0, "FY2025": 1028.0}}


def golden_facts(tag: str) -> dict:
    return GOLDEN_FACTS.get(tag, {})


def annual_only() -> OkeBuild:
    """The OKE 10-K alone through the annual (pre-quarterly) path the pipeline uses, with
    ``golden_facts`` as the companyfacts sign authority."""
    pk = {st: _parse("OKE", st) for st in ("IS", "BS", "CF")}
    sup = designated_suppliers([(K, pk)], FY_ENDS)
    statements = {st: merge_statements([(K, pk[st])], FY_LABELS, FY_ENDS, sup)
                  for st in ("IS", "BS", "CF")}
    mapping = normalize_expense_signs(resolve(statements), golden_facts)
    filings_per_fy = [("FY2024", "10-K", K.accession, K.filing_date),
                      ("FY2025", "10-K", K.accession, K.filing_date)]
    kwargs, forecast = _model(statements, mapping, None, filings_per_fy)
    kwargs["checks"] = run_checks(statements, mapping, {})
    return OkeBuild(annual_periods(FY_LABELS, FY_ENDS), statements, mapping, kwargs,
                    forecast=forecast)
