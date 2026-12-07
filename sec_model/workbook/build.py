"""Assemble the finished workbook from the build's outputs (`sec_model.pipeline.build`)."""
from datetime import date
from io import BytesIO

from openpyxl import Workbook

from sec_model.checks import summarize
from sec_model.model_spec import ModelSpec
from sec_model.types import CheckResult, MarketInputs, MergedStatement, NoteRecord, Period
from . import ai_sheets as A
from .asreported import SHEET_NAMES, write_as_reported
from .mapping_sheet import write_mapping
from .meta import CoverInfo, write_checks, write_cover, write_sources
from .model_sheet import write_model
from .valuation import write_dcf, write_wacc

SHEET_ORDER = ["Cover", A.AI_GUIDE, "Checks", "Model", "Revenue Streams", "Drivers", "WACC",
               "DCF", A.FACTS, A.NOTES, A.FILINGS, "Mapping", SHEET_NAMES["IS"],
               SHEET_NAMES["BS"], SHEET_NAMES["CF"], "Sources"]


def fye_text(d: date) -> str:
    """``date(2025, 12, 31)`` -> ``"December 31"``."""
    return f"{d:%B} {d.day}"


def quarterly_window(periods: list[Period]) -> str:
    """``"FY2024–FY2026 Q3"`` (first quarterly fiscal year to the latest quarter) or
    ``"none"`` without quarterly periods."""
    quarters = [p for p in periods if p.kind in ("quarter", "ytd", "derived_q")]
    if not quarters:
        return "none"
    first = min(p.fy for p in quarters)
    last = max(quarters, key=lambda p: (p.end, p.q or 0))
    q = f" Q{last.q}" if last.q and last.kind != "derived_q" else ""
    window = f"FY{first}–FY{last.fy}{q}"
    if not any(p.kind == "ltm" for p in periods):
        annual = [p.fy for p in periods if p.kind == "annual"]
        if annual:
            window += f"; LTM: none — FY{max(annual)} is the latest twelve months"
    return window


def _sheet_notes(q_years: int, notes_on: bool, n_notes: int) -> dict[str, str]:
    return {
        A.AI_GUIDE: "How to read Facts, Notes and Filings (for an AI assistant)",
        A.FACTS: ("Every number, one row per line and period" if q_years > 0
                  else "Every number (annual rows only: quarterly history off)"),
        A.NOTES: (f"Filing notes, MD&A, risk factors ({n_notes})" if notes_on
                  else "Empty (headers only): note capture off"),
        A.FILINGS: "One row per filing used",
    }


def build_workbook(*, company: str, ticker: str, cik: int, currency: str,
                   fy_labels: list[str], fcst_labels: list[str], fy_ends: dict[str, date],
                   statements: dict[str, MergedStatement], mapping: dict,
                   checks: list[CheckResult], spec: ModelSpec, drivers: dict[str, float],
                   scalars: dict[str, float], market: MarketInputs,
                   basic_units: float | None, filings_per_fy: list[tuple],
                   periods: list[Period] | None = None,
                   notes: list[NoteRecord] | None = None,
                   facts_rows: list[dict] | None = None,
                   filings_rows: list[dict] | None = None,
                   model_values: dict | None = None,
                   q_years: int = 0, notes_on: bool = False) -> bytes:
    """Write every sheet and return the .xlsx bytes (sheets in ``SHEET_ORDER``).

    Write order follows the dependencies: As-Reported and Mapping first (the Model links
    to Mapping rows), then Model / Revenue Streams / Drivers, WACC, DCF, Checks, Sources,
    the AI sheets, and Cover last (it lists check counts and the sheet index).

    ``periods`` (every period, annual first) switches on the period-aware build: the
    As-Reported and Mapping sheets get a column per period, and the ``AI Guide``,
    ``Facts``, ``Notes`` and ``Filings`` sheets are written (also with ``q_years == 0``
    and ``notes_on`` False: Facts then has annual rows only and Notes only its headers).
    ``facts_rows`` defaults to ``ai_sheets.facts_from(statements, model_values, periods,
    ...)``. Without ``periods`` the workbook is the annual one, sheet for sheet. Size cap:
    when the notes' text exceeds ``ai_sheets.NOTES_CAP_CHARS``, notes outside the quarterly
    window are truncated in the Notes sheet and flagged ``truncated_in_workbook``.
    """
    wb = Workbook()
    stmt_sheets = {}
    for stype in ("IS", "BS", "CF"):
        if stype in statements:
            write_as_reported(wb, statements[stype], SHEET_NAMES[stype], spec.entity_type,
                              mapping)
            stmt_sheets[stype] = SHEET_NAMES[stype]
    ai = periods is not None
    labels = list(fy_labels)
    if ai:
        on_sheets = {p.label for st in statements.values() for p in st.periods}
        labels += [p.label for p in periods if p.label in on_sheets and p.label not in labels]
    m = write_mapping(wb, mapping, stmt_sheets, statements, labels)
    layout = write_model(wb, spec, m["rows"], m["value_cols"], fy_labels, fcst_labels,
                         drivers, scalars, currency)
    wacc = write_wacc(wb, layout, market, currency, basic_units)
    write_dcf(wb, layout, wacc, market, fcst_labels, currency, fy_ends[fy_labels[-1]],
              company=company, ticker=ticker)
    write_checks(wb, checks)
    write_sources(wb, [statements[s] for s in ("IS", "BS", "CF") if s in statements])

    cover_extra: dict = {}
    if ai:
        notes = list(notes or [])
        if facts_rows is None:
            facts_rows = A.facts_from(statements, model_values, periods, {
                "ticker": ticker, "currency": currency, "entity_type": spec.entity_type,
                "fy_labels": list(fy_labels), "fcst_labels": list(fcst_labels),
                "fy_ends": dict(fy_ends), "spec": spec})
        latest_fy = max((p.fy for p in periods), default=int(fy_labels[-1][2:]))
        truncated = A.apply_notes_cap(notes, latest_fy, q_years)
        A.write_facts(wb, facts_rows)
        A.write_notes(wb, A.note_rows(notes))
        A.write_filings(wb, list(filings_rows or []))
        window = quarterly_window(periods)
        A.write_ai_guide(wb, A.GuideInfo(
            company=company, ticker=ticker, currency=currency, quarterly_window=window,
            notes_count=len(notes), facts_count=len(facts_rows), notes_on=notes_on,
            truncated=truncated, sheet_names=SHEET_ORDER, entity_type=spec.entity_type))
        cover_filings = [(f"FY{f['fiscal_year']}", f["form"], f["accession"],
                          f["filing_date"], f.get("fiscal_quarter"))
                         for f in sorted(filings_rows or [],
                                         key=lambda f: (f.get("period_end") or date.min,
                                                        f.get("filing_date") or date.min))]
        cover_extra = {"quarterly_window": window, "notes_count": len(notes),
                       "sheet_notes": _sheet_notes(q_years, notes_on, len(notes)),
                       "filings": cover_filings or list(filings_per_fy)}

    index = [n for n in SHEET_ORDER if n in wb.sheetnames]   # every sheet but the Cover
    write_cover(wb, CoverInfo(**{
        "company": company, "ticker": ticker, "cik": cik,
        "fye": fye_text(fy_ends[fy_labels[-1]]), "currency": currency,
        "fy_labels": list(fy_labels), "forecast_labels": list(fcst_labels),
        "date_pulled": date.today(), "sheet_names": index,
        "check_counts": summarize(checks), "filings": list(filings_per_fy),
        "entity_type": spec.entity_type, **cover_extra}))

    order = [n for n in SHEET_ORDER if n in wb.sheetnames]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == order[0]
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
