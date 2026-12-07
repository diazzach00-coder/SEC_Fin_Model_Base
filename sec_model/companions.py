"""Companion files shipped with the workbook (spec 5.7): ``{T}_data.json`` (periods, facts,
notes, filings), ``{T}_notes.md`` (every note as Markdown, filing by filing) and the zip
that bundles them with ``{T}_model.xlsx``. Each writer returns bytes."""
import json
import zipfile
from dataclasses import asdict
from datetime import date, datetime, timezone
from io import BytesIO

from .types import NoteRecord, Period


def _iso(o):
    if isinstance(o, (date, datetime)):
        return o.isoformat()
    raise TypeError(f"not JSON serializable: {type(o).__name__}")


def period_dict(p: Period) -> dict:
    return {"label": p.label, "end": p.end, "months": p.months, "kind": p.kind, "fy": p.fy,
            "q": p.q, "recipe": list(p.recipe) if p.recipe else None,
            "fallback_recipe": list(p.fallback_recipe) if p.fallback_recipe else None}


def payload(ticker: str, periods: list[Period], facts_rows: list[dict],
            notes: list[NoteRecord], filings_rows: list[dict],
            built_at: datetime | None = None) -> dict:
    """The JSON companion's content: notes carry their full text (never truncated)."""
    built = built_at or datetime.now(timezone.utc).replace(microsecond=0)
    return {"ticker": ticker, "built_at": built,
            "periods": [period_dict(p) for p in periods],
            "facts": [dict(f) for f in facts_rows],
            "notes": [asdict(n) for n in notes],
            "filings": [dict(f) for f in filings_rows]}


def write_json(payload_: dict) -> bytes:
    """UTF-8 JSON; dates and datetimes as ISO strings."""
    return json.dumps(payload_, default=_iso, ensure_ascii=False).encode("utf-8")


def filing_heading(fy, q, form: str, filing_date) -> str:
    """``## FY2026 Q3 10-Q (filed 2026-11-04)``; a 10-K has no quarter."""
    period = f"FY{fy}" + (f" Q{q}" if q else "")
    filed = filing_date.isoformat() if hasattr(filing_date, "isoformat") else filing_date
    return f"## {period} {form} (filed {filed})"


def _note_heading(n: NoteRecord) -> str:
    return f"### {n.title}" if n.note_no == 0 else f"### Note {n.note_no} — {n.title}"


_SECTION_ORDER = {"MD&A": 0, "Risk factors": 1}


def _note_order(n: NoteRecord) -> tuple:
    """MD&A, then Risk factors, then the notes in filing order."""
    if n.note_no == 0:
        return (0, _SECTION_ORDER.get(n.title, 2), n.title)
    return (1, n.note_no, n.title)


def _md_text(text: str) -> str:
    """A note line starting with ``#`` is escaped so it cannot become a heading."""
    return "\n".join("\\" + ln if ln.lstrip().startswith("#") else ln
                     for ln in text.splitlines())


def write_md(notes: list[NoteRecord], filings: list[dict], ticker: str = "") -> bytes:
    """Markdown: one ``##`` section per filing in (period_end, filing_date) order, each
    note as ``### Note 5 — Debt`` (MD&A / Risk factors first) followed by its full
    text. Notes whose filing is not in ``filings`` get a section of their own. The title
    names ``ticker`` (else the notes' ticker)."""
    by_acc: dict[str, list[NoteRecord]] = {}
    for n in notes:
        by_acc.setdefault(n.accession, []).append(n)
    sections = [(f.get("period_end") or date.min, f.get("filing_date") or date.min,
                 f["accession"], filing_heading(f.get("fiscal_year"), f.get("fiscal_quarter"),
                                                f.get("form", ""), f.get("filing_date")))
                for f in filings]
    known = {f["accession"] for f in filings}
    for acc, recs in by_acc.items():
        if acc not in known:
            n = recs[0]
            sections.append((n.period_end, n.filing_date, acc,
                             filing_heading(n.fy, n.q, n.form, n.filing_date)))
    ticker = ticker or next((n.ticker for n in notes), "")
    out = [f"# {ticker} filing notes".strip(), ""]
    for _, _, acc, heading in sorted(sections, key=lambda s: (s[0], s[1], s[2])):
        out += [heading, ""]
        for n in sorted(by_acc.get(acc, []), key=_note_order):
            out += [_note_heading(n), "", _md_text(n.text), ""]
    return ("\n".join(out).rstrip() + "\n").encode("utf-8")


def bundle_zip(ticker: str, xlsx: bytes, json_bytes: bytes | None,
               md_bytes: bytes | None) -> bytes:
    """``{T}_model.xlsx``, ``{T}_data.json`` and ``{T}_notes.md`` zipped (a companion
    passed as None is left out: companions are opt-out)."""
    buf = BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(f"{ticker}_model.xlsx", xlsx)
        if json_bytes is not None:
            z.writestr(f"{ticker}_data.json", json_bytes)
        if md_bytes is not None:
            z.writestr(f"{ticker}_notes.md", md_bytes)
    return buf.getvalue()
