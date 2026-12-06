"""Stack the same statement type from several filings into one MergedStatement.

One row per key, one value per period (annual ``FY2025``, quarter ``FY2026 Q3``,
year-to-date ``FY2026 9M``; derived ``Q4*``/``LTM`` periods get no value here). A parsed
column supplies a period when it matches exactly on ``(end, months)``; a BS (instant)
column supplies every period with that end. Each period has one designated supplier filing
(``designated_suppliers``): the newest filing whose IS and BS have the period's columns
(and whose CF does too, for annual and year-to-date periods; a quarter's CF is derived
later), so a period's statements come from one filing and stay internally consistent. Keys
the supplier lacks fall back to the other filings that report the period, newest first.
"""
from datetime import date

from .periods import annual_periods
from .types import (Filing, MergedRow, MergedStatement, ParsedStatement, Period,
                    SourceRec, UserFacingError)

# Statements a filing must cover to be a period's designated supplier.
_SUPPLIER_STYPES = {"annual": ("IS", "BS", "CF"), "ytd": ("IS", "BS", "CF"),
                    "quarter": ("IS", "BS")}


def _column_index(parsed: ParsedStatement, period: Period) -> int | None:
    """Index of the column supplying ``period``, or None.

    Instant statements (BS) have months=None and match any period ending at the column's
    date; duration statements (IS/CF) must match the period's months exactly -- a None
    duration means the parser found no duration header, so it is not trusted. Derived
    periods (Q4*, LTM) never match a column."""
    if period.is_derived or period.end is None:
        return None
    want = None if parsed.stype == "BS" else period.months
    for i, col in enumerate(parsed.columns):
        if col.end == period.end and col.months == want:
            return i
    return None


def _insert_dropped_keys(order: list[str], older: ParsedStatement) -> None:
    """Place keys of ``older`` missing from ``order`` right after their predecessor."""
    prev = None
    for r in older.rows:
        if r.key not in order:
            if prev is not None and prev in order:
                order.insert(order.index(prev) + 1, r.key)
            else:
                order.append(r.key)
        prev = r.key


def _newest_first(items: list) -> list:
    return sorted(items, key=lambda fp: (fp[0].filing_date, fp[0].accession), reverse=True)


def _annual(fy_labels: list[str], fy_ends: dict[str, date]) -> list[Period]:
    """Annual periods for the old fy_labels/fy_ends shape; a label without an end gets a
    period that matches no column (its values stay None, as before periods existed)."""
    return [annual_periods([lb], fy_ends)[0] if lb in fy_ends
            else Period(end=None, months=12, label=lb, kind="annual", fy=int(lb[2:]), q=None)
            for lb in fy_labels]


def designated_suppliers(filings: list[tuple[Filing, dict[str, ParsedStatement]]],
                         fy_ends: dict[str, date] | None = None, *,
                         periods: list[Period] | None = None) -> dict[str, str]:
    """period label -> accession of the newest filing covering the period: IS and BS
    columns, plus the CF column for annual and year-to-date periods. ``fy_ends`` (the old
    shape) means its annual periods. Periods no single filing covers, and derived periods,
    are absent; ``merge_statements`` then uses its per-key newest-first rule."""
    if periods is None:
        periods = annual_periods(list(fy_ends or {}), fy_ends or {})
    out = {}
    for period in periods:
        needed = _SUPPLIER_STYPES.get(period.kind)
        if needed is None:
            continue
        for filing, stmts in _newest_first(filings):
            if all(st in stmts and _column_index(stmts[st], period) is not None
                   for st in needed):
                out[period.label] = filing.accession
                break
    return out


def merge_statements(parsed: list[tuple[Filing, ParsedStatement]],
                     periods: list[Period] | None = None,
                     fy_ends: dict[str, date] | None = None,
                     suppliers: dict[str, str] | None = None, *,
                     fy_labels: list[str] | None = None) -> MergedStatement:
    """Merge one statement type across filings for ``periods``.

    The old shape ``merge_statements(parsed, fy_labels, fy_ends, suppliers)`` (positional
    or as keywords) still works: fiscal-year labels become annual periods. ``suppliers``
    (period label -> accession, from ``designated_suppliers``) puts that filing first for
    its period; without it the newest filing with a column for the period comes first.
    ``fy_labels``/``fy_ends`` of the result are the annual subset of the periods."""
    if not parsed:
        raise UserFacingError("No parsed statements to merge.")
    legacy = (periods is None or any(not isinstance(p, Period) for p in periods)
              or (not periods and fy_ends is not None))
    if legacy:
        labels = list(fy_labels if fy_labels is not None else periods or [])
        periods = _annual(labels, fy_ends or {})
        out_labels, out_ends = labels, dict(fy_ends or {})
    else:
        periods = list(periods)
        out_labels = [p.label for p in periods if p.kind == "annual"]
        out_ends = {p.label: p.end for p in periods if p.kind == "annual"}

    newest_first = _newest_first(parsed)
    newest = newest_first[0][1]

    for _, ps in reversed(newest_first):
        if ps.currency != newest.currency:
            raise UserFacingError(
                f"Currency changes across filings ({ps.currency}→{newest.currency}); not supported.")

    # Row order and per-key metadata (newest filing containing the key wins).
    order = [r.key for r in newest.rows]
    for _, ps in newest_first[1:]:
        _insert_dropped_keys(order, ps)
    meta = {}
    for _, ps in newest_first:
        for r in ps.rows:
            meta.setdefault(r.key, r)
    newest_keys = {r.key for r in newest.rows}

    # Per (period, key): the period's designated supplier, then the other filings with a
    # column for the period newest first; the first that contains the key supplies the
    # value (even if the cell is None). sources[label] is the first of those filings.
    values: dict[str, dict[str, float | None]] = {k: {} for k in order}
    value_src: dict[str, dict[str, str]] = {k: {} for k in order}
    sources: dict[str, SourceRec] = {}
    for period in periods:
        candidates = []
        for filing, ps in newest_first:
            idx = _column_index(ps, period)
            if idx is not None:
                cells = {r.key: (r.values[idx] if idx < len(r.values) else None)
                         for r in ps.rows}
                candidates.append((filing, ps, cells))
        want = (suppliers or {}).get(period.label)
        candidates.sort(key=lambda c: c[0].accession != want)   # stable: supplier first
        if candidates:
            filing, ps, _ = candidates[0]
            sources[period.label] = SourceRec(accession=filing.accession, form=filing.form,
                                              filing_date=filing.filing_date,
                                              r_url=ps.source_url, scale_text=ps.title)
        for k in order:
            hit = next(((f, cells) for f, _, cells in candidates if k in cells), None)
            values[k][period.label] = hit[1][k] if hit else None
            if hit:
                value_src[k][period.label] = hit[0].accession

    rows = [MergedRow(key=k, tag=meta[k].tag, label=meta[k].label, indent=meta[k].indent,
                      is_abstract=meta[k].is_abstract, unit=meta[k].unit,
                      values=values[k], still_reported=k in newest_keys,
                      value_src=value_src[k])
            for k in order]
    return MergedStatement(stype=newest.stype, currency=newest.currency,
                           fy_labels=out_labels, fy_ends=out_ends,
                           rows=rows, sources=sources, periods=periods)
