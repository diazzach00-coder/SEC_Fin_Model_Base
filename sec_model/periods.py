"""Period labels: annual, fiscal-quarter, year-to-date, derived Q4* and LTM."""
from datetime import date

from sec_model.types import Filing, Period


def fiscal_quarter(report_date: date, fye_month: int, fye_day: int) -> tuple[int, int]:
    """(fy, q) of a report date: q by whole months (nearest) after the prior fiscal year
    end (52/53-week safe); fy is the year of the fiscal year end the quarter belongs to.
    A report date at the year end itself is q=4 of that fiscal year."""
    base = (report_date.year - 1) * 12 + fye_month
    dm = report_date.year * 12 + report_date.month - base + (report_date.day - fye_day) / 30.4
    n = round(dm)                       # months since the FYE of year (report year - 1)
    fy = report_date.year - 1 + -(-n // 12)
    r = n % 12
    q = 4 if r == 0 else -(-r // 3)
    return fy, q


def annual_periods(fy_labels: list, fy_ends: dict) -> list[Period]:
    return [Period(end=fy_ends[lb], months=12, label=lb, kind="annual",
                   fy=int(lb[2:]), q=None) for lb in fy_labels]


def quarterly_slots(tenq: list[Filing], annual: list[Period], fye_month: int, fye_day: int,
                    q_years: int) -> dict[tuple[int, int], list[Filing]]:
    """(fy, q) -> the 10-Q filings for that quarter (newest filed first; an amendment shares
    its original's slot) for the last ``q_years`` fiscal years: fy > latest annual fy -
    q_years, q in 1..3 (a report date at the fiscal year end is the 10-K's)."""
    if q_years <= 0 or not annual:
        return {}
    cutoff = max(p.fy for p in annual) - q_years
    slots: dict[tuple[int, int], list[Filing]] = {}
    for f in sorted(tenq, key=lambda f: (f.filing_date, f.accession), reverse=True):
        fy, qn = fiscal_quarter(f.report_date, fye_month, fye_day)
        if qn in (1, 2, 3) and fy > cutoff:
            slots.setdefault((fy, qn), []).append(f)
    return dict(sorted(slots.items()))


def quarterly_periods(tenq: list[Filing], annual: list[Period], fye_month: int,
                      fye_day: int, q_years: int) -> list[Period]:
    """Quarter / ytd / Q4* / LTM periods for the last q_years fiscal years (those with
    fy > latest annual fy - q_years). Order per fiscal year: Q1, 3M, Q2, 6M, Q3, 9M, Q4*
    (only with an annual period and a Q3 ytd); the LTM comes last, and only when the latest
    quarter ends after the latest annual period (otherwise the FY column is the LTM)."""
    if q_years <= 0 or not annual:
        return []
    annual_by_fy = {p.fy: p for p in annual}
    ends: dict[tuple[int, int], date] = {}
    for slot, filings in quarterly_slots(tenq, annual, fye_month, fye_day, q_years).items():
        # The latest report date of the slot (amendments share it).
        ends[slot] = max(f.report_date for f in filings)

    out: list[Period] = []
    for fy in sorted({k[0] for k in ends}):
        for qn in (1, 2, 3):
            if (fy, qn) not in ends:
                continue
            ytd_label, prev = f"FY{fy} {3 * qn}M", f"FY{fy} {3 * (qn - 1)}M"
            fallback = ("minus", ytd_label, prev) if qn > 1 else ("copy", ytd_label)
            out.append(Period(ends[(fy, qn)], 3, f"FY{fy} Q{qn}", "quarter", fy, qn,
                              fallback_recipe=fallback))
            out.append(Period(ends[(fy, qn)], 3 * qn, ytd_label, "ytd", fy, qn))
        if (fy, 3) in ends and fy in annual_by_fy:
            out.append(Period(annual_by_fy[fy].end, 3, f"FY{fy} Q4*", "derived_q", fy, 4,
                              recipe=("minus", f"FY{fy}", f"FY{fy} 9M")))
    if ends:
        fy, qn = max(ends)
        if ((fy - 1) in annual_by_fy and (fy - 1, qn) in ends
                and ends[(fy, qn)] > max(p.end for p in annual)):
            out.append(Period(ends[(fy, qn)], 12, f"LTM FY{fy} Q{qn}", "ltm", fy, qn,
                              recipe=("ltm", f"FY{fy - 1}", f"FY{fy} {3 * qn}M",
                                      f"FY{fy - 1} {3 * qn}M")))
    return out


def select_periods(annual: list[Period], quarterly: list[Period]) -> list[Period]:
    """Annual periods first, then the quarterly ones; duplicate labels dropped."""
    seen, out = set(), []
    for p in list(annual) + list(quarterly):
        if p.label not in seen:
            seen.add(p.label)
            out.append(p)
    return out


def covered_periods(quarterly: list[Period], parsed: list,
                    annual: list[Period] | None = None) -> list[Period]:
    """The quarterly periods some parsed income statement's column covers, in order.

    A ``ytd`` period needs a column matching its ``(end, months)``; a ``quarter`` its own
    3-month column or its year-to-date twin (the quarter is then derived); ``derived_q`` and
    ``ltm`` need every component of their recipe. Annual components are checked against
    ``annual`` when given (a 12-month column at that period's end), else against any
    12-month column ending in that fiscal year. 10-Qs on file whose statements were not
    parsed and that no later filing's comparatives cover are dropped this way, so the
    workbook has no blank quarterly columns."""
    cols = {(c.end, c.months) for ps in parsed for c in ps.columns}
    by_label = {p.label: p for p in quarterly}
    annual_by_label = {p.label: p for p in (annual or [])}

    def ok(label: str) -> bool:
        p = by_label.get(label)
        if p is None:
            a = annual_by_label.get(label)
            if a is not None:
                return (a.end, 12) in cols
            return (label.startswith("FY") and label[2:].isdigit()
                    and any(m == 12 and e.year == int(label[2:]) for e, m in cols))
        if p.kind == "ytd":
            return (p.end, p.months) in cols
        if p.kind == "quarter":
            return (p.end, 3) in cols or ok(f"FY{p.fy} {3 * p.q}M")
        return bool(p.recipe) and all(ok(lb) for lb in p.recipe[1:])

    return [p for p in quarterly if ok(p.label)]
