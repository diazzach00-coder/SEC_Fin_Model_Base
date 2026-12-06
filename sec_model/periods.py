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


def quarterly_periods(tenq: list[Filing], annual: list[Period], fye_month: int,
                      fye_day: int, q_years: int) -> list[Period]:
    """Quarter / ytd / Q4* / LTM periods for the last q_years fiscal years (those with
    fy > latest annual fy - q_years). Order per fiscal year: Q1, 3M, Q2, 6M, Q3, 9M, Q4*
    (only with an annual period and a Q3 ytd); the LTM comes last, and only when the latest
    quarter ends after the latest annual period (otherwise the FY column is the LTM)."""
    if q_years <= 0 or not annual:
        return []
    annual_by_fy = {p.fy: p for p in annual}
    cutoff = max(annual_by_fy) - q_years
    ends: dict[tuple[int, int], date] = {}
    for f in sorted(tenq, key=lambda f: (f.report_date, f.filing_date)):
        fy, qn = fiscal_quarter(f.report_date, fye_month, fye_day)
        if qn in (1, 2, 3) and fy > cutoff:
            ends[(fy, qn)] = f.report_date      # amendments share the slot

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
