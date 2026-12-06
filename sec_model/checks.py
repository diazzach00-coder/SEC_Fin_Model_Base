"""Tie-out checks run on every build (spec section 5.5; quarterly: 5.4 and 7a)."""
from .types import CheckResult, ConceptValue, MergedStatement, Period

API_CONCEPTS = ("Revenue", "NetIncome", "TotalAssets", "OperatingCashFlow")
COVERAGE_STATEMENTS = (("IS", "Income statement"), ("BS", "Balance sheet"),
                       ("CF", "Cash flow statement"))
COVERAGE_ANCHORS = ("Revenue", "OperatingIncome", "DA", "Cash", "TotalDebt")
STATUSES = ("PASS", "WARN", "FAIL", "SKIP")
FAIL_REL_DIFF = 0.05


def _tol(lhs: float, rhs: float) -> float:
    return max(1.0, 0.005 * max(abs(lhs), abs(rhs)))


def _get(mapping: dict, concept: str, fy: str) -> float | None:
    cv: ConceptValue | None = (mapping.get(concept) or {}).get(fy)
    if cv is None or cv.status == "UNMAPPED" or cv.value is None:
        return None
    return cv.value


def _skip(name: str, fy: str, note: str) -> CheckResult:
    return CheckResult(name, fy, "SKIP", None, None, 0.0, note)


def _compare(name: str, fy: str, lhs: float, rhs: float, bad: str, note: str = "") -> CheckResult:
    tol = _tol(lhs, rhs)
    return CheckResult(name, fy, "PASS" if abs(lhs - rhs) <= tol else bad, lhs, rhs, tol, note)


def _years(statements: dict, mapping: dict, facts_values: dict) -> list[str]:
    years = {fy for s in statements.values() for fy in s.fy_labels}
    if not years:
        years = {fy for by_fy in mapping.values() for fy in by_fy}
    return sorted(years)


def _missing(mapping: dict, fy: str, *concepts: str) -> list[str]:
    return [c for c in concepts if _get(mapping, c, fy) is None]


def _tie_check(name: str, fy: str, mapping: dict, lhs_concepts: tuple[str, ...],
               rhs_concept: str, bad: str, note: str = "") -> CheckResult:
    gone = _missing(mapping, fy, *lhs_concepts, rhs_concept)
    if gone:
        return _skip(name, fy, "missing input: " + ", ".join(gone))
    lhs = sum(_get(mapping, c, fy) for c in lhs_concepts)
    return _compare(name, fy, lhs, _get(mapping, rhs_concept, fy), bad, note)


def _prior_close(mapping: dict, cf: MergedStatement | None, fy: str, prior: str) -> float | None:
    """The prior year's ending cash on this year's basis: the prior-year value of the row
    that supplies this year's CFEndingCash (a restricted-cash or recast row carries the
    prior year as a comparative), else the prior year's mapped CFEndingCash."""
    e = (mapping.get("CFEndingCash") or {}).get(fy)
    if cf is not None and e is not None and e.row_key is not None:
        row = next((r for r in cf.rows if r.key == e.row_key), None)
        if row is not None and row.values.get(prior) is not None:
            return row.values[prior]
    return _get(mapping, "CFEndingCash", prior)


def _cash_roll(fy: str, mapping: dict, prior: str | None = None,
               cf: MergedStatement | None = None) -> CheckResult:
    """Prior close + net change = close. The opening balance is the prior fiscal year's
    CF ending cash whenever a prior year is in the run (MPLX's FY2018-FY2020 10-Ks render
    the "beginning" row with end-of-period values), read from the same row as this year's
    ending cash when it has the prior year (``_prior_close``); the reported beginning-cash
    row is used
    for the first year, when the prior ending cash is missing, and as a fallback: when the
    prior close does not reconcile but the year's own reported opening does, the cash basis
    changed between the two years' source filings (restricted cash added by ASU 2016-18,
    a predecessor recast) and the result is WARN; FAIL only when neither reconciles."""
    name = "Cash roll-forward"
    b = (mapping.get("CFBeginningCash") or {}).get(fy)
    e = (mapping.get("CFEndingCash") or {}).get(fy)
    shared = (b is not None and e is not None and b.row_key is not None
              and b.row_key == e.row_key)
    opening = _prior_close(mapping, cf, fy, prior) if prior is not None else None
    own = (_skip(name, fy, "beginning and ending cash share one row") if shared else
           _tie_check(name, fy, mapping, ("CFBeginningCash", "NetChangeInCash"),
                      "CFEndingCash", "FAIL"))
    if opening is None:
        return own
    gone = _missing(mapping, fy, "NetChangeInCash", "CFEndingCash")
    if gone:
        return _skip(name, fy, "missing input: " + ", ".join(gone))
    roll = _compare(name, fy, opening + _get(mapping, "NetChangeInCash", fy),
                    _get(mapping, "CFEndingCash", fy), "FAIL",
                    f"opening = {prior} ending cash")
    if roll.status == "FAIL" and own.status == "PASS":
        return CheckResult(name, fy, "WARN", roll.lhs, roll.rhs, roll.tolerance,
                           f"{prior} ending cash {opening:,.1f} differs from this year's "
                           f"reported opening {_get(mapping, 'CFBeginningCash', fy):,.1f} "
                           "(cash basis changed between source filings); the year's own "
                           "roll-forward ties")
    return roll


def _api_check(concept: str, fy: str, mapping: dict, facts_values: dict) -> CheckResult:
    name = f"API cross-check: {concept}"
    ours = _get(mapping, concept, fy)
    if ours is None:
        return _skip(name, fy, f"missing input: {concept}")
    theirs = (facts_values.get(concept) or {}).get(fy)
    if theirs is None:
        return _skip(name, fy, "no companyfacts value for this year")
    tol = _tol(ours, theirs)
    diff = abs(ours - theirs)
    if diff <= tol:
        return CheckResult(name, fy, "PASS", ours, theirs, tol, "")
    rel = diff / max(abs(ours), abs(theirs))
    status = "FAIL" if rel > FAIL_REL_DIFF else "WARN"
    return CheckResult(name, fy, status, ours, theirs, tol, f"differs by {rel:.1%}")


def _subtotal_checks(stmt: MergedStatement) -> list[CheckResult]:
    out: list[CheckResult] = []
    rows = stmt.rows
    for i, total in enumerate(rows):
        if total.is_abstract or not total.label.strip().lower().startswith("total"):
            continue
        children = []
        for prev in reversed(rows[:i]):
            if prev.is_abstract or prev.indent <= total.indent:
                break
            children.append(prev)
        name = f"Subtotal: {total.label.strip()}"
        for fy in stmt.fy_labels:
            tv = total.values.get(fy)
            if tv is None:
                continue
            if not children:
                out.append(_skip(name, fy, "no indented children"))
                continue
            vals = [c.values.get(fy) for c in children]
            if any(v is None for v in vals):
                out.append(_skip(name, fy, "a child value is missing"))
                continue
            out.append(_compare(name, fy, tv, sum(vals), "WARN"))
    return out


def _statement_has(stmt: MergedStatement | None, fy: str) -> bool:
    return (stmt is not None and fy in stmt.fy_labels and
            any(not r.is_abstract and r.values.get(fy) is not None for r in stmt.rows))


def _ytd_sum_checks(periods: list[Period], mapping: dict) -> list[CheckResult]:
    """9M = Q1 + Q2 + Q3 (WARN) for Revenue and NetIncome, per fiscal year with all three
    quarter periods and a 9M year-to-date; the concept leads the note."""
    name = "YTD = sum of quarters"
    labels = {p.label: p for p in periods}
    out = []
    for fy in sorted({p.fy for p in periods if p.kind == "ytd" and p.q == 3}):
        quarters = [f"FY{fy} Q{q}" for q in (1, 2, 3)]
        ytd = f"FY{fy} 9M"
        if not all(labels.get(lb) is not None and labels[lb].kind == "quarter"
                   for lb in quarters):
            continue
        for concept in ("Revenue", "NetIncome"):
            gone = [lb for lb in [ytd] + quarters if _get(mapping, concept, lb) is None]
            if gone:
                out.append(_skip(name, ytd, f"{concept}: missing input: " + ", ".join(gone)))
                continue
            out.append(_compare(name, ytd, _get(mapping, concept, ytd),
                                sum(_get(mapping, concept, lb) for lb in quarters), "WARN",
                                f"{concept}: {ytd} vs Q1+Q2+Q3"))
    return out


def _q4_outlier(p: Period, mapping: dict) -> CheckResult:
    """A derived Q4 revenue more than twice the largest of Q1..Q3 (in absolute value) is
    WARN: usually a 10-K/10-Q mismatch (recast, acquisition, a missing quarter)."""
    name = "Derived Q4 outlier"
    quarters = [f"FY{p.fy} Q{q}" for q in (1, 2, 3)]
    gone = [lb for lb in [p.label] + quarters if _get(mapping, "Revenue", lb) is None]
    if gone:
        return _skip(name, p.label, "missing input: Revenue " + ", ".join(gone))
    q4 = abs(_get(mapping, "Revenue", p.label))
    limit = 2 * max(abs(_get(mapping, "Revenue", lb)) for lb in quarters)
    return CheckResult(name, p.label, "WARN" if q4 > limit else "PASS", q4, limit, 0.0,
                       "|Q4 revenue| vs 2 x max |Q1..Q3 revenue|"
                       + (": derived Q4 outlier" if q4 > limit else ""))


def _discrete_cash_roll(p: Period, mapping: dict) -> CheckResult:
    """Opening + the quarter's (derived) net change = closing (WARN: compounds two filings'
    rounding). Opening is the previous year-to-date's ending cash (the prior fiscal year's
    for Q1, the 9M's for Q4*); closing is the quarter's own year-to-date ending cash (the
    fiscal year's for Q4*) -- the derived quarter's own cash rows are differences."""
    name = "Cash roll-forward (discrete quarter)"
    if p.kind == "derived_q":
        opening, closing = f"FY{p.fy} 9M", f"FY{p.fy}"
    else:
        opening = f"FY{p.fy} {3 * (p.q - 1)}M" if p.q > 1 else f"FY{p.fy - 1}"
        closing = f"FY{p.fy} {3 * p.q}M"
    o = _get(mapping, "CFEndingCash", opening)
    n = _get(mapping, "NetChangeInCash", p.label)
    c = _get(mapping, "CFEndingCash", closing)
    gone = [f"{what} {lb}" for what, lb, v in (("CFEndingCash", opening, o),
                                               ("NetChangeInCash", p.label, n),
                                               ("CFEndingCash", closing, c)) if v is None]
    if gone:
        return _skip(name, p.label, "missing input: " + ", ".join(gone))
    return _compare(name, p.label, o + n, c, "WARN",
                    f"opening = {opening} ending cash; closing = {closing} ending cash")


def _quarterly_checks(periods: list[Period], mapping: dict,
                      cf: MergedStatement | None) -> list[CheckResult]:
    results: list[CheckResult] = []
    for p in periods:
        if p.kind in ("ytd", "quarter"):
            results.append(_tie_check("BS balances", p.label, mapping, ("TotalAssets",),
                                      "LiabilitiesAndEquity", "FAIL"))
        if p.kind == "ytd":
            # A 10-Q cash flow is year-to-date, so the tie and the roll use the ytd columns;
            # the opening cash is the prior fiscal year's close.
            results.append(_tie_check("NI ties IS=CF", p.label, mapping, ("NetIncome",),
                                      "CFNetIncome", "FAIL"))
            results.append(_cash_roll(p.label, mapping, f"FY{p.fy - 1}", cf))
    results.extend(_ytd_sum_checks(periods, mapping))
    results.extend(_q4_outlier(p, mapping) for p in periods if p.kind == "derived_q")
    results.extend(_discrete_cash_roll(p, mapping) for p in periods
                   if p.kind in ("quarter", "derived_q"))
    return results


def run_checks(statements: dict[str, MergedStatement], mapping: dict[str, dict[str, ConceptValue]],
               facts_values: dict[str, dict[str, float]],
               periods: list[Period] | None = None) -> list[CheckResult]:
    """The annual checks per fiscal year (unchanged when ``periods`` is None); with
    ``periods``, quarterly labels are kept out of the annual checks and the quarterly
    checks (``_quarterly_checks``) are appended."""
    years = _years(statements, mapping, facts_values)
    if periods is not None:
        quarterly = {p.label for p in periods if p.kind != "annual"}
        years = [fy for fy in years if fy not in quarterly]
    results: list[CheckResult] = []
    for i, fy in enumerate(years):
        prior = years[i - 1] if i > 0 else None
        results.append(_tie_check("BS balances", fy, mapping, ("TotalAssets",),
                                  "LiabilitiesAndEquity", "FAIL"))
        results.append(_tie_check("NI ties IS=CF", fy, mapping, ("NetIncome",),
                                  "CFNetIncome", "FAIL"))
        results.append(_cash_roll(fy, mapping, prior, statements.get("CF")))
        results.append(_tie_check("CF cash vs BS cash", fy, mapping, ("CFEndingCash",), "Cash",
                                  "WARN", "restricted cash is often included in CF cash"))
        for concept in API_CONCEPTS:
            results.append(_api_check(concept, fy, mapping, facts_values))
    for stype in ("IS", "BS", "CF"):
        if stype in statements:
            results.extend(_subtotal_checks(statements[stype]))
    for fy in years:
        for stype, title in COVERAGE_STATEMENTS:
            ok = _statement_has(statements.get(stype), fy)
            results.append(CheckResult(f"Coverage: {title}", fy, "PASS" if ok else "WARN",
                                       None, None, 0.0, "" if ok else "statement missing"))
        for concept in COVERAGE_ANCHORS:
            ok = _get(mapping, concept, fy) is not None
            results.append(CheckResult(f"Coverage: {concept}", fy, "PASS" if ok else "WARN",
                                       None, None, 0.0, "" if ok else "not mapped"))
    if periods:
        results.extend(_quarterly_checks(periods, mapping, statements.get("CF")))
    return results


def summarize(results: list[CheckResult]) -> dict[str, int]:
    counts = dict.fromkeys(STATUSES, 0)
    for r in results:
        counts[r.status] = counts.get(r.status, 0) + 1
    return counts
