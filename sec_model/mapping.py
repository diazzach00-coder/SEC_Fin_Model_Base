"""Resolve each model concept to one as-reported row per fiscal year."""
import re
from collections.abc import Callable
from dataclasses import replace

from .concepts import CONCEPTS, Concept
from .types import ConceptValue, MergedRow, MergedStatement

REQUIRED = ("Revenue", "PretaxIncome", "NetIncome", "TotalAssets", "LiabilitiesAndEquity",
            "OperatingCashFlow", "Cash", "TotalDebt", "EquityCommon", "DilutedUnits")

# These share their tags, so a tag hit must also satisfy the label regex.
_LABEL_FILTERED = frozenset({"CFBeginningCash", "CFEndingCash"})


def _is_undimensioned(r: MergedRow) -> bool:
    """True for the consolidated row: key is the tag, or the parser's ``tag|label``
    (``|n``) key for a repeated undimensioned tag. Dimensional keys carry a member."""
    if r.key == r.tag:
        return True
    base = f"{r.tag}|{r.label}"
    return r.key == base or re.fullmatch(re.escape(base) + r"\|\d+", r.key) is not None


def _usable(r: MergedRow, fy: str) -> bool:
    return not r.is_abstract and r.values.get(fy) is not None


def _unmapped(concept: str, fy: str) -> ConceptValue:
    return ConceptValue(concept, fy, None, None, None, None, "UNMAPPED")


def _ok(c: Concept, fy: str, r: MergedRow) -> ConceptValue:
    ts = c.tag_sign(r.tag)
    return ConceptValue(c.name, fy, c.sign * ts * r.values[fy], r.key, r.tag, r.label, "OK",
                        sign=ts)


def _resolve_sum(c: Concept, rows: list[MergedRow], fy: str) -> ConceptValue | None:
    used: list[MergedRow] = []
    for g in c.sum_groups:
        if any(r.tag.removeprefix("us-gaap_") in g.skip_if for r in used):
            continue
        for t in g.tags:
            hit = next((r for r in rows if r.key == f"us-gaap_{t}" and _usable(r, fy)), None)
            if hit is not None:
                used.append(hit)
                if g.mode == "first":
                    break
    if not used:
        return None
    if len(used) == 1:                    # one row: keep it linked like a tag match
        return _ok(c, fy, used[0])
    return ConceptValue(
        c.name, fy, c.sign * sum(r.values[fy] for r in used), None,
        "SUM(" + "+".join(r.tag for r in used) + ")",
        " + ".join(r.label for r in used), "DERIVED")


def _member_axes(stmt: MergedStatement) -> dict[str, str]:
    """member -> axis, from the parser's dimension header rows (key ``<axis>=<member>``)."""
    out = {}
    for r in stmt.rows:
        axis, eq, member = r.key.partition("=")
        if eq and r.is_abstract and "|" not in r.key:
            out[member] = axis
    return out


def _member_of(r: MergedRow) -> str | None:
    """The member of a dimensional row (key ``tag|label|member[|n]``), else None."""
    prefix = f"{r.tag}|{r.label}|"
    if _is_undimensioned(r) or not r.key.startswith(prefix):
        return None
    return re.sub(r"\|\d+$", "", r.key[len(prefix):]) or None


def _excluded(c: Concept, r: MergedRow) -> bool:
    """A row under one of the concept's gated tags whose label marks it as something else
    (``gated_label_exclude``: a securities portfolio under LongTermInvestments)."""
    return (c.gated_label_exclude is not None
            and r.tag.removeprefix("us-gaap_") in c.gated_tags
            and re.search(c.gated_label_exclude, r.label, re.IGNORECASE) is not None)


def _resolve_by_members(c: Concept, stmt: MergedStatement, fy: str,
                        min_members: int = 2) -> ConceptValue | None:
    """A listed tag reported only by axis member (EPD/ET: accounts receivable split into
    related and nonrelated party, no consolidated row): the sum of its member rows for the
    year. Runs only after no listed tag has a usable undimensioned row, and only when every
    member is declared under one axis by a dimension header (members of different axes
    overlap). Money rows only: share counts by class (MPLX common + Series B preferred
    units) are not additive. A tag with fewer than ``min_members`` members is skipped: the
    tag pass needs two, so a lone member (a related-party row) never pre-empts the label
    fallback; `_resolve_one` retries with one after it. One member keeps its row link
    (status OK), like a one-row sum."""
    axes = _member_axes(stmt)
    for t in c.tags:
        full = f"us-gaap_{t}"
        if any(r.tag == full and _is_undimensioned(r) and _usable(r, fy) for r in stmt.rows):
            continue                      # the tag has a consolidated row: not by member
        hits: dict[str, MergedRow] = {}
        for r in stmt.rows:
            m = (_member_of(r) if r.tag == full and r.unit == "money" and _usable(r, fy)
                 and not _excluded(c, r) else None)
            if m is not None:
                hits.setdefault(m, r)
        if len(hits) < min_members:
            continue
        if any(m not in axes for m in hits) or len({axes[m] for m in hits}) != 1:
            continue
        used = list(hits.values())
        if len(used) == 1:
            return _ok(c, fy, used[0])
        sign = c.sign * c.tag_sign(full)
        return ConceptValue(
            c.name, fy, sign * sum(r.values[fy] for r in used), None,
            f"SUM({full} members)",
            " + ".join(f"{r.label} [{m.split('_', 1)[-1]}]" for m, r in hits.items()),
            "DERIVED", sign=c.tag_sign(full))
    return None


def _resolve_by_tag(c: Concept, stmt: MergedStatement, fy: str) -> ConceptValue | None:
    rows = stmt.rows
    label_re = re.compile(c.label_re, re.IGNORECASE) if c.label_re else None

    if c.sum_groups:
        derived = _resolve_sum(c, rows, fy)
        if derived is not None:
            return derived

    filtered = c.name in _LABEL_FILTERED
    for t in c.tags:
        full = f"us-gaap_{t}"
        for r in rows:
            if r.tag != full or not _usable(r, fy):
                continue
            if filtered:
                if _is_undimensioned(r) and label_re.search(r.label):
                    return _ok(c, fy, r)
            elif r.key == full and not _excluded(c, r):
                return _ok(c, fy, r)

    if filtered:
        # Labels like "..., January 1" / "..., December 31" carry no keyword: the
        # first undimensioned cash row is the opening balance, the last the closing.
        for t in c.tags:
            same = [r for r in rows if r.tag == f"us-gaap_{t}" and _is_undimensioned(r)
                    and not r.is_abstract]
            if len(same) >= 2:
                r = same[0] if c.name == "CFBeginningCash" else same[-1]
                if r.values.get(fy) is not None:
                    return _ok(c, fy, r)
        return None
    return _resolve_by_members(c, stmt, fy)


def _add_on(c: Concept, stmt: MergedStatement, fy: str, cv: ConceptValue) -> ConceptValue:
    """Fold add-on rows (e.g. amortization of intangibles) into a value resolved
    via the trigger tag."""
    if c.add_when is None or cv.status != "OK" or cv.tag != f"us-gaap_{c.add_when[0]}":
        return cv
    extra = []
    for t in c.add_when[1]:
        hit = next((r for r in stmt.rows if r.key == f"us-gaap_{t}" and _usable(r, fy)), None)
        if hit is not None:
            extra.append(hit)
    if not extra:
        return cv
    return ConceptValue(
        c.name, fy, cv.value + c.sign * sum(r.values[fy] for r in extra), None,
        "SUM(" + "+".join([cv.tag] + [r.tag for r in extra]) + ")",
        " + ".join([cv.label] + [r.label for r in extra]), "DERIVED")


def _resolve_by_label(c: Concept, stmt: MergedStatement, fy: str) -> ConceptValue | None:
    if not c.label_re:
        return None
    label_re = re.compile(c.label_re, re.IGNORECASE)
    for r in stmt.rows:
        if _usable(r, fy) and _is_undimensioned(r) and label_re.search(r.label):
            return _ok(c, fy, r)
    return None


def _supplied_view(stmt: MergedStatement, fy: str) -> MergedStatement | None:
    """``stmt`` restricted to the rows whose ``fy`` value came from the year's source
    filing (``sources[fy]``), or None when provenance is unknown or nothing is filtered."""
    src = stmt.sources.get(fy)
    if src is None or not any(r.value_src for r in stmt.rows):
        return None
    rows = [r for r in stmt.rows if r.value_src.get(fy) == src.accession]
    return None if len(rows) == len(stmt.rows) else replace(stmt, rows=rows)


def _resolve_one(c: Concept, statements: dict[str, MergedStatement], fy: str) -> ConceptValue:
    """Tag matching across all of the concept's statements (in order) first, then
    label fallback across them, then a tag reported by a single axis member; the first hit
    wins. A lone member comes last because it is usually one slice (related party) of a
    total the filer presents on a custom-tagged row. The passes run first on the rows the
    year's source filing supplied, so a year resolves from one filing: rows only another
    filing has (another entity's history after a predecessor recast, e.g. KNTK; an older
    presentation's cash rows, e.g. JPM/ENB FY2016) are used only when that finds nothing."""
    present = [(t, statements[t]) for t in c.stypes if t in statements]
    views = [(t, v) for t, s in present if (v := _supplied_view(s, fy)) is not None]
    for group in (views, present):
        for _, stmt in group:
            cv = _resolve_by_tag(c, stmt, fy)
            if cv is not None:
                return _add_on(c, stmt, fy, cv)
        for _, stmt in group:
            cv = _resolve_by_label(c, stmt, fy)
            if cv is not None:
                return cv
        if c.name in _LABEL_FILTERED:
            continue
        for _, stmt in group:
            cv = _resolve_by_members(c, stmt, fy, min_members=1)
            if cv is not None:
                return _add_on(c, stmt, fy, cv)
    return _unmapped(c.name, fy)


def _period_labels(stmt: MergedStatement) -> list[str]:
    """The fiscal-year labels (oldest first), then the statement's other period labels
    (quarter, year-to-date, Q4*, LTM) in period order."""
    annual = list(stmt.fy_labels)
    return annual + [lb for lb in stmt.labels() if lb not in annual]


def resolve(statements: dict[str, MergedStatement]) -> dict[str, dict[str, ConceptValue]]:
    """concept -> period label (fiscal years oldest first, then the quarterly periods)
    -> ConceptValue."""
    out: dict[str, dict[str, ConceptValue]] = {}
    fallback_years = next((_period_labels(s) for s in statements.values()), [])
    for c in CONCEPTS:
        first = next((statements[t] for t in c.stypes if t in statements), None)
        years = _period_labels(first) if first is not None else fallback_years
        out[c.name] = {fy: _resolve_one(c, statements, fy) for fy in years}
    _separate_cash_ends(out, statements)
    _separate_distributions(out)
    _apply_gates(out, statements)
    _reconcile_total_costs(out)
    _guard_revolver(out)
    return out


TOTAL_COST_TOLERANCE = 0.10


def _reconcile_total_costs(out: dict) -> None:
    """TotalCostsAndExpenses must be the IS total: within 10% of revenue - operating income.
    ``OperatingExpenses`` / ``OperatingCostsAndExpenses`` are often a single line or opex
    excluding cost of sales (TRGP "Operating expenses" 1,298 of 13,697; AAPL opex excluding
    COGS), which made the model's operating cost negative or far too small. Such a year is
    set UNMAPPED, so the Model derives operating cost from revenue - operating income."""
    for fy, tc in list(out.get("TotalCostsAndExpenses", {}).items()):
        rev = out.get("Revenue", {}).get(fy)
        oi = out.get("OperatingIncome", {}).get(fy)
        if tc.value is None or rev is None or oi is None or rev.value is None or oi.value is None:
            continue
        # Compared in absolute value: a negated-label total arrives negative here and is
        # flipped to expense-positive later by normalize_expense_signs (total costs are
        # never legitimately negative).
        implied = abs(rev.value - oi.value)
        if abs(abs(tc.value) - implied) > TOTAL_COST_TOLERANCE * max(implied, 1.0):
            out["TotalCostsAndExpenses"][fy] = _unmapped("TotalCostsAndExpenses", fy)


def _apply_gates(out: dict, statements: dict[str, MergedStatement]) -> None:
    """A gated concept-year whose gate concept has no value is re-resolved without the
    gated tags and with the ungated label regex (UNMAPPED if nothing else matches)."""
    for c in CONCEPTS:
        if c.gate is None:
            continue
        ungated = replace(c, tags=tuple(t for t in c.tags if t not in c.gated_tags),
                          label_re=c.ungated_label_re, gate=None, gated_tags=())
        for fy, cv in list(out.get(c.name, {}).items()):
            g = out.get(c.gate, {}).get(fy)
            if cv.status != "UNMAPPED" and (g is None or g.value is None):
                out[c.name][fy] = _resolve_one(ungated, statements, fy)


def _guard_revolver(out: dict) -> None:
    """The drawn revolver is part of total debt, so a RevolverDrawn year is set UNMAPPED
    when TotalDebt is unmapped, when it is at or above TotalDebt (a total-debt row caught
    by the label), or when TotalDebt is a SUM(...) of components that does not include the
    revolver row (a revolver outside the total cannot be split out of it) -- unless
    TotalDebt was built from that same revolver row (a balance sheet whose only debt is
    the revolver, or a revolver tag summed with the components). A single total-including
    tag is assumed to contain the revolver. The Model then splits nothing off."""
    for fy, rv in list(out.get("RevolverDrawn", {}).items()):
        if rv.value is None:
            continue
        td = out.get("TotalDebt", {}).get(fy)
        if td is None or td.value is None:
            out["RevolverDrawn"][fy] = _unmapped("RevolverDrawn", fy)
            continue
        summed = (td.tag or "").startswith("SUM(")
        parts = set((td.tag or "").removeprefix("SUM(").removesuffix(")").split("+"))
        inside = rv.tag in parts            # TotalDebt includes this very revolver row
        if (rv.value >= td.value or summed) and not inside:
            out["RevolverDrawn"][fy] = _unmapped("RevolverDrawn", fy)


_NCI_LABEL = re.compile(r"noncontrolling|minority", re.IGNORECASE)


def _separate_distributions(out: dict) -> None:
    """Distributions and DistributionsToNCI must be two rows. Where both resolved to one
    row in a year, it stays with DistributionsToNCI if its label names noncontrolling /
    minority interests (Distributions is then UNMAPPED), else with Distributions."""
    for fy, d in list(out.get("Distributions", {}).items()):
        n = out.get("DistributionsToNCI", {}).get(fy)
        if n is None or d.row_key is None or d.row_key != n.row_key:
            continue
        if _NCI_LABEL.search(d.label or ""):
            out["Distributions"][fy] = _unmapped("Distributions", fy)
        else:
            out["DistributionsToNCI"][fy] = _unmapped("DistributionsToNCI", fy)


def _separate_cash_ends(out: dict, statements: dict[str, MergedStatement]) -> None:
    """Beginning and ending cash must be two rows. Where both resolved to one row, the row
    stays the ending balance and the beginning is re-resolved without it (remaining tags,
    then the positional rule); if nothing else is found the beginning is UNMAPPED, and
    ``run_checks`` reports the roll-forward as SKIP."""
    cf = statements.get("CF")
    begin = next(c for c in CONCEPTS if c.name == "CFBeginningCash")
    for fy, b in list(out.get("CFBeginningCash", {}).items()):
        e = out.get("CFEndingCash", {}).get(fy)
        if cf is None or e is None or b.row_key is None or b.row_key != e.row_key:
            continue
        view = replace(cf, rows=[r for r in cf.rows if r.key != b.row_key])
        out["CFBeginningCash"][fy] = _resolve_one(begin, {"CF": view}, fy)


# Working-capital concepts are not REQUIRED, but an UNMAPPED one while the balance sheet
# shows such a row usually means a tagging gap (EPD/ET/ENB before member sums). Only a row
# that starts with the trade item counts: "Income taxes payable" / "Interest receivable"
# are not working capital the model carries.
_WC_LABELS = tuple(
    (name, re.compile(rf"^(?!.*(income tax|interest))(accounts |trade |notes )?{word}s?\b",
                      re.IGNORECASE))
    for name, word in (("Receivables", "receivable"), ("Payables", "payable")))


def coverage_warnings(mapping: dict[str, dict[str, ConceptValue]],
                      statements: dict[str, MergedStatement] | None = None) -> list[str]:
    """One line per REQUIRED concept that is UNMAPPED in the latest year, plus Receivables /
    Payables UNMAPPED in the latest year while the balance sheet has a non-abstract row
    labelled (accounts / trade / notes) receivable(s) / payable(s)."""
    warnings = []
    for name in REQUIRED:
        by_fy = mapping.get(name) or {}
        if not by_fy:
            warnings.append(f"{name}: no data (statement missing)")
            continue
        fy = list(by_fy)[-1]
        if by_fy[fy].status == "UNMAPPED":
            warnings.append(f"{name}: UNMAPPED in {fy}")
    bs = (statements or {}).get("BS")
    for name, label_re in _WC_LABELS:
        by_fy = mapping.get(name) or {}
        if bs is None or not by_fy:
            continue
        fy = list(by_fy)[-1]
        rows = [r.label for r in bs.rows if not r.is_abstract and label_re.search(r.label)]
        if by_fy[fy].status == "UNMAPPED" and rows:
            warnings.append(f"{name}: UNMAPPED in {fy} although the balance sheet has "
                            f"\"{rows[0]}\"")
    return warnings


# Model convention for these is "expense positive" (NIToNCI: positive = NCI's share of
# income), which is also the XBRL sign of their us-gaap tags. R-pages show the filer's
# presentation sign, so a negated-label row ("Interest expense (1,783)") arrives negative.
EXPENSE_CONCEPTS = ("TotalCostsAndExpenses", "DA", "Impairments", "InterestExpense",
                    "IncomeTax", "NIToNCI")
# Without an XBRL fact only these are flipped when negative: a tax benefit or a loss
# attributable to NCI is legitimately negative.
_NEVER_NEGATIVE = ("TotalCostsAndExpenses", "DA", "Impairments", "InterestExpense")
_STD_TAG = re.compile(r"us-gaap_\w+")
_ANNUAL_LABEL = re.compile(r"FY(\d{4})$")
_PERIOD_FY = re.compile(r"(?:LTM )?FY(\d{4})\b")


def _reference_annual(label: str, annual: list[str]) -> str | None:
    """The annual label whose sign decision a quarterly label inherits: its own fiscal
    year's when that year has an annual column, else the latest annual before it (the
    quarters of the year in progress and the LTM read the latest 10-K's decision)."""
    m = _PERIOD_FY.search(label)
    if m is None or not annual:
        return None
    fy = int(m.group(1))
    if f"FY{fy}" in annual:
        return f"FY{fy}"
    earlier = [lb for lb in annual if int(lb[2:]) < fy]
    return max(earlier, key=lambda lb: int(lb[2:])) if earlier else annual[-1]


def normalize_expense_signs(mapping: dict[str, dict[str, ConceptValue]],
                            fact_values: Callable[[str], dict[str, float]]
                            ) -> dict[str, dict[str, ConceptValue]]:
    """Return ``mapping`` with the expense concepts in the model's "expense positive" sign.

    ``fact_values(tag)`` gives companyfacts ``{fy: value}`` for a bare us-gaap tag; it is
    the sign authority per (tag, year): a value whose sign differs from ``cv.sign * fact``
    is negated (and ``cv.sign`` flipped, so the Mapping sheet negates that cell). This uses
    only tags in the concept's own tag list. Custom tags, derived sums and listed tags with
    no fact for the year are flipped only when negative, and only for concepts that cannot
    be negative. A label-fallback hit on another us-gaap element is left as reported. The
    input mapping is not modified.

    Quarterly, year-to-date, derived Q4* and LTM labels (anything but ``FYdddd``) have no
    companyfacts fact: each takes the flip decision of its fiscal year's annual label for
    the same tag (``_reference_annual``: the latest 10-K's for the year in progress and the
    LTM), so a row's sign is uniform across every period column. A quarterly label whose
    tag differs from the annual's keeps the fallback rule.
    """
    cache: dict[str, dict[str, float]] = {}

    def fact(tag: str, fy: str) -> float | None:
        if tag not in cache:
            cache[tag] = fact_values(tag) or {}
        return cache[tag].get(fy)

    concepts = {c.name: c for c in CONCEPTS}
    out = dict(mapping)
    for name in EXPENSE_CONCEPTS:
        if name not in mapping or name not in concepts:
            continue
        listed = set(concepts[name].tags)
        by_label = mapping[name]
        annual = [lb for lb in by_label if _ANNUAL_LABEL.fullmatch(lb)]
        flipped: dict[str, bool] = {}

        def decide(lb: str, cv: ConceptValue) -> bool:
            if not cv.value or cv.status == "UNMAPPED":
                return False
            std = bool(cv.tag and _STD_TAG.fullmatch(cv.tag))
            bare = (cv.tag or "").removeprefix("us-gaap_")
            f = fact(bare, lb) if std and bare in listed else None
            if f:
                return (cv.value > 0) != (cv.sign * f > 0)
            if not std or bare in listed:
                return cv.value < 0 and name in _NEVER_NEGATIVE
            # else: a label-fallback hit on some other us-gaap element, whose XBRL sign
            # need not match the concept (KMI "(Gain) loss on divestitures and
            # impairments"): left as reported.
            return False

        for lb in annual:
            flipped[lb] = decide(lb, by_label[lb])
        fixed = {}
        for lb, cv in by_label.items():
            if lb in flipped:
                flip = flipped[lb]
            else:
                ref = _reference_annual(lb, annual)
                inherit = (ref is not None and cv.tag and cv.tag == by_label[ref].tag
                           and cv.value and cv.status != "UNMAPPED")
                flip = flipped[ref] if inherit else decide(lb, cv)
            fixed[lb] = replace(cv, value=-cv.value, sign=-cv.sign) if flip else cv
        out[name] = fixed
    return out
