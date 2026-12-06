from dataclasses import dataclass, field
from datetime import date


@dataclass(frozen=True)
class Filing:
    cik: int
    accession: str          # "0001039684-26-000012"
    form: str               # "10-K" | "10-K/A" | "10-KT"
    filing_date: date
    report_date: date       # fiscal year end
    primary_doc: str

    @property
    def fy_label(self) -> str:
        return "FY" + str(self.report_date.year)

    @property
    def folder_url(self) -> str:
        return f"https://www.sec.gov/Archives/edgar/data/{self.cik}/{self.accession.replace('-', '')}/"


@dataclass(frozen=True)
class Period:
    end: date
    months: int | None          # None = instant (BS); 3/6/9/12 for durations
    label: str                  # "FY2025", "FY2026 Q3", "FY2026 9M", "FY2026 Q4*", "LTM FY2026 Q3"
    kind: str                   # "annual" | "quarter" | "ytd" | "derived_q" | "ltm"
    fy: int
    q: int | None               # 1..4 for quarter/derived_q; the ytd's ending quarter for ytd; the latest quarter for ltm; None for annual
    recipe: tuple | None = None # ("minus", label_a, label_b) | ("ltm", fy_label, ytd_label, ytd_prior_label) | None
    fallback_recipe: tuple | None = None  # for "quarter" periods whose 3-month column may be absent (CF): ("minus", "FY2026 9M", "FY2026 6M"); Q1: ("copy", "FY2026 3M")

    @property
    def is_derived(self) -> bool:
        return self.kind in ("derived_q", "ltm")


@dataclass
class NoteRecord:
    ticker: str
    accession: str
    form: str
    filing_date: date
    period_end: date
    fy: int
    q: int | None               # None for a 10-K
    note_no: int                # 1-based order in the filing; 0 for MD&A / Risk factors
    title: str
    text: str
    r_file_url: str
    chars: int
    truncated_in_workbook: bool = False


@dataclass(frozen=True)
class Column:
    end: date
    months: int | None      # None for instant (BS)
    label: str              # header text as shown


@dataclass
class Row:
    key: str                # tag, or f"{tag}|{label}" for dimensional duplicates
    tag: str                # "us-gaap_ProfitLoss", "epd_DepreciationAndAccretion"
    label: str
    indent: int
    is_abstract: bool
    unit: str               # "money" | "shares" | "perunit" | "other"
    values: list            # list[float | None], one per Column


@dataclass
class ParsedStatement:
    stype: str              # "IS" | "BS" | "CF"
    title: str
    currency: str           # "USD" | "CAD" ...
    money_scale: float      # multiplier to millions: 1 for "$ in Millions", 0.001 for thousands
    share_scale: float
    columns: list           # list[Column]
    rows: list              # list[Row]
    source_url: str


@dataclass
class SourceRec:
    accession: str
    form: str
    filing_date: date
    r_url: str
    scale_text: str


@dataclass
class MergedRow:
    key: str
    tag: str
    label: str
    indent: int
    is_abstract: bool
    unit: str
    values: dict            # dict[str, float | None]  fy_label -> value
    still_reported: bool
    value_src: dict = field(default_factory=dict)   # period label -> accession that supplied it


@dataclass
class MergedStatement:
    stype: str
    currency: str
    fy_labels: list         # annual period labels, oldest -> newest
    fy_ends: dict           # fy_label -> date
    rows: list              # list[MergedRow]; values keyed by Period.label
    sources: dict           # period label -> SourceRec
    periods: list = field(default_factory=list)   # list[Period], ordered as sheets show them

    def __post_init__(self):
        # Built without periods (old shape): the annual periods of fy_labels/fy_ends.
        if not self.periods and all(lb in self.fy_ends and lb[2:].isdigit()
                                    for lb in self.fy_labels):
            self.periods = [Period(end=self.fy_ends[lb], months=12, label=lb, kind="annual",
                                   fy=int(lb[2:]), q=None) for lb in self.fy_labels]

    def labels(self) -> list:
        return [p.label for p in self.periods]


@dataclass
class ConceptValue:
    concept: str
    fy: str
    value: float | None
    row_key: str | None
    tag: str | None
    label: str | None
    status: str             # "OK" | "UNMAPPED" | "DERIVED"
    # Per-cell sign applied to the As-Reported value (on top of the concept's sign): -1 for an
    # income-positive tag mapped to an expense concept, or a negated-label row whose
    # presentation sign is opposite to the XBRL fact. The Mapping sheet applies it per year.
    sign: int = 1


@dataclass
class CheckResult:
    name: str
    fy: str
    status: str             # "PASS" | "WARN" | "FAIL" | "SKIP"
    lhs: float | None
    rhs: float | None
    tolerance: float
    note: str


@dataclass
class MarketInputs:
    price: float | None = None
    beta: float = 1.0
    risk_free: float = 0.0425
    mrp: float = 0.055


class UserFacingError(Exception):
    """Message is safe to show to the end user verbatim."""
