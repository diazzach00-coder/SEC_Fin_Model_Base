"""Filing text: notes to the financial statements (from the filing's "Notes" R-pages) and
MD&A / risk factors (from the primary document), as NoteRecords.

- ``html_to_text``: plain text of an HTML document (one logical block per line).
- ``parse_note_page``: one note R-page -> NoteRecord (tables flattened to ``| a | b |`` rows).
- ``chunk``: split long text at paragraph / line / word boundaries; parts join back exactly.
- ``extract_mdna``: the MD&A and risk-factor sections of a 10-K / 10-Q primary document.
- ``collect``: fetch and parse all of one filing's notes (and MD&A), with warnings.
"""
import re
from typing import Callable

import requests
from bs4 import BeautifulSoup, Comment, NavigableString, Tag

from .edgar import ReportEntry, note_reports
from .types import Filing, NoteRecord


# ---- HTML -> plain text ---------------------------------------------------------------------
# Elements that never break a line (a heading split into adjacent <span>s stays one line);
# table cells are separated by a space; every other element starts and ends a line.
_INLINE = {"a", "abbr", "b", "bdi", "bdo", "big", "cite", "code", "del", "dfn", "em", "font",
           "i", "ins", "kbd", "label", "mark", "nobr", "q", "s", "samp", "small", "span",
           "strike", "strong", "sub", "sup", "time", "tt", "u", "var", "wbr",
           "ix:nonnumeric", "ix:nonfraction", "ix:continuation", "ix:footnote"}
_CELLS = {"td", "th"}
_DROP = {"script", "style", "ix:header", "head", "title"}


def _document_text(node) -> str:
    """Text nodes joined: nothing between inline elements, a space around table cells, one
    line break at a block boundary, a blank line for a block without text; whitespace-only
    text nodes count as a space. Iterative (an explicit stack), so a document nested
    thousands of elements deep does not hit the recursion limit."""
    parts: list[str] = []
    pending = False                   # a block boundary was crossed since the last text
    # Stack of (node, entered). A Tag is pushed twice: once to open (push its children),
    # once more after them to close.
    stack: list[tuple] = [(node, False)]
    text_in: list[bool] = []          # per open block: whether it has emitted text
    while stack:
        n, closing = stack.pop()
        if closing:
            name = (n.name or "").lower()
            if name in _CELLS:
                parts.append(" ")
            elif name not in _INLINE:
                got = text_in.pop()
                if not got and name in _PARA_BLOCKS | {"div"}:
                    parts.append("\n\n")               # an empty block is a blank line
                pending = True
            continue
        if isinstance(n, Comment):
            continue
        if isinstance(n, NavigableString):
            s_ = str(n)
            if not s_.strip():
                parts.append(" ")
                continue
            if pending and parts:
                parts.append("\n")
            pending = False
            parts.append(s_)
            for i in range(len(text_in)):
                text_in[i] = True
            continue
        if not isinstance(n, Tag):
            continue
        name = (n.name or "").lower()
        if name in _DROP:
            continue
        if name in _CELLS:
            parts.append(" ")
        elif name not in _INLINE:
            pending = True
            text_in.append(False)
        stack.append((n, True))
        stack.extend((c, False) for c in reversed(list(n.children)))
    return "".join(parts)


def html_to_text(html: str | bytes) -> str:
    """Plain text of an HTML document: the inline-XBRL hidden header, scripts and styles
    removed; inline elements (span, b, a ...) do not break lines, table cells are joined
    with a space, other elements start a line; whitespace collapsed to single spaces within
    lines; runs of blank lines collapsed to one; ends with exactly one newline."""
    soup = BeautifulSoup(html, "html.parser")
    lines, blank = [], False
    for line in _document_text(soup).splitlines():
        line = " ".join(line.split())
        if line:
            lines.append(line)
            blank = False
        elif not blank and lines:
            lines.append("")
            blank = True
    return "\n".join(lines).strip() + "\n"


# ---- Note R-pages ---------------------------------------------------------------------------
_LINE_BLOCKS = {"div", "li", "ul", "ol", "dl", "dt", "dd", "tr", "blockquote", "center",
                "section", "article", "pre", "hr", "tbody", "thead", "tfoot"}
_PARA_BLOCKS = {"p", "h1", "h2", "h3", "h4", "h5", "h6"}
_FOOTNOTE = re.compile(r"\[\d+\]")
_SPACES = re.compile(r"[^\S\n]+")          # whitespace other than newline
_MANY_NL = re.compile(r"\n{3,}")
_CURRENCY_CELL = {"$", "US$", "C$", "CAD$", "€", "£", "¥"}
_TRAILER_CELL = {")", "%", ")%", "%)"}


def _tidy_line(line: str) -> str:
    s = line.strip()
    if s.startswith("| ") and s.endswith(" |"):
        return s
    return _SPACES.sub(" ", s)


def _tidy(text: str) -> str:
    """Footnote markers and non-breaking spaces out; spaces collapsed (except in ``| … |``
    table lines, whose cells are already tidy and whose empty cells are ``|  |``); lines
    stripped; 3+ newlines down to 2; outer whitespace stripped."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\xa0", " ").replace("​", "").replace("﻿", "")
    text = _FOOTNOTE.sub("", text)
    text = "\n".join(_tidy_line(ln) for ln in text.split("\n"))
    return _MANY_NL.sub("\n\n", text).strip()


def _cell_text(cell: Tag) -> str:
    return " ".join(_FOOTNOTE.sub("", _flatten(cell).replace("\xa0", " ")).split())


def _colspan(td: Tag) -> int:
    try:
        return min(max(int(str(td.get("colspan", "1")).strip()), 1), 1000)
    except ValueError:
        return 1


def _merge_symbols(cells: list[list]) -> None:
    """In place, over one row's [text, start, span] cells: a lone currency symbol is moved
    onto the next non-empty cell, a lone ')' / '%' onto the previous one."""
    pending, last = "", None
    for c in cells:
        t = c[0]
        if not t:
            continue
        if t in _CURRENCY_CELL:
            pending += t
            c[0] = ""
        elif t in _TRAILER_CELL and last is not None and not pending:
            last[0] += t
            c[0] = ""
        else:
            c[0] = pending + t
            pending, last = "", c
    if pending:                            # a trailing symbol with nothing after it stays put
        for c in reversed(cells):
            if not c[0]:
                c[0] = pending
                break


def _table_lines(table: Tag) -> str:
    """The table as ``| cell | cell |`` lines, every line with the same number of cells.

    Cells are laid on a grid by colspan; '$' cells are joined to the next value and ')' / '%'
    to the previous one. Grid columns that are empty in every row are dropped. A spanning
    cell (a header over its value column, a "(Millions of dollars)" line) is written once,
    in the first kept column it covers; the rest of the row is padded with empty cells
    (``|  |``). Rows with no text at all are left out."""
    rows: list[list[list]] = []
    for tr in table.find_all("tr"):
        if tr.find_parent("table") is not table:
            continue                       # rows of a nested table are flattened in their cell
        cells, col = [], 0
        for td in tr.find_all(["td", "th"], recursive=False):
            span = _colspan(td)
            cells.append([_cell_text(td), col, span])
            col += span
        _merge_symbols(cells)
        if any(c[0] for c in cells):
            rows.append(cells)
    if not rows:
        return "\n"
    # Anchor columns: those of single-column cells, plus the start of any spanning cell that
    # covers none of them (a label column laid out with colspan). A spanning cell lands on
    # its own start when that is an anchor (a full-width footnote line stays in the label
    # column), else on the first anchor it covers (a date header over its value column).
    texts = [(text, start, span) for r in rows for text, start, span in r if text]
    single = {start for text, start, span in texts if span == 1}
    anchors = single | {start for text, start, span in texts
                        if not any(start <= k < start + span for k in single)}
    ordered = sorted(anchors)
    placed: list[dict[int, str]] = []
    for r in rows:
        m: dict[int, str] = {}
        for text, start, span in r:
            if not text:
                continue
            col = start if start in anchors else next(
                (k for k in ordered if start <= k < start + span), start)
            m[col] = f"{m[col]} {text}" if col in m else text
        placed.append(m)
    cols = ordered
    out = ["| " + " | ".join(m.get(c, "") for c in cols) + " |" for m in placed]
    return "\n\n" + "\n".join(out) + "\n\n"


def _flatten(node) -> str:
    """Text of an HTML fragment: block elements on their own lines, <p>/<h*> as paragraphs,
    tables as pipe rows. Whitespace is tidied by the caller."""
    parts: list[str] = []

    def walk(n) -> None:
        if isinstance(n, Comment):
            return
        if isinstance(n, NavigableString):
            parts.append(str(n).replace("\n", " "))
            return
        if not isinstance(n, Tag):
            return
        name = (n.name or "").lower()
        if name in ("script", "style", "ix:header"):
            return
        if name == "br":
            parts.append("\n")
            for child in n.children:       # html.parser nests "<br>2026</br>" text in the br
                walk(child)
            return
        if name == "table":
            parts.append(_table_lines(n))
            return
        sep = "\n\n" if name in _PARA_BLOCKS else "\n" if name in _LINE_BLOCKS else ""
        parts.append(sep)
        for child in n.children:
            walk(child)
        parts.append(sep)

    for child in (node.children if isinstance(node, Tag) else [node]):
        walk(child)
    return "".join(parts)


_SMALL_WORDS = {"a", "an", "and", "as", "at", "by", "for", "from", "in", "into", "of", "on",
                "or", "per", "the", "to", "vs", "vs.", "with"}
_ACRONYMS = {a.upper(): a for a in (
    "EPS", "VIE", "VIEs", "LLC", "LP", "L.P.", "SEC", "GAAP", "US", "U.S.", "USA", "UK", "NGL",
    "NGLs", "LNG", "CO2", "ARO", "AROs", "AOCI", "OCI", "ASU", "ASC", "FERC", "EBITDA", "LIBOR",
    "SOFR", "IPO", "ESPP", "RSU", "RSUs", "PP&E", "R&D", "M&A", "CEO", "IRS", "OPEB", "ERISA",
    "NOL", "NOLs", "ROU", "LTIP", "ESG", "EMEA")}


def _title_word(word: str, first: bool) -> str:
    core = word.strip("()[],;:\"'")
    if core.upper() in _ACRONYMS:
        return word.replace(core, _ACRONYMS[core.upper()])
    low = word.lower()
    if not first and low in _SMALL_WORDS:
        return low
    # Capitalise each hyphen part at its first letter: "RISK-MANAGEMENT" -> "Risk-Management".
    return "-".join(re.sub(r"[a-z]", lambda m: m.group().upper(), p, count=1)
                    for p in low.split("-"))


def display_title(short_name: str) -> str:
    """A note's display title: as filed when it has lower-case letters; an all-caps
    ShortName ("EARNINGS PER SHARE") is title-cased ("Earnings per Share"), known acronyms
    (EPS, VIE, NGLs, ...) kept upper-case."""
    words = short_name.split()
    if any(c.islower() for c in short_name):
        return " ".join(words)
    return " ".join(_title_word(w, i == 0) for i, w in enumerate(words))


def _page_title(soup: BeautifulSoup) -> str:
    th = soup.find("th", class_="tl") or soup.find("th")
    if th is None:
        return ""
    strong = th.find(["strong", "b"])
    return " ".join((strong or th).get_text(" ").split())


def parse_note_page(html: str, *, ticker: str, filing: Filing, fy: int, q: int | None,
                    note_no: int, r_file_url: str, title: str | None = None) -> NoteRecord:
    """One note R-page -> NoteRecord. ``title`` is the FilingSummary ShortName (the page's
    own title cell when not given), shown via ``display_title``. The text is the note's
    text-block cell(s) flattened: headings and blocks as lines, paragraphs separated by
    blank lines, tables as ``| cell | cell |`` rows; footnote markers and &nbsp; removed."""
    soup = BeautifulSoup(html.replace("\r\n", "\n"), "html.parser")
    table = soup.find("table", class_="report")
    blocks: list[str] = []
    if table is not None:
        for tr in table.find_all("tr", recursive=False):
            for td in tr.find_all("td", class_="text", recursive=False):
                t = _tidy(_flatten(td))
                if t:
                    blocks.append(t)
        text = "\n\n".join(blocks)
    else:
        text = _tidy(html_to_text(html))
    name = display_title(title if title else _page_title(soup))
    return _record(ticker, filing, fy, q, note_no, name, text, r_file_url)


def _record(ticker, filing: Filing, fy, q, note_no, title, text, url) -> NoteRecord:
    return NoteRecord(ticker=ticker, accession=filing.accession, form=filing.form,
                      filing_date=filing.filing_date, period_end=filing.report_date, fy=fy,
                      q=q, note_no=note_no, title=title, text=text, r_file_url=url,
                      chars=len(text))


# ---- Chunking -------------------------------------------------------------------------------
def chunk(text: str, limit: int = 32000) -> list[str]:
    """Split ``text`` into parts of at most ``limit`` characters, cutting after a paragraph
    break, else a line break, else a space (never mid-word; only a single word longer than
    ``limit`` is hard-cut). ``"".join(chunk(text)) == text``; always at least one part."""
    if limit < 1:
        raise ValueError("limit must be positive")
    parts: list[str] = []
    start, n = 0, len(text)
    while n - start > limit:
        window = text[start:start + limit]
        cut = 0
        for min_pos in (limit // 2, 1):    # prefer a cut in the window's second half
            for sep in ("\n\n", "\n", " "):
                i = window.rfind(sep)
                if i >= min_pos:
                    cut = i + len(sep)
                    break
            if cut:
                break
        if not cut:
            cut = limit
        parts.append(text[start:start + cut])
        start += cut
    if start < n or not parts:
        parts.append(text[start:])
    return parts


# ---- MD&A and risk factors ------------------------------------------------------------------
# Minimum section length (heading to next heading): 2,000 chars for MD&A; 200 for risk
# factors, so a 10-Q's short "no material changes" Item 1A is kept (TOC entries are ~25).
_MIN_SECTION = {"MD&A": 2000, "Risk factors": 200}
_ITEM_HEADING = re.compile(r"(?im)^[ \t]*item[ \t]+(1a|2|7)\b[.:]?[ \t]*(.*)$")
_NEXT_HEADING = re.compile(r"(?im)^[ \t]*(?:item[ \t]+(\d+)([a-z]?)\b|part[ \t]+(?:i|ii|iii|iv)\b)")


def _item_key(number: str, suffix: str) -> tuple[int, str]:
    return int(number), suffix.lower()


def _section_end(text: str, start: int, item: str) -> int:
    """Where the section of ``item`` ("1a", "2", "7") ends: the next PART heading or the
    next Item heading numbered above it. A line starting with a lower or equal Item (a
    cross-reference such as "Item 1. Financial Statements" inside a 10-Q's MD&A) is not an
    end. The end of the text when there is none."""
    own = _item_key(item[:-1], item[-1]) if item[-1].isalpha() else _item_key(item, "")
    pos = start
    while (m := _NEXT_HEADING.search(text, pos)) is not None:
        if m.group(1) is None or _item_key(m.group(1), m.group(2) or "") > own:
            return m.start()
        pos = m.end()
    return len(text)
_LOOKS_HTML = re.compile(r"(?i)<html|<document>")


def _next_nonblank(text: str, pos: int) -> str:
    for line in text[pos:pos + 2000].split("\n"):
        if line.strip():
            return line.strip()
    return ""


def extract_mdna(primary: str | bytes, form: str) -> dict[str, str]:
    """``{"MD&A": text, "Risk factors": text}`` from a primary document (HTML or plain text).

    Headings are ``Item 2|7|1A`` lines whose title (same line, or the next non-blank line)
    starts with "management" (MD&A: Item 7 on a 10-K, Item 2 on a 10-Q) or "risk factors"
    (Item 1A). Of several such headings (table of contents + body) the LAST one followed by
    >= 2,000 characters (MD&A) / 200 characters (risk factors) before the section's end
    wins; the section runs from its heading to the next PART heading or the next Item
    heading numbered above it (``_section_end``: a cross-reference line to a lower Item is
    not an end). A section not found is simply absent; never raises."""
    if isinstance(primary, bytes) or _LOOKS_HTML.search(primary):
        primary = html_to_text(primary)
    text = primary.replace("\r\n", "\n").replace("\r", "\n")
    f = (form or "").upper()
    mdna_items = ("7",) if f.startswith("10-K") else ("2",) if f.startswith("10-Q") else ("2", "7")

    found: dict[str, str] = {}
    for m in _ITEM_HEADING.finditer(text):
        item = m.group(1).lower()
        title = (m.group(2).strip() or _next_nonblank(text, m.end() + 1)).lower()
        if item in mdna_items and title.startswith("management"):
            key = "MD&A"
        elif item == "1a" and title.startswith("risk factors"):
            key = "Risk factors"
        else:
            continue
        end = _section_end(text, m.end(), item)
        if end - m.start() >= _MIN_SECTION[key]:
            found[key] = text[m.start():end].strip()     # later occurrences overwrite
    return {k: found[k] for k in ("MD&A", "Risk factors") if k in found}


# ---- One filing -----------------------------------------------------------------------------
def collect(client, filing: Filing, reports: list[ReportEntry], *, ticker: str, fy: int,
            q: int | None, include_mdna: bool = True,
            progress: Callable[[str], None] | None = None) -> tuple[list[NoteRecord], list[str]]:
    """Every note page of ``filing`` (``edgar.note_reports`` order, ``note_no`` 1-based) and,
    with ``include_mdna``, its MD&A / risk factors (``note_no`` 0). A page that cannot be
    fetched or parsed, or an MD&A that cannot be found, is a warning; nothing raises."""
    tag = f"FY{fy} Q{q} {filing.form}" if q else f"FY{fy} {filing.form}"
    records: list[NoteRecord] = []
    warnings: list[str] = []
    entries = note_reports(reports)
    for no, entry in enumerate(entries, 1):
        url = filing.folder_url + entry.html_file
        try:
            html = client.get_text(url)
        except requests.RequestException as exc:
            warnings.append(f"{tag}: note {no} '{entry.short_name}' not fetched ({exc})")
            continue
        try:
            records.append(parse_note_page(html, ticker=ticker, filing=filing, fy=fy, q=q,
                                           note_no=no, title=entry.short_name, r_file_url=url))
        except Exception as exc:  # a page we cannot parse costs that note, never the build
            warnings.append(f"{tag}: note {no} '{entry.short_name}' not parsed "
                            f"({type(exc).__name__}: {exc})")
    if progress:
        progress(f"{tag}: {len(records)} of {len(entries)} notes")

    if include_mdna:
        url = filing.folder_url + filing.primary_doc
        try:
            if not filing.primary_doc:
                raise requests.RequestException("no primary document named")
            html = client.get_text(url)
        except requests.RequestException as exc:
            warnings.append(f"{tag}: primary document not fetched ({exc})")
            return records, warnings
        try:
            sections = extract_mdna(html, filing.form)
        except Exception as exc:  # documented never to raise; belt and braces
            warnings.append(f"{tag}: primary document not parsed ({type(exc).__name__}: {exc})")
            sections = {}
        for title, text in sections.items():
            records.append(_record(ticker, filing, fy, q, 0, title, text, url))
        if "MD&A" not in sections:
            warnings.append(f"{tag}: MD&A not found in primary document")
        if "Risk factors" not in sections and filing.form.upper().startswith("10-K"):
            warnings.append(f"{tag}: Risk factors not found in primary document")
        if progress:
            progress(f"{tag}: " + (", ".join(f"{k} {len(v):,} chars" for k, v in
                                             sections.items()) or "no MD&A"))
    return records, warnings
