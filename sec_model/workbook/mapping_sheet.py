"""Mapping sheet: one row per concept; value cells INDEX/MATCH off an editable key block.

One value column and one key column per period label (annual first, then the quarterly
periods); each value formula reads that period's column on the As-Reported sheet
(`asreported.period_columns`), so a derived As-Reported cell flows through live.
"""
from openpyxl.styles import Alignment, Font

from sec_model.concepts import CONCEPTS
from sec_model.types import MergedStatement
from . import styles as S
from .asreported import period_columns

_FONT_HEADER_DERIVED = Font(name=S.FONT_NAME, size=10, bold=True, italic=True)

SHEET_NAME = "Mapping"


def _sheet_for(cv, concept, statements: dict[str, MergedStatement]) -> str:
    """Statement type a ConceptValue resolved on: the first of the concept's ``stypes`` whose
    statement contains ``row_key`` (bare-tag keys can exist on several statements), else stypes[0]."""
    if cv is not None and cv.row_key is not None:
        for stype in concept.stypes:
            stmt = statements.get(stype)
            if stmt is not None and any(r.key == cv.row_key for r in stmt.rows):
                return stype
    return concept.stypes[0]


def write_mapping(wb, mapping: dict, stmt_sheets: dict[str, str],
                  statements: dict[str, MergedStatement], labels: list[str],
                  concepts=None) -> dict:
    """Write the Mapping sheet.

    ``stmt_sheets``: stype -> As-Reported sheet name; ``statements``: stype -> MergedStatement
    (column of each period on its sheet is `asreported.period_columns` of the statement).
    ``labels``: every period label in sheet order, annual first (the old call passes the
    fiscal-year labels). Status and statement come from the latest ANNUAL label.
    Returns {"rows": {concept: row}, "value_cols": {label: col}, "key_cols": {label: col}}.
    """
    concepts = CONCEPTS if concepts is None else concepts
    ws = S.get_sheet(wb, SHEET_NAME)
    fy_labels = list(labels)
    kinds = {p.label: p.kind for st in statements.values() for p in st.periods}
    src_cols = {stype: period_columns(st) for stype, st in statements.items()}
    n = len(fy_labels)
    value_cols = {fy: S.DSC + i for i, fy in enumerate(fy_labels)}
    spacer = S.DSC + n
    key_cols = {fy: spacer + 1 + i for i, fy in enumerate(fy_labels)}
    tag_col, label_col = spacer + 1 + n, spacer + 2 + n
    S.title_bar(ws, 2, "Concept Mapping", label_col,
                subtitle="Edit a yellow row key to repoint a concept to another As-Reported row")
    S.header_row(ws, 4, ["Concept", "Status", "Statement"], 1)
    S.header_row(ws, 4, list(fy_labels), S.DSC)
    S.header_row(ws, 4, [f"Key {fy}" for fy in fy_labels], spacer + 1)
    for fy in fy_labels:
        if kinds.get(fy) in ("derived_q", "ltm"):
            ws.cell(4, value_cols[fy]).font = _FONT_HEADER_DERIVED
            ws.cell(4, key_cols[fy]).font = _FONT_HEADER_DERIVED
    S.header_row(ws, 4, ["Tag (latest)", "Label (latest)"], tag_col)
    S.set_widths(ws, {"A": 26, "B": 11, "C": 18, spacer: 3, tag_col: 40, label_col: 48})
    for c in list(value_cols.values()):
        S.set_widths(ws, {c: 13})
    for c in key_cols.values():
        S.set_widths(ws, {c: 24})
    ws.freeze_panes = "D5"

    annual = [fy for fy in fy_labels if kinds.get(fy, "annual") == "annual"]
    latest = annual[-1] if annual else (fy_labels[-1] if fy_labels else None)
    rows: dict[str, int] = {}
    for r, concept in enumerate(concepts, start=5):
        rows[concept.name] = r
        per_fy = mapping.get(concept.name, {})
        cv_latest = per_fy.get(latest)
        latest_stype = _sheet_for(cv_latest, concept, statements)
        latest_ok = latest_stype in statements and latest_stype in stmt_sheets
        status = cv_latest.status if (cv_latest and latest_ok) else "UNMAPPED"
        ws.cell(r, 1, concept.name).font = S.FONT_BOLD
        ws.cell(r, 2, status).font = S.FONT_BASE
        ws.cell(r, 3, stmt_sheets[latest_stype] if latest_ok else "").font = S.FONT_BASE
        for fy in fy_labels:
            cv = per_fy.get(fy)
            stype = _sheet_for(cv, concept, statements)
            stmt = statements.get(stype)
            sheet = stmt_sheets.get(stype)
            vcell = ws.cell(r, value_cols[fy])
            kcell = ws.cell(r, key_cols[fy])
            vcell.number_format = S.FMT_MONEY
            if cv is not None and cv.row_key is None and cv.value is not None:
                vcell.value = cv.value            # DERIVED / companyfacts: no As-Reported cell
                vcell.font = S.FONT_INPUT
                kcell.value = cv.tag or ""
                kcell.font = S.FONT_DROPPED
                continue
            kcell.fill = S.FILL_INPUT
            kcell.font = S.FONT_INPUT
            if cv is not None and cv.row_key is not None:
                kcell.value = cv.row_key
            src_col = src_cols[stype].get(fy) if stmt is not None else None
            if sheet is None or src_col is None:
                continue                          # no source statement/period: no formula
            sc = S.col(src_col)
            sign = "-" if concept.sign * (cv.sign if cv is not None else 1) == -1 else ""
            ref = (f"INDEX('{sheet}'!{sc}:{sc}, "
                   f"MATCH({kcell.coordinate}, '{sheet}'!$A:$A, 0))")
            # A blank source cell must stay "" (INDEX of a blank would read as 0 and enter AVERAGE).
            vcell.value = f'=IFERROR(IF({ref}="","",{sign}{ref}),"")'
            vcell.font = S.FONT_FORMULA
        ws.cell(r, tag_col, (cv_latest.tag or "") if cv_latest else "").font = S.FONT_BASE
        latest_label = (cv_latest.label or "") if cv_latest else ""
        if status == "UNMAPPED" and concept.unmapped_note:
            latest_label = concept.unmapped_note
        ws.cell(r, label_col, latest_label).font = S.FONT_BASE
        ws.cell(r, tag_col).alignment = Alignment(wrap_text=False)
    return {"rows": rows, "value_cols": value_cols, "key_cols": key_cols}
