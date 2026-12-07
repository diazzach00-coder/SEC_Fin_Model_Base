import json
import zipfile
from dataclasses import replace
from datetime import datetime, timezone
from io import BytesIO

import pytest

from oke_build import BIG_NOTE_CHARS, K, Q, quarterly
from sec_model import companions as C
from sec_model.workbook import ai_sheets as A

BUILT = datetime(2026, 12, 5, 12, 0, tzinfo=timezone.utc)


@pytest.fixture(scope="module")
def okeq():
    return quarterly()


@pytest.fixture(scope="module")
def payload(okeq):
    k = okeq.kwargs
    facts = A.facts_from(okeq.statements, okeq.forecast, okeq.periods, {
        "ticker": "OKE", "currency": "USD", "fy_labels": k["fy_labels"],
        "fcst_labels": k["fcst_labels"], "fy_ends": k["fy_ends"], "spec": k["spec"]})
    notes = [replace(n) for n in okeq.notes]
    notes[1].truncated_in_workbook = True                # truncated in the workbook only
    return C.payload("OKE", okeq.periods, facts, notes, okeq.filings_rows, built_at=BUILT)


def test_json_round_trips(payload, okeq):
    data = json.loads(C.write_json(payload).decode("utf-8"))
    assert list(data) == ["ticker", "built_at", "periods", "facts", "notes", "filings"]
    assert data["ticker"] == "OKE" and data["built_at"] == "2026-12-05T12:00:00+00:00"
    assert [p["label"] for p in data["periods"]] == [p.label for p in okeq.periods]
    q4 = next(p for p in data["periods"] if p["label"] == "FY2025 Q4*")
    assert q4 == {"label": "FY2025 Q4*", "end": "2025-12-31", "months": 3, "kind": "derived_q",
                  "fallback_recipe": None,
                  "fy": 2025, "q": 4, "recipe": ["minus", "FY2025", "FY2025 9M"]}
    assert len(data["facts"]) == len(payload["facts"])
    spot = next(f for f in data["facts"] if f["period_label"] == "FY2026 Q3"
                and f["statement"] == "IS" and f["value"] == 12455.0)
    assert spot["accession"] == Q.accession and spot["period_end"] == "2026-09-30"
    assert spot["filing_date"] == "2026-11-04"
    big = next(n for n in data["notes"] if n["chars"] == BIG_NOTE_CHARS)
    assert len(big["text"]) == BIG_NOTE_CHARS and big["truncated_in_workbook"] is True
    assert big["fy"] == 2025 and big["q"] is None and big["accession"] == K.accession
    assert [f["accession"] for f in data["filings"]] == [K.accession, Q.accession]
    assert data["filings"][1]["fiscal_quarter"] == 3
    # Round trip: dumping the parsed JSON again gives the same document.
    assert json.loads(json.dumps(data)) == data


def test_markdown_one_section_per_filing(okeq):
    md = C.write_md(okeq.notes, okeq.filings_rows).decode("utf-8")
    sections = [ln for ln in md.splitlines() if ln.startswith("## ")]
    assert sections == ["## FY2025 10-K (filed 2026-02-24)", "## FY2026 Q3 10-Q (filed 2026-11-04)"]
    q_part = md.split("## FY2026 Q3 10-Q (filed 2026-11-04)")[1]
    assert q_part.index("### MD&A") < q_part.index("### Note 5 — Debt")
    assert "| $500 at 4.0% due July 2027 | $500 |" in q_part
    k_part = md.split("## FY2026 Q3")[0]
    assert "### Note 7 — Commitments and Contingencies" in k_part
    big = next(n for n in okeq.notes if n.chars == BIG_NOTE_CHARS)
    assert big.text in md                                   # full text, never truncated


def test_markdown_note_without_a_filing_row_and_heading_escape(okeq):
    n = replace(okeq.notes[2], accession="other", text="# not a heading\nbody")
    md = C.write_md([n], []).decode("utf-8")
    assert [ln for ln in md.splitlines() if ln.startswith("## ")] == \
        ["## FY2026 Q3 10-Q (filed 2026-11-04)"]
    assert "\\# not a heading" in md


def test_bundle_zip():
    data = C.bundle_zip("OKE", b"xlsx", b"{}", b"# md")
    with zipfile.ZipFile(BytesIO(data)) as z:
        assert z.namelist() == ["OKE_model.xlsx", "OKE_data.json", "OKE_notes.md"]
        assert z.read("OKE_model.xlsx") == b"xlsx" and z.read("OKE_notes.md") == b"# md"
    with zipfile.ZipFile(BytesIO(C.bundle_zip("OKE", b"x", None, None))) as z:
        assert z.namelist() == ["OKE_model.xlsx"]


def test_period_dict_carries_both_recipes(okeq):
    by_label = {p.label: C.period_dict(p) for p in okeq.periods}
    assert by_label["FY2025 Q4*"]["recipe"] == ["minus", "FY2025", "FY2025 9M"]
    assert by_label["FY2025 Q4*"]["fallback_recipe"] is None
    assert by_label["FY2026 Q3"]["fallback_recipe"] == ["minus", "FY2026 9M", "FY2026 6M"]
    assert by_label["FY2026 Q3"]["recipe"] is None
    assert by_label["FY2025"]["fallback_recipe"] is None


def test_markdown_title_always_names_the_ticker(okeq):
    md = C.write_md([], okeq.filings_rows, ticker="OKE").decode("utf-8")
    assert md.startswith("# OKE filing notes\n")
    assert C.write_md(okeq.notes, okeq.filings_rows).decode("utf-8").startswith("# OKE filing notes\n")
