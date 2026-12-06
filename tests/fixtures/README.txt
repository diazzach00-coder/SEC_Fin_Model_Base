Real SEC filings (newest plain 10-K at fetch time) saved by scripts/fetch_fixtures.py.
Each folder: FilingSummary.xml plus the chosen income statement (IS.htm), balance sheet (BS.htm)
and cash flow (CF.htm) R-pages.

KNTK  - the "$ in Thousands" filer (also "shares in Thousands"); all others are "$ in Millions".
ORCL  - the non-December fiscal year end (May 31, 2026).
JPM   - the bank (bank layout: Consolidated Statements of Income).
OKE   - standard December FYE; Income Statement R3, Balance Sheet R7, Cash Flow R9.
EPD   - Balance Sheet (R3) is listed before the Income Statement (R5); CF R7.
ET    - standard December FYE; IS R4, BS R2, CF R7.

10-Q folders (scripts/fetch_fixtures.py --quarterly; newest plain 10-Q at fetch time): FilingSummary.xml,
IS/BS/CF R-pages, the first three "Notes" R-pages (NOTE_01..03.htm) and PRIMARY.txt.
PRIMARY.txt is PLAIN TEXT, not HTML: the primary document's full text (BeautifulSoup get_text with
the inline-XBRL hidden header, scripts and styles removed; whitespace collapsed within lines; runs
of blank lines collapsed to one; capped at 800 KB). It holds the whole MD&A (Part I, Item 2).

OKE_10Q - 10-Q acc 0001039684-26-000039, period end 2026-09-30; IS R2, BS R6, CF R8; notes R11-R13;
          PRIMARY.txt plain text, 158 KB, MD&A heading at byte 76,458.
EPD_10Q - 10-Q acc 0001061219-26-000031, period end 2026-09-30; IS R4, BS R2, CF R6; notes R8-R10;
          PRIMARY.txt plain text, 258 KB, MD&A heading at byte 115,353.
