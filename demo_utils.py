"""Shared Excel formatting helpers for the demo projects.

Every demo follows the same three rules:
  1. Every output row carries Source_File and Source_Row, so any figure can be
     traced straight back to the raw file it came from.
  2. Anything uncertain is never guessed: it is highlighted and listed on a
     Needs_Review sheet with the reason.
  3. Totals are Excel formulas over the detail sheets (not pasted numbers), and
     a Run_Log sheet records what the script read and what it produced.
"""
from __future__ import annotations

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F2937")
HEADER_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
BODY_FONT = Font(name=FONT, size=10)
BOLD_FONT = Font(name=FONT, size=10, bold=True)
TITLE_FONT = Font(name=FONT, size=14, bold=True)
NOTE_FONT = Font(name=FONT, size=9, italic=True, color="555555")
REVIEW_FILL = PatternFill("solid", fgColor="FFF3B0")   # yellow = needs a human look
TOTAL_FILL = PatternFill("solid", fgColor="E5E7EB")
THIN = Side(style="thin", color="D1D5DB")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)

MONEY = '#,##0.00;(#,##0.00);"-"'
DATE = "yyyy-mm-dd"
INT = '#,##0;(#,##0);"-"'


def write_table(ws, headers, rows, start_row=1, formats=None, widths=None, freeze=True):
    """Write a header row plus data rows; return the last row number written."""
    formats = formats or {}
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=start_row, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.border = BOX
    r = start_row
    for row in rows:
        r += 1
        for c, v in enumerate(row, start=1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = BODY_FONT
            cell.border = BOX
            fmt = formats.get(headers[c - 1])
            if fmt:
                cell.number_format = fmt
    if freeze:
        ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    if rows:
        ws.auto_filter.ref = f"A{start_row}:{get_column_letter(len(headers))}{r}"
    autosize(ws, headers, widths)
    return r


def autosize(ws, headers, widths=None):
    widths = widths or {}
    for c, h in enumerate(headers, start=1):
        letter = get_column_letter(c)
        if h in widths:
            ws.column_dimensions[letter].width = widths[h]
            continue
        longest = len(str(h))
        for cell in ws[letter][:400]:
            if cell.value is not None:
                longest = max(longest, len(str(cell.value)))
        ws.column_dimensions[letter].width = min(max(10, longest + 2), 60)


def highlight_row(ws, row, n_cols):
    for c in range(1, n_cols + 1):
        ws.cell(row=row, column=c).fill = REVIEW_FILL


def write_run_log(ws, entries, title="Run log"):
    ws["A1"] = title
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Values on this sheet were recorded by the script at run time."
    ws["A2"].font = NOTE_FONT
    r = 3
    for key, value in entries:
        r += 1
        ws.cell(row=r, column=1, value=key).font = BOLD_FONT
        cell = ws.cell(row=r, column=2, value=value)
        cell.font = BODY_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        if isinstance(value, float):
            cell.number_format = MONEY
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 90
    return r
