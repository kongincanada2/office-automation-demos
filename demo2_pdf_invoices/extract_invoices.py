"""Demo 2 - Pull header fields and line items out of supplier PDF invoices into Excel.

Usage:
    python extract_invoices.py                  # reads ./input/*.pdf
    python extract_invoices.py --input DIR --output FILE

How it works
  * each supplier layout has a small "profile" (the LAYOUTS list below): how to
    recognise it and where each field sits. Adding a supplier = adding a profile.
  * every invoice is checked, not just read:
        line amount = qty x unit price
        sum of lines = printed subtotal
        subtotal + taxes = printed total
        GST = 5% of subtotal
        invoice number not already seen in another file
    Any failure, a missing field or an unknown layout goes to Needs_Review.
  * the check columns in the workbook are live formulas, so the client can see
    exactly why an invoice was flagged.
Text-based PDFs only; scanned images need an OCR step first (quoted separately).
"""
from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
from pathlib import Path

import openpyxl
import pdfplumber

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from demo_utils import (BODY_FONT, BOLD_FONT, BOX, DATE, INT, MONEY, NOTE_FONT,  # noqa: E402
                        TITLE_FONT, TOTAL_FILL, highlight_row, write_run_log, write_table)

HERE = Path(__file__).resolve().parent
NUM = r"([\d,]+\.\d{2})"
LINE_RE = re.compile(rf"^(?P<desc>.+?)\s+(?P<qty>\d+)\s+(?P<price>{NUM[1:-1]})\s+(?P<amount>{NUM[1:-1]})$")

LAYOUTS = [
    {
        "vendor": "Fraser Valley Office Supply",
        "detect": "Fraser Valley Office Supply",
        "fields": {
            "invoice_no": r"Invoice No:\s*(\S+)",
            "date": r"Invoice Date:\s*(\d{4}-\d{2}-\d{2})",
            "subtotal": rf"^Subtotal:\s*{NUM}",
            "gst": rf"^GST \(5%\):\s*{NUM}",
            "pst": rf"^PST \(7%\):\s*{NUM}",
            "total": rf"^Total:\s*{NUM}",
        },
        "date_format": "%Y-%m-%d",
        "lines_start": r"^Description Qty Unit Price Amount$",
        "lines_end": r"^Subtotal:",
        "required": ["invoice_no", "date", "subtotal", "gst", "pst", "total"],
    },
    {
        "vendor": "Pacific Crate & Packaging",
        "detect": "Pacific Crate & Packaging",
        "fields": {
            "invoice_no": r"Inv #\s*(\S+)",
            "date": r"^Date:\s*(\d{2} \w{3} \d{4})",
            "subtotal": rf"^Net\s+{NUM}",
            "gst": rf"^Tax GST 5%\s+{NUM}",
            "total": rf"^Amount Due\s+{NUM}",
        },
        "date_format": "%d %b %Y",
        "lines_start": r"^Item Qty Price Line Total$",
        "lines_end": r"^Net\s",
        "required": ["invoice_no", "date", "subtotal", "gst", "total"],
    },
]


def money(text):
    return float(text.replace(",", "")) if text is not None else None


def read_pdf(path):
    with pdfplumber.open(path) as pdf:
        return [(i, page.extract_text() or "") for i, page in enumerate(pdf.pages, start=1)]


def extract(path):
    pages = read_pdf(path)
    text = "\n".join(t for _, t in pages)
    layout = next((l for l in LAYOUTS if l["detect"] in text), None)
    inv = {"file": path.name, "page": 1, "issues": [], "lines": []}
    if layout is None:
        inv["vendor"] = None
        inv["issues"].append("Layout not recognised - needs a new profile or manual entry")
        if not text.strip():
            inv["issues"].append("No text layer (probably a scan) - needs OCR")
        return inv
    inv["vendor"] = layout["vendor"]
    for field, pattern in layout["fields"].items():
        m = re.search(pattern, text, flags=re.MULTILINE)
        inv[field] = m.group(1) if m else None
        if m is None and field in layout["required"]:
            label = {"invoice_no": "invoice number", "date": "invoice date"}.get(field, field.upper())
            inv["issues"].append(f"Field not found on PDF: {label}")
    for f in ("subtotal", "gst", "pst", "total"):
        inv[f] = money(inv.get(f))
    if inv.get("date"):
        try:
            inv["date"] = dt.datetime.strptime(inv["date"], layout["date_format"]).date()
        except ValueError:
            inv["issues"].append(f"Unreadable date '{inv['date']}'")
            inv["date"] = None

    # line items
    for page_no, page_text in pages:
        inside = False
        for line_no, line in enumerate(page_text.splitlines(), start=1):
            if re.search(layout["lines_start"], line):
                inside = True
                continue
            if inside and re.search(layout["lines_end"], line):
                inside = False
                continue
            if inside:
                m = LINE_RE.match(line.strip())
                if m:
                    inv["lines"].append({"desc": m["desc"], "qty": int(m["qty"]), "price": money(m["price"]),
                                         "amount": money(m["amount"]), "page": page_no, "line": line_no})
                elif line.strip():
                    inv["issues"].append(f"Could not read line on page {page_no}: '{line.strip()}'")

    # arithmetic checks (the same checks are repeated as formulas in the workbook)
    for ln in inv["lines"]:
        if abs(ln["qty"] * ln["price"] - ln["amount"]) > 0.005:
            inv["issues"].append(f"Line '{ln['desc']}': {ln['qty']} x {ln['price']:,.2f} != {ln['amount']:,.2f}")
    if not inv["lines"]:
        inv["issues"].append("No line items found")
    lines_sum = round(sum(l["amount"] for l in inv["lines"]), 2)
    if inv["subtotal"] is not None and abs(lines_sum - inv["subtotal"]) > 0.005:
        inv["issues"].append(f"Lines add up to {lines_sum:,.2f} but printed subtotal is {inv['subtotal']:,.2f}")
    if None not in (inv["subtotal"], inv["total"]):
        taxes = (inv["gst"] or 0) + (inv.get("pst") or 0)
        if abs(inv["subtotal"] + taxes - inv["total"]) > 0.005:
            inv["issues"].append(f"Subtotal + taxes = {inv['subtotal'] + taxes:,.2f} but printed total is "
                                 f"{inv['total']:,.2f}")
    if None not in (inv["subtotal"], inv["gst"]) and abs(round(inv["subtotal"] * 0.05, 2) - inv["gst"]) > 0.015:
        inv["issues"].append(f"GST {inv['gst']:,.2f} is not 5% of subtotal")
    return inv


def build_workbook(invoices, out_path):
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_inv = wb.create_sheet("Invoices")
    ws_lines = wb.create_sheet("Line_Items")
    ws_rev = wb.create_sheet("Needs_Review")
    ws_log = wb.create_sheet("Run_Log")

    # Line_Items first (Invoices refers to it)
    lheaders = ["Invoice No", "Vendor", "Description", "Qty", "Unit Price", "Amount", "Check: Qty x Price - Amount",
                "Source_File", "Page", "Text line"]
    lrows = []
    for inv in invoices:
        for ln in inv["lines"]:
            lrows.append([inv.get("invoice_no"), inv["vendor"], ln["desc"], ln["qty"], ln["price"], ln["amount"],
                          None, inv["file"], ln["page"], ln["line"]])
    l_last = write_table(ws_lines, lheaders, lrows, formats={"Qty": INT, "Unit Price": MONEY, "Amount": MONEY,
                                                             "Check: Qty x Price - Amount": MONEY},
                         widths={"Check: Qty x Price - Amount": 16, "Description": 34})
    for r in range(2, l_last + 1):
        ws_lines[f"G{r}"] = f"=ROUND(D{r}*E{r}-F{r},2)"
        ws_lines[f"G{r}"].number_format = MONEY
        ws_lines[f"G{r}"].font = BODY_FONT

    # Invoices
    iheaders = ["Vendor", "Invoice No", "Invoice Date", "Subtotal", "GST", "PST", "Total",
                "Lines total", "Check: Subtotal - Lines", "Check: Total - (Sub+GST+PST)", "Status", "Issues",
                "Source_File", "Page"]
    irows = []
    for inv in invoices:
        irows.append([inv["vendor"], inv.get("invoice_no"), inv.get("date"), inv.get("subtotal"), inv.get("gst"),
                      inv.get("pst"), inv.get("total"), None, None, None,
                      "Review" if inv["issues"] else "OK", "; ".join(inv["issues"]) or None, inv["file"], inv["page"]])
    i_last = write_table(ws_inv, iheaders, irows,
                         formats={"Invoice Date": DATE, "Subtotal": MONEY, "GST": MONEY, "PST": MONEY,
                                  "Total": MONEY},
                         widths={"Issues": 60, "Check: Subtotal - Lines": 15, "Check: Total - (Sub+GST+PST)": 17,
                                 "Lines total": 13, "Vendor": 28})
    lines_rng = f"Line_Items!$F$2:$F${max(l_last, 2)}"
    inv_rng = f"Line_Items!$A$2:$A${max(l_last, 2)}"
    file_rng = f"Line_Items!$H$2:$H${max(l_last, 2)}"
    for r in range(2, i_last + 1):
        ws_inv[f"H{r}"] = f"=SUMIFS({lines_rng},{inv_rng},B{r},{file_rng},M{r})"
        ws_inv[f"I{r}"] = f"=ROUND(D{r}-H{r},2)"
        ws_inv[f"J{r}"] = f"=ROUND(G{r}-(D{r}+E{r}+F{r}),2)"
        for c in "HIJ":
            ws_inv[f"{c}{r}"].number_format = MONEY
            ws_inv[f"{c}{r}"].font = BODY_FONT
        if ws_inv[f"K{r}"].value == "Review":
            highlight_row(ws_inv, r, len(iheaders))

    # Needs_Review
    rrows = [[inv["file"], inv.get("invoice_no"), inv["vendor"], issue]
             for inv in invoices for issue in inv["issues"]]
    write_table(ws_rev, ["Source_File", "Invoice No", "Vendor", "Issue"], rrows, widths={"Issue": 80})

    # Summary by vendor (formulas over Invoices)
    vendors = sorted({inv["vendor"] for inv in invoices if inv["vendor"]})
    ws_sum["A1"] = "Supplier invoices extracted from PDF"
    ws_sum["A1"].font = TITLE_FONT
    ws_sum["A2"] = ("Formulas over the Invoices sheet. 'Ready to post' excludes invoices marked Review - "
                    "check those against the PDF first.")
    ws_sum["A2"].font = NOTE_FONT
    sh = ["Vendor", "Invoices", "Needs review", "Subtotal", "GST", "PST", "Total (all)", "Total ready to post"]
    for c, h in enumerate(sh, start=1):
        cell = ws_sum.cell(row=4, column=c, value=h)
        cell.font = BOLD_FONT
        cell.fill = TOTAL_FILL
        cell.border = BOX
    rng = lambda col: f"Invoices!${col}$2:${col}${i_last}"  # noqa: E731
    for i, v in enumerate(vendors, start=5):
        ws_sum.cell(row=i, column=1, value=v).font = BODY_FONT
        f = {
            2: f"=COUNTIF({rng('A')},$A{i})",
            3: f"=COUNTIFS({rng('A')},$A{i},{rng('K')},\"Review\")",
            4: f"=SUMIFS({rng('D')},{rng('A')},$A{i})",
            5: f"=SUMIFS({rng('E')},{rng('A')},$A{i})",
            6: f"=SUMIFS({rng('F')},{rng('A')},$A{i})",
            7: f"=SUMIFS({rng('G')},{rng('A')},$A{i})",
            8: f"=SUMIFS({rng('G')},{rng('A')},$A{i},{rng('K')},\"OK\")",
        }
        for c, formula in f.items():
            cell = ws_sum.cell(row=i, column=c, value=formula)
            cell.number_format = INT if c in (2, 3) else MONEY
            cell.font = BODY_FONT
            cell.border = BOX
        ws_sum.cell(row=i, column=1).border = BOX
    tr = 5 + len(vendors)
    ws_sum.cell(row=tr, column=1, value="All suppliers").font = BOLD_FONT
    for c in range(2, 9):
        col = openpyxl.utils.get_column_letter(c)
        cell = ws_sum.cell(row=tr, column=c, value=f"=SUM({col}5:{col}{tr - 1})")
        cell.number_format = INT if c in (2, 3) else MONEY
        cell.font = BOLD_FONT
    for c in range(1, 9):
        ws_sum.cell(row=tr, column=c).fill = TOTAL_FILL
        ws_sum.cell(row=tr, column=c).border = BOX
    ws_sum.cell(row=tr + 2, column=1, value="PDF files read (Run_Log)").font = BODY_FONT
    ws_sum.cell(row=tr + 2, column=2, value="=Run_Log!$B$6").number_format = INT
    ws_sum.cell(row=tr + 3, column=1, value="Invoices on Invoices sheet").font = BODY_FONT
    ws_sum.cell(row=tr + 3, column=2, value=f"=COUNTA({rng('M')})").number_format = INT
    ws_sum.column_dimensions["A"].width = 32
    for c in "BCDEFGH":
        ws_sum.column_dimensions[c].width = 15

    write_run_log(ws_log, [
        ("Script", "extract_invoices.py"),
        ("Status", "Completed"),
        ("PDF files read", len(invoices)),       # row 6 - used by Summary
        ("Run at", dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Invoices flagged for review", sum(1 for i in invoices if i["issues"])),
        ("Line items extracted", len(lrows)),
        ("Supplier profiles available", ", ".join(l["vendor"] for l in LAYOUTS)),
    ])
    assert ws_log["A6"].value == "PDF files read"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--input", type=Path, default=HERE / "input")
    ap.add_argument("--output", type=Path, default=HERE / "output" / "invoices_extracted.xlsx")
    args = ap.parse_args()
    invoices = [extract(p) for p in sorted(args.input.glob("*.pdf"))]
    seen = {}
    for inv in invoices:
        key = (inv["vendor"], inv.get("invoice_no"))
        if inv.get("invoice_no") and key in seen:
            inv["issues"].append(f"Invoice number already seen in {seen[key]} - possible duplicate")
        seen.setdefault(key, inv["file"])
    invoices.sort(key=lambda i: (i["vendor"] or "", i.get("date") or dt.date.max, i["file"]))
    build_workbook(invoices, args.output)
    flagged = [i for i in invoices if i["issues"]]
    print(f"Read {len(invoices)} PDFs, {sum(len(i['lines']) for i in invoices)} line items; "
          f"{len(flagged)} flagged for review")
    for i in flagged:
        print(f"  {i['file']}: {'; '.join(i['issues'])}")
    print(f"Saved {args.output}")


if __name__ == "__main__":
    main()
