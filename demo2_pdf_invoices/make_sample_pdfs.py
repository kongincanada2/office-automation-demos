"""Generate FICTIONAL supplier invoices as PDFs in two different layouts.
All companies, numbers and amounts are made up. Every page is stamped SAMPLE.

Planted problems the extractor should catch:
  * one invoice whose printed total does not equal subtotal + taxes
  * one invoice whose line items do not add up to the printed subtotal
  * one invoice with no invoice date
"""
import datetime as dt
import random
from pathlib import Path

from reportlab.lib import colors
from reportlab.lib.pagesizes import LETTER
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

random.seed(4417)
HERE = Path(__file__).parent
IN = HERE / "input"
IN.mkdir(exist_ok=True)
STYLES = getSampleStyleSheet()

VENDOR_A = {
    "name": "Fraser Valley Office Supply Ltd. (fictional)",
    "address": "100 Sample Road, Abbotsford, BC",
    "items": [("Copy paper, letter, 10-ream box", 54.00), ("Toner cartridge, black", 129.00),
              ("Shipping labels, 4x6 (roll)", 18.50), ("Packing tape, 6-pack", 22.00),
              ("Archive boxes, 10-pack", 46.75), ("Receipt printer paper, 50 rolls", 61.00)],
}
VENDOR_B = {
    "name": "Pacific Crate & Packaging Co. (fictional)",
    "address": "200 Example Way, Delta, BC",
    "items": [("Corrugated carton 18x12x12", 2.35), ("Bubble wrap 24in x 250ft", 48.00),
              ("Pallet wrap film", 31.50), ("Kraft void fill, 1000ft", 39.00)],
}
BILL_TO = "Cedar Lane Home Goods (fictional)"


def stamp(canvas, doc):
    canvas.saveState()
    canvas.setFont("Helvetica-Bold", 9)
    canvas.setFillColor(colors.red)
    canvas.drawString(0.75 * inch, 0.5 * inch, "SAMPLE - FICTIONAL DATA FOR DEMONSTRATION ONLY")
    canvas.restoreState()


def money(x):
    return f"{x:,.2f}"


def invoice_a(no, date, lines, gst_rate=0.05, pst_rate=0.07, total_override=None, subtotal_override=None):
    sub = round(sum(q * p for _, q, p in lines), 2)
    sub_printed = subtotal_override if subtotal_override is not None else sub
    gst = round(sub_printed * gst_rate, 2)
    pst = round(sub_printed * pst_rate, 2)
    total = total_override if total_override is not None else round(sub_printed + gst + pst, 2)
    path = IN / f"FVOS_{no}.pdf"
    doc = SimpleDocTemplate(str(path), pagesize=LETTER, topMargin=0.7 * inch)
    story = [
        Paragraph(f"<b>{VENDOR_A['name']}</b>", STYLES["Title"]),
        Paragraph(VENDOR_A["address"], STYLES["Normal"]),
        Spacer(1, 12),
        Paragraph("<b>INVOICE</b>", STYLES["Heading2"]),
        Paragraph(f"Invoice No: {no}", STYLES["Normal"]),
    ]
    if date:
        story.append(Paragraph(f"Invoice Date: {date.isoformat()}", STYLES["Normal"]))
    story += [Paragraph(f"Bill To: {BILL_TO}", STYLES["Normal"]), Spacer(1, 12)]
    rows = [["Description", "Qty", "Unit Price", "Amount"]]
    rows += [[d, str(q), money(p), money(q * p)] for d, q, p in lines]
    t = Table(rows, colWidths=[3.4 * inch, 0.6 * inch, 1.1 * inch, 1.1 * inch])
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                           ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                           ("ALIGN", (1, 0), (-1, -1), "RIGHT")]))
    story += [t, Spacer(1, 12)]
    for label, val in [("Subtotal", sub_printed), ("GST (5%)", gst), ("PST (7%)", pst), ("Total", total)]:
        story.append(Paragraph(f"{label}: {money(val)}", STYLES["Normal"]))
    doc.build(story, onFirstPage=stamp)


def invoice_b(no, date, lines, total_override=None):
    sub = round(sum(q * p for _, q, p in lines), 2)
    gst = round(sub * 0.05, 2)
    total = total_override if total_override is not None else round(sub + gst, 2)
    path = IN / f"PCP-{no}.pdf"
    doc = SimpleDocTemplate(str(path), pagesize=LETTER, topMargin=0.7 * inch)
    story = [
        Paragraph(f"<b>{VENDOR_B['name']}</b> - {VENDOR_B['address']}", STYLES["Heading3"]),
        Spacer(1, 6),
        Paragraph(f"Inv # {no}", STYLES["Normal"]),
        Paragraph(f"Date: {date.strftime('%d %b %Y')}", STYLES["Normal"]),
        Paragraph(f"Customer: {BILL_TO}", STYLES["Normal"]),
        Spacer(1, 12),
    ]
    rows = [["Item", "Qty", "Price", "Line Total"]]
    rows += [[d, str(q), money(p), money(q * p)] for d, q, p in lines]
    rows += [["", "", "Net", money(sub)], ["", "", "Tax GST 5%", money(gst)], ["", "", "Amount Due", money(total)]]
    t = Table(rows, colWidths=[3.2 * inch, 0.7 * inch, 1.2 * inch, 1.1 * inch])
    t.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, 0), 0.8, colors.black),
                           ("ALIGN", (1, 0), (-1, -1), "RIGHT")]))
    story.append(t)
    doc.build(story, onFirstPage=stamp)


def pick_lines(vendor, k):
    items = random.sample(vendor["items"], k)
    return [(d, random.randint(1, 12 if p > 10 else 200), p) for d, p in items]


def main():
    base = dt.date(2026, 10, 1)
    for i in range(7):
        no = f"FV-{10231 + i}"
        date = base + dt.timedelta(days=4 * i + random.randint(0, 2))
        lines = pick_lines(VENDOR_A, random.randint(2, 4))
        if i == 2:
            # total misprinted: $10.00 more than subtotal + GST + PST
            sub = round(sum(q * p for _, q, p in lines), 2)
            correct = round(sub + round(sub * 0.05, 2) + round(sub * 0.07, 2), 2)
            invoice_a(no, date, lines, total_override=round(correct + 10, 2))
        elif i == 4:
            sub = round(sum(q * p for _, q, p in lines), 2)
            invoice_a(no, date, lines, subtotal_override=round(sub - 18.5, 2))
        elif i == 5:
            invoice_a(no, None, lines)
        else:
            invoice_a(no, date, lines)
    for i in range(5):
        no = f"{58800 + 7 * i}"
        date = base + dt.timedelta(days=6 * i + random.randint(0, 3))
        invoice_b(no, date, pick_lines(VENDOR_B, random.randint(2, 4)))
    print(f"Wrote {len(list(IN.glob('*.pdf')))} PDFs to {IN}")


if __name__ == "__main__":
    main()
