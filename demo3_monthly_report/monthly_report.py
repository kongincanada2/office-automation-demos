"""Demo 3 - Match bank deposits to invoices and build a month-end receivables report.

Usage:
    python monthly_report.py --as-of 2026-10-31
    python monthly_report.py --invoices FILE --bank FILE --as-of YYYY-MM-DD --output FILE

Matching rules, in order (nothing is applied on a guess):
  1. Deposit quotes invoice number(s) and the amount equals what is open on them
       -> applied automatically
  2. Quotes one invoice but pays less            -> applied as a part payment, flagged
     Quotes invoice(s) but pays more              -> open balance applied, excess flagged
     Quotes several invoices, amount doesn't fit  -> not applied, flagged
     Quotes an invoice number that doesn't exist  -> not applied, flagged
  3. No invoice number, but the customer is recognised and exactly one of their
     open invoices has that amount               -> SUGGESTED only, flagged, not applied
     ...two or more open invoices have that amount -> not applied, flagged as ambiguous
  4. Anything else                                -> unmatched deposit, flagged

The workbook keeps the arithmetic live: invoice balances, days overdue, aging
buckets and the report page are Excel formulas over the detail sheets, and the
report date is a single input cell you can change.
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from demo_utils import (BODY_FONT, BOLD_FONT, BOX, DATE, INT, MONEY, NOTE_FONT,  # noqa: E402
                        TITLE_FONT, TOTAL_FILL, highlight_row, write_run_log, write_table)

HERE = Path(__file__).resolve().parent
INV_RE = re.compile(r"INV-?\s?2026-?(\d{4})")
EPS = 0.005


def load_invoices(path):
    out = []
    with path.open(encoding="utf-8-sig", newline="") as f:
        for n, row in enumerate(csv.DictReader(f), start=2):
            out.append({"no": row["Invoice No"].strip(), "customer": row["Customer"].strip(),
                        "date": dt.date.fromisoformat(row["Invoice Date"]),
                        "due": dt.date.fromisoformat(row["Due Date"]),
                        "amount": float(row["Amount (CAD)"]), "row": n, "file": path.name})
    return out


def load_deposits(path):
    out = []
    with path.open(encoding="utf-8-sig", newline="") as f:
        for n, row in enumerate(csv.DictReader(f), start=2):
            out.append({"date": dt.datetime.strptime(row["Posting Date"], "%m/%d/%Y").date(),
                        "desc": row["Description"].strip(), "amount": float(row["Credit"]),
                        "row": n, "file": path.name, "ref": f"DEP-{n:04d}"})
    return out


def reconcile(invoices, deposits, aliases):
    open_bal = {i["no"]: i["amount"] for i in invoices}
    by_no = {i["no"]: i for i in invoices}
    applications, review = [], []

    def customer_of(desc):
        up = desc.upper()
        for cust, names in aliases.items():
            if cust.startswith("_"):
                continue
            if any(n in up for n in names):
                return cust
        return None

    for d in sorted(deposits, key=lambda x: (x["date"], x["row"])):
        refs = [f"INV-2026-{m}" for m in INV_RE.findall(d["desc"].upper())]
        d["status"] = None
        if refs:
            unknown = [r for r in refs if r not in by_no]
            if unknown:
                d["status"] = "Review"
                review.append(("Unknown invoice no.", d, ", ".join(unknown),
                               f"Deposit quotes {', '.join(unknown)} which is not in the invoice register"))
                continue
            owed = round(sum(open_bal[r] for r in refs), 2)
            if abs(d["amount"] - owed) < EPS:
                for r in refs:
                    if open_bal[r] > EPS:
                        applications.append((d, r, round(open_bal[r], 2), "Invoice no. + exact amount", None))
                        open_bal[r] = 0.0
                d["status"] = "Applied"
            elif len(refs) == 1 and d["amount"] < owed:
                r = refs[0]
                applications.append((d, r, d["amount"], "Invoice no. - part payment",
                                     f"Part payment; {owed - d['amount']:,.2f} still open"))
                open_bal[r] = round(open_bal[r] - d["amount"], 2)
                d["status"] = "Applied - check"
                review.append(("Part payment", d, r, f"Paid {d['amount']:,.2f} against {owed:,.2f} open - "
                               "confirm with customer whether the rest is coming"))
            elif d["amount"] > owed:
                for r in refs:
                    if open_bal[r] > EPS:
                        applications.append((d, r, round(open_bal[r], 2), "Invoice no. - overpaid", None))
                        open_bal[r] = 0.0
                d["status"] = "Applied - check"
                review.append(("Overpayment", d, ", ".join(refs),
                               f"Paid {d['amount'] - owed:,.2f} more than was open - refund, credit note "
                               "or another invoice? Excess NOT applied"))
            else:
                d["status"] = "Review"
                review.append(("Amount does not fit", d, ", ".join(refs),
                               f"Quotes {len(refs)} invoices with {owed:,.2f} open but paid {d['amount']:,.2f} - "
                               "not applied; ask how to split"))
            continue

        cust = customer_of(d["desc"])
        if cust:
            cands = [i["no"] for i in invoices
                     if i["customer"] == cust and abs(open_bal[i["no"]] - d["amount"]) < EPS]
            if len(cands) == 1:
                d["status"] = "Review"
                review.append(("Suggested match", d, cands[0],
                               f"No invoice no. on deposit; {cust} has exactly one open invoice of this amount. "
                               "NOT applied until confirmed"))
                continue
            if len(cands) > 1:
                d["status"] = "Review"
                review.append(("Ambiguous", d, ", ".join(cands),
                               f"No invoice no.; {cust} has {len(cands)} open invoices of this amount - "
                               "not applied; ask the customer which one"))
                continue
        d["status"] = "Review"
        review.append(("Unidentified deposit", d, None,
                       "No invoice no. and no recognised customer - check the deposit slip"))
    return applications, review


def build_workbook(invoices, deposits, applications, review, as_of, out_path, files):
    wb = openpyxl.Workbook()
    ws_rep = wb.active
    ws_rep.title = "Report"
    ws_cust = wb.create_sheet("Customer_Balances")
    ws_inv = wb.create_sheet("Invoices")
    ws_app = wb.create_sheet("Applications")
    ws_dep = wb.create_sheet("Deposits")
    ws_rev = wb.create_sheet("Needs_Review")
    ws_log = wb.create_sheet("Run_Log")

    # Applications
    aheaders = ["Deposit Ref", "Deposit Date", "Invoice No", "Amount Applied", "Rule", "Note",
                "Bank file", "Bank row"]
    arows = [[d["ref"], d["date"], inv_no, amt, rule, note, d["file"], d["row"]]
             for d, inv_no, amt, rule, note in applications]
    a_last = max(write_table(ws_app, aheaders, arows, formats={"Deposit Date": DATE, "Amount Applied": MONEY},
                             widths={"Note": 40}), 2)

    # Invoices
    iheaders = ["Invoice No", "Customer", "Invoice Date", "Due Date", "Amount", "Applied", "Outstanding",
                "Days Overdue", "Aging Bucket", "Source_File", "Source_Row"]
    irows = [[i["no"], i["customer"], i["date"], i["due"], i["amount"], None, None, None, None,
              i["file"], i["row"]] for i in invoices]
    i_last = write_table(ws_inv, iheaders, irows,
                         formats={"Invoice Date": DATE, "Due Date": DATE, "Amount": MONEY},
                         widths={"Customer": 24})
    for r in range(2, i_last + 1):
        ws_inv[f"F{r}"] = f"=SUMIFS(Applications!$D$2:$D${a_last},Applications!$C$2:$C${a_last},A{r})"
        ws_inv[f"G{r}"] = f"=ROUND(E{r}-F{r},2)"
        ws_inv[f"H{r}"] = f"=IF(G{r}<=0,0,MAX(0,Report!$B$3-D{r}))"
        ws_inv[f"I{r}"] = (f'=IF(G{r}<=0,"Paid",IF(H{r}=0,"Current",IF(H{r}<=30,"1-30 days",'
                           f'IF(H{r}<=60,"31-60 days",IF(H{r}<=90,"61-90 days","Over 90 days")))))')
        for c, fmt in zip("FGHI", [MONEY, MONEY, INT, None]):
            ws_inv[f"{c}{r}"].font = BODY_FONT
            if fmt:
                ws_inv[f"{c}{r}"].number_format = fmt

    # Deposits
    dheaders = ["Deposit Ref", "Posting Date", "Description", "Amount", "Applied", "Unapplied", "Status",
                "Bank file", "Bank row"]
    drows = [[d["ref"], d["date"], d["desc"], d["amount"], None, None, d["status"], d["file"], d["row"]]
             for d in sorted(deposits, key=lambda x: (x["date"], x["row"]))]
    d_last = write_table(ws_dep, dheaders, drows, formats={"Posting Date": DATE, "Amount": MONEY},
                         widths={"Description": 48})
    for r in range(2, d_last + 1):
        ws_dep[f"E{r}"] = f"=SUMIFS(Applications!$D$2:$D${a_last},Applications!$A$2:$A${a_last},A{r})"
        ws_dep[f"F{r}"] = f"=ROUND(D{r}-E{r},2)"
        for c in "EF":
            ws_dep[f"{c}{r}"].number_format = MONEY
            ws_dep[f"{c}{r}"].font = BODY_FONT
        if ws_dep[f"G{r}"].value != "Applied":
            highlight_row(ws_dep, r, len(dheaders))

    # Needs_Review
    rheaders = ["Issue", "Deposit Ref", "Posting Date", "Description", "Amount", "Invoice(s)", "What to do",
                "Bank row"]
    rrows = [[kind, d["ref"], d["date"], d["desc"], d["amount"], inv, why, d["row"]]
             for kind, d, inv, why in review]
    write_table(ws_rev, rheaders, rrows, formats={"Posting Date": DATE, "Amount": MONEY},
                widths={"What to do": 70, "Description": 44})

    # Customer_Balances
    custs = sorted({i["customer"] for i in invoices})
    cheaders = ["Customer", "Invoiced", "Applied", "Outstanding", "Overdue", "Oldest overdue (days)"]
    write_table(ws_cust, cheaders, [[c, None, None, None, None, None] for c in custs], widths={"Customer": 26})
    ir = lambda col: f"Invoices!${col}$2:${col}${i_last}"  # noqa: E731
    for k, c in enumerate(custs, start=2):
        ws_cust[f"B{k}"] = f"=SUMIFS({ir('E')},{ir('B')},A{k})"
        ws_cust[f"C{k}"] = f"=SUMIFS({ir('F')},{ir('B')},A{k})"
        ws_cust[f"D{k}"] = f"=SUMIFS({ir('G')},{ir('B')},A{k})"
        ws_cust[f"E{k}"] = f"=SUMIFS({ir('G')},{ir('B')},A{k},{ir('H')},\">0\")"
        ws_cust[f"F{k}"] = f"=_xlfn.MAXIFS({ir('H')},{ir('B')},A{k})"
        for col, fmt in zip("BCDEF", [MONEY] * 4 + [INT]):
            ws_cust[f"{col}{k}"].number_format = fmt
            ws_cust[f"{col}{k}"].font = BODY_FONT
    ct = len(custs) + 2
    ws_cust[f"A{ct}"] = "Total"
    ws_cust[f"A{ct}"].font = BOLD_FONT
    for col in "BCDE":
        ws_cust[f"{col}{ct}"] = f"=SUM({col}2:{col}{ct - 1})"
        ws_cust[f"{col}{ct}"].number_format = MONEY
        ws_cust[f"{col}{ct}"].font = BOLD_FONT
    for col in "ABCDEF":
        ws_cust[f"{col}{ct}"].fill = TOTAL_FILL

    # Report
    ws_rep["A1"] = "Receivables report"
    ws_rep["A1"].font = TITLE_FONT
    ws_rep["A2"] = ("All figures are formulas over the detail sheets. Change the report date in B3 and "
                    "everything recalculates.")
    ws_rep["A2"].font = NOTE_FONT
    ws_rep["A3"] = "Report date (input)"
    ws_rep["A3"].font = BOLD_FONT
    ws_rep["B3"] = as_of
    ws_rep["B3"].number_format = DATE
    ws_rep["B3"].font = Font(name="Arial", size=10, color="0000FF", bold=True)
    ws_rep["B3"].fill = PatternFill("solid", fgColor="FFFF00")
    ws_rep["B3"].comment = Comment("Input: the date the aging is measured from.", "script")
    month_start = as_of.replace(day=1)
    ws_rep["A4"] = "Month starts"
    ws_rep["B4"] = "=DATE(YEAR(B3),MONTH(B3),1)"
    ws_rep["B4"].number_format = DATE

    def row(r, label, formula, fmt=MONEY, bold=False):
        ws_rep[f"A{r}"] = label
        ws_rep[f"A{r}"].font = BOLD_FONT if bold else BODY_FONT
        ws_rep[f"B{r}"] = formula
        ws_rep[f"B{r}"].number_format = fmt
        ws_rep[f"B{r}"].font = BOLD_FONT if bold else BODY_FONT
        ws_rep[f"A{r}"].border = BOX
        ws_rep[f"B{r}"].border = BOX

    dr = lambda col: f"Deposits!${col}$2:${col}${d_last}"  # noqa: E731
    ws_rep["A6"] = "This month"
    ws_rep["A6"].font = BOLD_FONT
    row(7, "Invoiced this month", f"=SUMIFS({ir('E')},{ir('C')},\">=\"&B4,{ir('C')},\"<=\"&B3)")
    row(8, "Deposits received this month", f"=SUMIFS({dr('D')},{dr('B')},\">=\"&B4,{dr('B')},\"<=\"&B3)")
    row(9, "...of which matched to invoices", f"=SUMIFS({dr('E')},{dr('B')},\">=\"&B4,{dr('B')},\"<=\"&B3)")
    row(10, "...of which waiting for review", "=B8-B9")

    ws_rep["A12"] = "Outstanding at report date, by age past due date"
    ws_rep["A12"].font = BOLD_FONT
    buckets = ["Current", "1-30 days", "31-60 days", "61-90 days", "Over 90 days"]
    for k, b in enumerate(buckets, start=13):
        row(k, b, f"=SUMIFS({ir('G')},{ir('I')},A{k})")
    row(18, "Total outstanding", "=SUM(B13:B17)", bold=True)
    for c in "AB":
        ws_rep[f"{c}18"].fill = TOTAL_FILL

    ws_rep["A20"] = "Control checks"
    ws_rep["A20"].font = BOLD_FONT
    row(21, "Total invoiced - applied - outstanding (should be 0)",
        f"=ROUND(SUM({ir('E')})-SUM({ir('F')})-B18,2)")
    row(22, "Deposits total - applied - unapplied (should be 0)",
        f"=ROUND(SUM({dr('D')})-SUM({dr('E')})-SUM({dr('F')}),2)")
    row(23, "Items on Needs_Review", "=MAX(0,COUNTA(Needs_Review!$A:$A)-1)", fmt=INT)
    row(24, "Unapplied deposit money (all months)", f"=SUM({dr('F')})")
    ws_rep.column_dimensions["A"].width = 52
    ws_rep.column_dimensions["B"].width = 16

    chart = BarChart()
    chart.type = "bar"
    chart.style = 10
    chart.title = "Outstanding by age"
    chart.y_axis.title = "CAD"
    chart.add_data(Reference(ws_rep, min_col=2, min_row=13, max_row=17), titles_from_data=False)
    chart.set_categories(Reference(ws_rep, min_col=1, min_row=13, max_row=17))
    chart.legend = None
    chart.roundedCorners = False
    chart.title.overlay = False
    chart.y_axis.title.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.height, chart.width = 7.5, 15
    ws_rep.add_chart(chart, "D6")

    write_run_log(ws_log, [
        ("Script", "monthly_report.py"),
        ("Status", "Completed"),
        ("Deposits read", len(deposits)),
        ("Run at", dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Invoices read", len(invoices)),
        ("Payment applications made", len(applications)),
        ("Items sent to review", len(review)),
        ("Input files", ", ".join(files)),
        ("Report month", month_start.strftime("%B %Y")),
    ])
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--invoices", type=Path, default=HERE / "input" / "invoices_register.csv")
    ap.add_argument("--bank", type=Path, default=HERE / "input" / "bank_deposits_jul-oct2026.csv")
    ap.add_argument("--aliases", type=Path, default=HERE / "customer_aliases.json")
    ap.add_argument("--as-of", type=dt.date.fromisoformat, default=dt.date(2026, 10, 31))
    ap.add_argument("--output", type=Path, default=None)
    args = ap.parse_args()
    out = args.output or HERE / "output" / f"receivables_report_{args.as_of:%Y-%m}.xlsx"
    invoices = load_invoices(args.invoices)
    deposits = load_deposits(args.bank)
    aliases = json.loads(args.aliases.read_text(encoding="utf-8"))
    applications, review = reconcile(invoices, deposits, aliases)
    build_workbook(invoices, deposits, applications, review, args.as_of, out,
                   [args.invoices.name, args.bank.name])
    kinds = defaultdict(int)
    for k, *_ in review:
        kinds[k] += 1
    print(f"{len(invoices)} invoices, {len(deposits)} deposits -> {len(applications)} applications")
    print("Needs review: " + ", ".join(f"{k} x{v}" for k, v in kinds.items()))
    print(f"Saved {out}")


if __name__ == "__main__":
    main()
