"""Generate FICTIONAL wholesale invoices and a bank deposit export for a made-up
business. All customer names, numbers and amounts are invented.

Planted situations the reconciliation should handle:
  * normal payments quoting the invoice number
  * one deposit paying two invoices at once
  * a partial payment and an overpayment
  * a payment with no invoice number (customer name + exact amount only)
  * a payment with no invoice number where two open invoices have the same amount
  * a deposit nobody can identify
  * invoices never paid, spread across the aging buckets
"""
import csv
import datetime as dt
import random
from pathlib import Path

random.seed(31102026)
HERE = Path(__file__).parent
IN = HERE / "input"
IN.mkdir(exist_ok=True)

CUSTOMERS = {
    "Harbourview Cafe": "HARBOURVIEW CAFE",
    "Northbank Florist": "NORTHBANK FLORIST",
    "Granite Street Gifts": "GRANITE ST GIFTS",
    "Lonsdale Hill Bakery": "LONSDALE HILL BAKERY",
    "Willowmere Dental": "WILLOWMERE DENTAL",
    "Seabright Yoga Studio": "SEABRIGHT YOGA",
}


def main():
    invoices = []
    no = 401
    day = dt.date(2026, 6, 15)
    while day <= dt.date(2026, 10, 30):
        for _ in range(random.choice([0, 1, 1, 2])):
            cust = random.choice(list(CUSTOMERS))
            amount = round(random.choice([180, 240, 315, 460, 520, 685, 790, 1240]) * random.uniform(0.9, 1.1), 2)
            invoices.append({"no": f"INV-2026-{no:04d}", "customer": cust, "date": day,
                             "due": day + dt.timedelta(days=30), "amount": amount})
            no += 1
        day += dt.timedelta(days=3)

    # make two open invoices of the same customer share an amount (for the ambiguity case)
    same = [i for i in invoices if i["customer"] == "Granite Street Gifts"][-2:]
    same[1]["amount"] = same[0]["amount"]

    deposits = []
    unpaid = set()
    by_no = {i["no"]: i for i in invoices}
    special = {
        "partial": invoices[8]["no"],
        "over": invoices[12]["no"],
        "pair": (invoices[15]["no"], invoices[17]["no"]),
        "no_ref": invoices[20]["no"],
        "ambiguous": tuple(i["no"] for i in same),
    }
    report_date = dt.date(2026, 10, 31)
    for inv in invoices:
        if inv["no"] in special["pair"] or inv["no"] in special["ambiguous"]:
            continue
        # unpaid if recent, plus a few old ones left unpaid on purpose
        if inv["date"] > dt.date(2026, 10, 10) or inv["no"] in (invoices[1]["no"], invoices[6]["no"],
                                                                  invoices[25]["no"], invoices[30]["no"]):
            unpaid.add(inv["no"])
            continue
        pay_day = min(inv["due"] + dt.timedelta(days=random.randint(-20, 12)), report_date)
        if pay_day <= inv["date"]:
            pay_day = inv["date"] + dt.timedelta(days=3)
        pay_day = max(pay_day, dt.date(2026, 7, 2))   # bank export starts in July
        amount = inv["amount"]
        desc = f"E-TRANSFER {CUSTOMERS[inv['customer']]} {inv['no']}"
        if inv["no"] == special["partial"]:
            amount = round(inv["amount"] / 2, 2)
        elif inv["no"] == special["over"]:
            amount = round(inv["amount"] + 50, 2)
        elif inv["no"] == special["no_ref"]:
            desc = f"E-TRANSFER {CUSTOMERS[inv['customer']]}"
        deposits.append({"date": pay_day, "desc": desc, "amount": amount})

    a, b = (by_no[n] for n in special["pair"])
    deposits.append({"date": max(a["due"], b["due"]) - dt.timedelta(days=5),
                     "desc": f"CHQ DEP {CUSTOMERS[a['customer']]} {a['no']} {b['no']}"
                     if a["customer"] == b["customer"] else f"WIRE IN {a['no']} {b['no']}",
                     "amount": round(a["amount"] + b["amount"], 2)})
    g = by_no[special["ambiguous"][0]]
    deposits.append({"date": dt.date(2026, 10, 29), "desc": f"E-TRANSFER {CUSTOMERS[g['customer']]}",
                     "amount": g["amount"]})
    deposits.append({"date": dt.date(2026, 10, 22), "desc": "BRANCH DEPOSIT 4821", "amount": 375.00})
    deposits.sort(key=lambda d: d["date"])

    with (IN / "invoices_register.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Invoice No", "Customer", "Invoice Date", "Due Date", "Amount (CAD)"])
        for i in invoices:
            w.writerow([i["no"], i["customer"], i["date"].isoformat(), i["due"].isoformat(), f"{i['amount']:.2f}"])
    with (IN / "bank_deposits_jul-oct2026.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Posting Date", "Description", "Credit"])
        for d in deposits:
            w.writerow([d["date"].strftime("%m/%d/%Y"), d["desc"], f"{d['amount']:.2f}"])
    print(f"{len(invoices)} invoices, {len(deposits)} deposits written to {IN}")


if __name__ == "__main__":
    main()
