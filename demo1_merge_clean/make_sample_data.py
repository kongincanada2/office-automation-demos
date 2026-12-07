"""Generate FICTIONAL messy monthly sales exports for three branches of a made-up
retailer ("Cedar Lane Home Goods"). Nothing here is real client data.

Each branch exports differently, on purpose:
  Riverside - .xlsx, English headers, real Excel dates, has a Unit Price column
  Eastside  - .csv, two preamble lines, DD/MM/YYYY dates, "$1,234.50" text amounts,
              and each month's export overlaps the previous month by a few rows
  Hillcrest - .xlsx, Chinese headers under a title row, "Jul 3, 2026" text dates,
              blank spacer rows, a few rows with no item code
"""
import calendar
import csv
import datetime as dt
import random
from pathlib import Path

import openpyxl

random.seed(20261123)
HERE = Path(__file__).parent
IN = HERE / "input"
IN.mkdir(exist_ok=True)

PRODUCTS = [
    ("CL-1001", "Ceramic mug, set of 2", 18.50),
    ("CL-1002", "Linen tea towel", 9.95),
    ("CL-1003", "Bamboo cutting board", 32.00),
    ("CL-1004", "Glass storage jar 1L", 12.75),
    ("CL-1005", "Cast-iron trivet", 21.00),
    ("CL-1006", "Wool throw blanket", 89.00),
    ("CL-1007", "Scented candle, cedar", 24.50),
    ("CL-1008", "Stoneware bowl", 16.00),
    ("CL-1009", "Cotton napkins, set of 4", 19.95),
    ("CL-1010", "Oak serving tray", 58.00),
    ("CL-1011", "Enamel kettle", 64.00),
    ("CL-1012", "Hand soap refill 500ml", 11.25),
]
MONTHS = [(2026, 7), (2026, 8), (2026, 9), (2026, 10)]
MONTH_NAMES = {7: "jul", 8: "aug", 9: "sep", 10: "oct"}
MONTH_FULL = {7: "July", 8: "August", 9: "September", 10: "October"}


def sales(year, month, n):
    last = calendar.monthrange(year, month)[1]
    rows, used = [], set()
    while len(rows) < n:
        sku, desc, price = random.choice(PRODUCTS)
        qty = random.choices([1, 2, 3, 4, 6], weights=[50, 25, 12, 8, 5])[0]
        day = random.randint(1, last)
        if (day, sku, qty) in used:        # keep accidental look-alike lines out of the demo
            continue
        used.add((day, sku, qty))
        rows.append({"date": dt.date(year, month, day), "sku": sku, "desc": desc,
                     "qty": qty, "price": price, "amount": round(qty * price, 2)})
    rows.sort(key=lambda r: r["date"])
    return rows


def riverside(year, month, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    ws.append(["Date", "SKU", "Description", "Qty", "Unit Price", "Amount"])
    for i, r in enumerate(rows):
        amount = r["amount"]
        qty = r["qty"]
        if month == 8 and i == 5:
            amount = round(amount + 10, 2)          # keying error: amount != qty x price
        if month == 9 and i == 12:
            qty, amount = -1, -r["price"]           # a refund
        ws.append([dt.datetime.combine(r["date"], dt.time()), r["sku"], r["desc"],
                   qty, r["price"], amount])
    wb.save(IN / f"Riverside_{year}-{month:02d}.xlsx")


def eastside(year, month, rows, overlap):
    path = IN / f"eastside_export_{MONTH_NAMES[month]}{year}.csv"
    with path.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Eastside Branch - POS export"])
        w.writerow([f"Generated {year}-{month:02d}-28 23:59"])
        w.writerow(["Txn Date", "Item Code", "Item", "Quantity", "Total (CAD)"])
        out = overlap + rows
        for i, r in enumerate(out):
            total = f"${r['amount']:,.2f}"
            if month == 10 and i == 20:
                total = ""                          # missing amount
            w.writerow([r["date"].strftime("%d/%m/%Y"), r["sku"], r["desc"], r["qty"], total])
            if month == 9 and i == 8:               # identical line twice in the same file
                w.writerow([r["date"].strftime("%d/%m/%Y"), r["sku"], r["desc"], r["qty"], total])


def hillcrest(year, month, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "銷售"
    ws.append([f"Hillcrest 分店 銷售紀錄 {year}年{month}月"])
    ws.append([])
    ws.append(["日期", "貨品編號", "貨品名稱", "數量", "金額"])
    for i, r in enumerate(rows):
        date_txt = r["date"].strftime("%b %d, %Y").replace(" 0", " ")
        sku = r["sku"]
        if month == 7 and i in (3, 17):
            sku = None                              # item code left blank
        if month == 9 and i == 9:
            date_txt = "Sep 31, 2026"               # impossible date
        ws.append([date_txt, sku, r["desc"], r["qty"], r["amount"]])
        if i % 15 == 14:
            ws.append([])                           # spacer row
    wb.save(IN / f"Hill Sales {MONTH_FULL[month]} {year}.xlsx")


def main():
    prev_eastside = []
    for year, month in MONTHS:
        riverside(year, month, sales(year, month, random.randint(45, 60)))
        b_rows = sales(year, month, random.randint(40, 55))
        eastside(year, month, b_rows, overlap=prev_eastside[-4:] if prev_eastside else [])
        prev_eastside = b_rows
        hillcrest(year, month, sales(year, month, random.randint(35, 50)))
    print(f"Wrote {len(list(IN.iterdir()))} files to {IN}")


if __name__ == "__main__":
    main()
