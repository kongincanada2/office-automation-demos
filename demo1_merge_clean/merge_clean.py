"""Demo 1 - Merge and clean monthly sales exports from several branches.

Usage:
    python merge_clean.py                       # uses ./input and ./sources.json
    python merge_clean.py --input DIR --config FILE --output FILE

What it does
  * finds each branch's files by pattern, locates the header row automatically
    (title rows and blank rows are skipped) and maps differing column names
  * parses each branch's own date format and text amounts like "$1,234.50"
  * removes rows that were exported twice across overlapping files
  * never guesses: unparseable dates, missing amounts, missing item codes,
    amount != qty x unit price and same-file identical lines are listed on
    Needs_Review with the reason (and highlighted where they stay in the data)
  * writes Clean_Data (every row keeps Source_File + Source_Row), a Summary built
    from SUMIFS formulas, Duplicates_Removed, Needs_Review and Run_Log
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from demo_utils import (BOLD_FONT, DATE, INT, MONEY, NOTE_FONT, TITLE_FONT,  # noqa: E402
                        TOTAL_FILL, BODY_FONT, BOX, highlight_row, write_run_log,
                        write_table)

HERE = Path(__file__).resolve().parent
FIELDS = ["date", "sku", "description", "qty", "unit_price", "amount"]


# ---------------------------------------------------------------- reading
def read_raw(path: Path):
    """Yield (row_number_in_file, [cell values]) for every row, 1-based."""
    if path.suffix.lower() == ".csv":
        with path.open(encoding="utf-8-sig", newline="") as f:
            for n, row in enumerate(csv.reader(f), start=1):
                yield n, row
    else:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        for n, row in enumerate(ws.iter_rows(values_only=True), start=1):
            yield n, list(row)
        wb.close()


def find_header(rows, synonyms):
    """Return (header_row_index, {field: column_index}) for the first row that
    matches at least three known column names."""
    lookup = {s.lower(): f for f, names in synonyms.items() for s in names}
    for idx, (_, cells) in enumerate(rows):
        mapping = {}
        for c, v in enumerate(cells):
            key = str(v).strip().lower() if v is not None else ""
            if key in lookup and lookup[key] not in mapping:
                mapping[lookup[key]] = c
        if len(mapping) >= 3:
            return idx, mapping
    raise ValueError("no header row found")


def parse_date(value, fmt):
    if isinstance(value, dt.datetime):
        return value.date(), None
    if isinstance(value, dt.date):
        return value, None
    text = str(value or "").strip()
    if not text:
        return None, "Missing date"
    try:
        return dt.datetime.strptime(text, fmt).date(), None
    except ValueError:
        return None, f"Unparseable date '{text}' (expected format {fmt})"


def parse_number(value):
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = re.sub(r"(CAD|\$|,|\s)", "", str(value))
    if text == "":
        return None
    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]
    try:
        return float(text)
    except ValueError:
        return None


def is_blank(cells):
    return all(v is None or str(v).strip() == "" for v in cells)


# ---------------------------------------------------------------- main logic
def process(input_dir: Path, config: dict):
    records, review, file_log = [], [], []
    rows_read = blank_rows = 0
    for src in config["stores"]:
        files = sorted(input_dir.glob(src["pattern"]), key=lambda p: p.name)
        for path in files:
            raw = list(read_raw(path))
            h_idx, cols = find_header(raw, config["column_synonyms"])
            n_data = 0
            for line_no, cells in raw[h_idx + 1:]:
                if is_blank(cells):
                    blank_rows += 1
                    continue
                n_data += 1
                rows_read += 1
                get = lambda f: cells[cols[f]] if f in cols and cols[f] < len(cells) else None  # noqa: E731
                raw_vals = {f: get(f) for f in FIELDS}
                date, date_issue = parse_date(raw_vals["date"], src["date_format"])
                amount = parse_number(raw_vals["amount"])
                qty = parse_number(raw_vals["qty"])
                unit = parse_number(raw_vals["unit_price"])
                sku = (str(raw_vals["sku"]).strip() if raw_vals["sku"] not in (None, "") else None)
                rec = {
                    "store": src["store"], "date": date, "sku": sku,
                    "description": raw_vals["description"], "qty": qty, "amount": amount,
                    "file": path.name, "row": line_no, "notes": [], "raw": raw_vals,
                }
                blocking = []
                if date_issue:
                    blocking.append(date_issue)
                if amount is None:
                    blocking.append(f"Missing or unreadable amount '{raw_vals['amount'] or ''}'")
                if qty is None:
                    blocking.append("Missing quantity")
                if sku is None:
                    rec["notes"].append("Item code missing - check against till receipt")
                if unit is not None and qty is not None and amount is not None:
                    expected = round(qty * unit, 2)
                    if abs(expected - amount) > 0.005:
                        rec["notes"].append(f"Amount {amount:,.2f} != Qty x Unit Price {expected:,.2f}")
                if blocking:
                    rec["excluded"] = "; ".join(blocking)
                records.append(rec)
            file_log.append((src["store"], path.name, raw[h_idx][0], n_data))

    # Duplicates.
    #  * The same line in two different files = an overlapping export. Keep the copy in the
    #    file whose main month matches the line's date; list the other copy as removed.
    #  * The same line twice inside one file could be two real sales -> keep both, flag them.
    valid = [r for r in records if not r.get("excluded")]
    review.extend(r for r in records if r.get("excluded"))
    months_in_file = defaultdict(Counter)
    for r in valid:
        months_in_file[r["file"]][r["date"].strftime("%Y-%m")] += 1
    main_month = {f: c.most_common(1)[0][0] for f, c in months_in_file.items()}

    groups = defaultdict(list)
    for r in valid:
        groups[(r["store"], r["date"], r["sku"], r["description"], r["qty"], r["amount"])].append(r)
    dup_removed, clean = [], []
    for key, recs in groups.items():
        by_file = defaultdict(list)
        for r in recs:
            by_file[r["file"]].append(r)
        kept = recs
        if len(by_file) > 1:
            month = key[1].strftime("%Y-%m")
            home = [f for f in by_file if main_month[f] == month] or list(by_file)
            keep_file = home[0]
            kept = by_file[keep_file]
            for f, copies in by_file.items():
                if f != keep_file:
                    for r in copies:
                        r["dup_of"] = f"{keep_file} row {kept[0]['row']}"
                        dup_removed.append(r)
        # Identical sales on the same day are normal; identical lines on *consecutive* rows
        # usually mean the line was keyed or exported twice.
        rows_sorted = sorted(kept, key=lambda g: g["row"])
        for a, b in zip(rows_sorted, rows_sorted[1:]):
            if b["row"] - a["row"] == 1:
                for g in (a, b):
                    g["notes"].append(f"Identical line on consecutive rows {a['row']} and {b['row']} - "
                                      "possible double entry; confirm before relying on it")
        clean.extend(kept)
    review.extend(r for r in clean if r["notes"])
    dup_removed.sort(key=lambda r: (r["store"], r["file"], r["row"]))
    clean.sort(key=lambda r: (r["store"], r["date"], r["file"], r["row"]))
    return clean, dup_removed, review, file_log, rows_read, blank_rows


# ---------------------------------------------------------------- output
def build_workbook(clean, dup_removed, review, file_log, rows_read, blank_rows, out_path, cfg_path):
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_data = wb.create_sheet("Clean_Data")
    ws_rev = wb.create_sheet("Needs_Review")
    ws_dup = wb.create_sheet("Duplicates_Removed")
    ws_log = wb.create_sheet("Run_Log")

    # Clean_Data
    headers = ["Store", "Date", "Month", "SKU", "Description", "Qty", "Amount (CAD)",
               "Source_File", "Source_Row", "Review_Note"]
    rows = [[r["store"], r["date"], r["date"].strftime("%Y-%m"), r["sku"], r["description"],
             r["qty"], r["amount"], r["file"], r["row"], "; ".join(r["notes"]) or None] for r in clean]
    last = write_table(ws_data, headers, rows, formats={"Date": DATE, "Qty": INT, "Amount (CAD)": MONEY},
                       widths={"Review_Note": 60, "Description": 26})
    for i, r in enumerate(clean, start=2):
        if r["notes"]:
            highlight_row(ws_data, i, len(headers))

    # Needs_Review
    rheaders = ["Store", "Source_File", "Source_Row", "Issue", "In totals?", "Raw date", "Raw item code",
                "Raw qty", "Raw amount"]
    rrows = []
    for r in sorted(review, key=lambda x: (x["store"], x["file"], x["row"])):
        issue = r.get("excluded") or "; ".join(r["notes"])
        rrows.append([r["store"], r["file"], r["row"], issue,
                      "No - excluded" if r.get("excluded") else "Yes - highlighted in Clean_Data",
                      (r["raw"]["date"].date().isoformat() if isinstance(r["raw"]["date"], dt.datetime)
                       else str(r["raw"]["date"]) if r["raw"]["date"] is not None else None),
                      r["raw"]["sku"], r["raw"]["qty"], r["raw"]["amount"]])
    write_table(ws_rev, rheaders, rrows, widths={"Issue": 70, "In totals?": 30})

    # Duplicates_Removed
    dheaders = ["Store", "Date", "SKU", "Qty", "Amount (CAD)", "Source_File", "Source_Row", "Already in"]
    drows = [[r["store"], r["date"], r["sku"], r["qty"], r["amount"], r["file"], r["row"], r["dup_of"]]
             for r in dup_removed]
    write_table(ws_dup, dheaders, drows, formats={"Date": DATE, "Qty": INT, "Amount (CAD)": MONEY})

    # Summary (formulas over Clean_Data)
    stores = sorted({r["store"] for r in clean})
    months = sorted({r["date"].strftime("%Y-%m") for r in clean})
    ws_sum["A1"] = "Sales by branch and month (CAD)"
    ws_sum["A1"].font = TITLE_FONT
    ws_sum["A2"] = ("Every figure is a SUMIFS over Clean_Data - click a cell to see the formula. "
                    "Rows on Needs_Review marked 'No - excluded' are not in these totals.")
    ws_sum["A2"].font = NOTE_FONT
    hr = 4
    ws_sum.cell(row=hr, column=1, value="Branch")
    for j, m in enumerate(months, start=2):
        ws_sum.cell(row=hr, column=j, value=m)
    ws_sum.cell(row=hr, column=len(months) + 2, value="Total")
    for c in range(1, len(months) + 3):
        cell = ws_sum.cell(row=hr, column=c)
        cell.font = BOLD_FONT
        cell.fill = TOTAL_FILL
        cell.border = BOX
    data_rng = f"Clean_Data!$G$2:$G${last}"
    store_rng = f"Clean_Data!$A$2:$A${last}"
    month_rng = f"Clean_Data!$C$2:$C${last}"
    for i, s in enumerate(stores, start=hr + 1):
        ws_sum.cell(row=i, column=1, value=s).font = BODY_FONT
        for j in range(2, len(months) + 2):
            col = openpyxl.utils.get_column_letter(j)
            cell = ws_sum.cell(row=i, column=j,
                               value=f"=SUMIFS({data_rng},{store_rng},$A{i},{month_rng},{col}${hr})")
            cell.number_format = MONEY
            cell.font = BODY_FONT
        first_c = "B"
        last_c = openpyxl.utils.get_column_letter(len(months) + 1)
        tot = ws_sum.cell(row=i, column=len(months) + 2, value=f"=SUM({first_c}{i}:{last_c}{i})")
        tot.number_format = MONEY
        tot.font = BOLD_FONT
        for c in range(1, len(months) + 3):
            ws_sum.cell(row=i, column=c).border = BOX
    tr = hr + len(stores) + 1
    ws_sum.cell(row=tr, column=1, value="All branches").font = BOLD_FONT
    for j in range(2, len(months) + 3):
        col = openpyxl.utils.get_column_letter(j)
        cell = ws_sum.cell(row=tr, column=j, value=f"=SUM({col}{hr + 1}:{col}{tr - 1})")
        cell.number_format = MONEY
        cell.font = BOLD_FONT
    for c in range(1, len(months) + 3):
        ws_sum.cell(row=tr, column=c).fill = TOTAL_FILL
        ws_sum.cell(row=tr, column=c).border = BOX

    # control checks
    cr = tr + 2
    grand = f"{openpyxl.utils.get_column_letter(len(months) + 2)}{tr}"
    checks = [
        ("Control checks", None, None),
        ("Grand total above", f"={grand}", MONEY),
        ("Sum of Clean_Data amount column", f"=SUM({data_rng})", MONEY),
        ("Difference (should be 0)", f"=B{cr + 1}-B{cr + 2}", MONEY),
        ("Rows in Clean_Data", f"=COUNTA(Clean_Data!$A$2:$A${last})", INT),
        ("Rows flagged but included", f"=COUNTIF(Needs_Review!$E:$E,\"Yes*\")", INT),
        ("Rows excluded (need fixing)", f"=COUNTIF(Needs_Review!$E:$E,\"No*\")", INT),
        ("Duplicate rows removed", f"=MAX(0,COUNTA(Duplicates_Removed!$A:$A)-1)", INT),
        ("Data rows read (Run_Log)", "=Run_Log!$B$6", INT),
        ("Rows accounted for - should equal rows read",
         f"=B{cr + 4}+B{cr + 6}+B{cr + 7}", INT),
    ]
    for k, (label, formula, fmt) in enumerate(checks):
        row = cr + k
        ws_sum.cell(row=row, column=1, value=label).font = BOLD_FONT if k == 0 else BODY_FONT
        if formula:
            cell = ws_sum.cell(row=row, column=2, value=formula)
            cell.number_format = fmt
            cell.font = BODY_FONT
    ws_sum.column_dimensions["A"].width = 44
    for j in range(2, len(months) + 3):
        ws_sum.column_dimensions[openpyxl.utils.get_column_letter(j)].width = 15

    # Run_Log
    total_amount = round(sum(r["amount"] for r in clean), 2)
    entries = [
        ("Script", "merge_clean.py"),
        ("Status", "Completed"),
        ("Data rows read", rows_read),          # row 6 - used by the Summary control check
        ("Run at", dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
        ("Blank spacer rows skipped", blank_rows),
        ("Rows written to Clean_Data", len(clean)),
        ("Total amount in Clean_Data (script)", total_amount),
        ("Config file", cfg_path.name),
        ("Files processed", ""),
    ]
    r = write_run_log(ws_log, entries)
    # keep "Data rows read" fixed at B6 for the Summary check formula
    assert ws_log["A6"].value == "Data rows read", ws_log["A6"].value
    for store, name, header_row, n in file_log:
        r += 1
        ws_log.cell(row=r, column=1, value=f"  {store}").font = BODY_FONT
        ws_log.cell(row=r, column=2, value=f"{name}  -  {n} data rows (header found on row {header_row})"
                    ).font = BODY_FONT
    for row in ws_log.iter_rows(min_row=4, max_row=r):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return total_amount


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--input", type=Path, default=HERE / "input")
    ap.add_argument("--config", type=Path, default=HERE / "sources.json")
    ap.add_argument("--output", type=Path, default=HERE / "output" / "consolidated_sales.xlsx")
    args = ap.parse_args()
    config = json.loads(args.config.read_text(encoding="utf-8"))
    clean, dups, review, file_log, rows_read, blank = process(args.input, config)
    total = build_workbook(clean, dups, review, file_log, rows_read, blank, args.output, args.config)
    excluded = sum(1 for r in review if r.get("excluded"))
    print(f"Read {rows_read} data rows from {len(file_log)} files")
    print(f"  clean rows: {len(clean)}  duplicates removed: {len(dups)}  excluded for review: {excluded}  "
          f"flagged but kept: {len(review) - excluded}")
    print(f"  total amount: {total:,.2f}")
    print(f"Saved {args.output}")


if __name__ == "__main__":
    main()
