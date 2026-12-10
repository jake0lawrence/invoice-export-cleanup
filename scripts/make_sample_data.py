"""Generate three messy monthly invoice exports for the demo.

Every name and number here is invented. The mess is deliberate and matches
what real small-business exports look like:

- the column names change between months, and one month reorders them
- three date formats, and one date that cannot be read
- amounts with $ signs, thousands commas, and credits in parentheses
- customer names with stray spaces
- status spelled four ways, plus one value nobody recognizes
- invoices re-exported in a later month with an updated status
- blank lines, a "Total" footer row, a byte-order mark on one file
- a row with no invoice number and a row with no amount

Deterministic: the same seed always writes the same files.
Run: python3 scripts/make_sample_data.py
"""

import csv
import io
import random
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "raw"

CUSTOMERS = [
    "Maple Street Bakery",
    "Riverbend Dental LLC",
    "Oak Hollow HOA",
    "Lakeside Auto Body",
    "Cedar Park Library Friends",
    "Bluebird Daycare",
    "Summit Fitness Studio",
    "Harbor View Apartments",
    "Greenleaf Florist",
    "Northgate Pharmacy",
]

# Each month has its own column names (and November its own order).
LAYOUTS = {
    "2026-09": ["Invoice #", "Date", "Customer", "Amount", "Status"],
    "2026-10": ["invoice_no", "inv_date", "cust", "amt", "Pay Status"],
    "2026-11": ["Customer Name", "Invoice Number", "Invoice Date", "Status", "Total Due"],
}


def fmt_date(d, rng):
    style = rng.choice(["iso", "us", "dmy"])
    if style == "iso":
        return d.isoformat()
    if style == "us":
        return f"{d.month}/{d.day}/{d.year}"
    return f"{d.day}-{d.strftime('%b')}-{d.year}"


def fmt_amount(cents, rng):
    value = abs(cents) / 100
    text = f"{value:,.2f}" if rng.random() < 0.5 else f"{value:.2f}"
    if rng.random() < 0.5:
        text = "$" + text
    if cents < 0:
        text = f"({text})"
    return text


def fmt_invoice(n, rng):
    return rng.choice([f"INV-{n}", f"inv-{n}", f"{n}", f" INV-{n} "])


def fmt_status(status, rng):
    spellings = {
        "Paid": ["Paid", "PAID ", "paid"],
        "Unpaid": ["Unpaid", "unpaid", "Open"],
        "Partial": ["Partial", "partial"],
    }
    return rng.choice(spellings[status])


def fmt_customer(name, rng):
    roll = rng.random()
    if roll < 0.2:
        return "  " + name
    if roll < 0.4:
        return name.replace(" ", "  ", 1)
    return name


def write(path, header, rows, bom=False):
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\r\n")
    writer.writerow(header)
    for row in rows:
        writer.writerow(row)
    data = buf.getvalue()
    path.write_bytes((("﻿" if bom else "") + data).encode("utf-8"))


def main():
    rng = random.Random(20261210)
    RAW.mkdir(parents=True, exist_ok=True)
    next_invoice = 1001
    carried = []
    truth = {}  # invoice -> latest canonical record: the right answer  # invoices to re-export next month with a new status

    for month_index, (month, header) in enumerate(LAYOUTS.items()):
        year, mon = (int(x) for x in month.split("-"))
        first = date(year, mon, 1)
        records = []  # canonical dicts before formatting

        for _ in range(14):
            d = first + timedelta(days=rng.randrange(0, 28))
            cents = rng.randrange(8500, 240000, 5)
            if rng.random() < 0.08:
                cents = -rng.randrange(1500, 9000, 5)  # a credit memo
            status = rng.choices(["Paid", "Unpaid", "Partial"], [6, 3, 1])[0]
            rec = {
                "inv": next_invoice,
                "date": d,
                "customer": rng.choice(CUSTOMERS),
                "cents": cents,
                "status": status,
            }
            records.append(rec)
            next_invoice += 1

        # Last month's unpaid invoices come back, some now paid.
        for rec in carried:
            again = dict(rec)
            again["status"] = "Paid" if rng.random() < 0.7 else rec["status"]
            records.append(again)
        carried = [r for r in records if r["status"] != "Paid"][:3]
        for rec in records:
            truth[rec["inv"]] = rec

        rows = []
        for rec in records:
            values = {
                "inv": fmt_invoice(rec["inv"], rng),
                "date": fmt_date(rec["date"], rng),
                "customer": fmt_customer(rec["customer"], rng),
                "amount": fmt_amount(rec["cents"], rng),
                "status": fmt_status(rec["status"], rng),
            }
            rows.append(values)

        # Deliberate problems, one or two per month.
        if month_index == 0:
            rows.append({"inv": "", "date": "9/30/2026", "customer": "Greenleaf Florist",
                         "amount": "$310.00", "status": "Paid"})
            rows.append({"inv": "INV-1999", "date": "31/09/2026", "customer": "Bluebird Daycare",
                         "amount": "$95.00", "status": "Unpaid"})
        if month_index == 1:
            rows.append({"inv": "INV-2001", "date": "2026-10-15", "customer": "Oak Hollow HOA",
                         "amount": "", "status": "Unpaid"})
            rows.append({"inv": "INV-2002", "date": "10/20/2026", "customer": "Summit Fitness Studio",
                         "amount": "$1,200.00", "status": "Disputed"})
        if month_index == 2:
            rows.append({"inv": "INV-2003", "date": "11/5/2026", "customer": "Maple Street Bakery",
                         "amount": "12O.00", "status": "Paid"})

        field_for = {
            "Invoice #": "inv", "invoice_no": "inv", "Invoice Number": "inv",
            "Date": "date", "inv_date": "date", "Invoice Date": "date",
            "Customer": "customer", "cust": "customer", "Customer Name": "customer",
            "Amount": "amount", "amt": "amount", "Total Due": "amount",
            "Status": "status", "Pay Status": "status",
        }
        out = [[r[field_for[h]] for h in header] for r in rows]

        # A blank line in the middle and a footer row, as exports often have.
        out.insert(len(out) // 2, [""] * len(header))
        footer = [""] * len(header)
        footer[0] = "Total"
        footer[header.index(next(h for h in header if field_for[h] == "amount"))] = "see report"
        out.append(footer)

        write(RAW / f"invoices_{month}.csv", header, out, bom=(month == "2026-11"))

    expected = sorted(truth.values(), key=lambda r: (r["date"], r["inv"]))
    with (ROOT / "data" / "expected_clean.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["InvoiceNumber", "InvoiceDate", "Customer", "Amount", "Status"])
        for r in expected:
            w.writerow([f"INV-{r['inv']}", r["date"].isoformat(), r["customer"],
                        f"{r['cents'] / 100:.2f}", r["status"]])
    print(f"wrote {len(LAYOUTS)} files to {RAW} and the expected answer ({len(expected)} invoices)")


if __name__ == "__main__":
    main()
