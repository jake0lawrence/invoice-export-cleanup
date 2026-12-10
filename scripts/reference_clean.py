"""A second, independent implementation of the cleanup rules, used only to
check the PowerShell script. If both produce the same rows, a mistake would
have to be made the same way twice.

Run: python3 scripts/reference_clean.py data/raw out_dir
"""

import csv
import re
import sys
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

COLUMNS = {
    "invoice #": "InvoiceNumber", "invoice_no": "InvoiceNumber", "invoice number": "InvoiceNumber",
    "date": "InvoiceDate", "inv_date": "InvoiceDate", "invoice date": "InvoiceDate",
    "customer": "Customer", "cust": "Customer", "customer name": "Customer",
    "amount": "Amount", "amt": "Amount", "total due": "Amount",
    "status": "Status", "pay status": "Status",
}
STATUS = {"paid": "Paid", "unpaid": "Unpaid", "open": "Unpaid", "partial": "Partial"}
DATE_FORMATS = ["%Y-%m-%d", "%m/%d/%Y", "%d-%b-%Y"]


def parse_invoice(text):
    m = re.fullmatch(r"(?i)(inv-?)?\s*(\d+)", text)
    return f"INV-{int(m.group(2))}" if m else None


def parse_date(text):
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def parse_amount(text):
    negative = (text.startswith("(") and text.endswith(")")) or text.startswith("-")
    digits = re.sub(r"[$,()\s-]", "", text)
    if not re.fullmatch(r"\d+(\.\d+)?", digits):
        return None
    try:
        value = Decimal(digits)
    except InvalidOperation:
        return None
    return -value if negative else value


def main(in_dir, out_dir):
    good, bad = [], []
    for path in sorted(Path(in_dir).glob("*.csv")):
        with path.open(encoding="utf-8-sig", newline="") as f:
            reader = csv.reader(f)
            header = next(reader)
            idx = {COLUMNS[h.strip().lower()]: i for i, h in enumerate(header)}
            for n, row in enumerate(reader, start=1):
                cells = [c.strip() for c in row]
                raw = {k: cells[i] for k, i in idx.items()}
                if not any(cells) or cells[0].lower() == "total" or raw["InvoiceNumber"].lower() == "total":
                    continue
                inv = parse_invoice(raw["InvoiceNumber"])
                d = parse_date(raw["InvoiceDate"])
                amt = parse_amount(raw["Amount"])
                status = STATUS.get(raw["Status"].lower())
                customer = re.sub(r"\s+", " ", raw["Customer"]).strip()
                if raw["InvoiceNumber"] == "":
                    reason = "Missing invoice number"
                elif inv is None:
                    reason = f"Bad invoice number '{raw['InvoiceNumber']}'"
                elif d is None:
                    reason = f"Bad date '{raw['InvoiceDate']}'"
                elif raw["Amount"] == "":
                    reason = "Missing amount"
                elif amt is None:
                    reason = f"Bad amount '{raw['Amount']}'"
                elif status is None:
                    reason = f"Unknown status '{raw['Status']}'"
                elif customer == "":
                    reason = "Missing customer"
                else:
                    reason = None
                if reason:
                    bad.append([path.name, n, raw["InvoiceNumber"], reason])
                else:
                    good.append((inv, d, customer, amt, status, path.name, n))

    kept = {}
    for rec in sorted(sorted(good, key=lambda r: r[6]), key=lambda r: r[5], reverse=True):
        kept.setdefault(rec[0], rec)
    rows = sorted(kept.values(), key=lambda r: (r[1], int(r[0][4:])))

    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    with (out / "clean.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["InvoiceNumber", "InvoiceDate", "Customer", "Amount", "Status", "SourceFile"])
        for inv, d, customer, amt, status, src, _ in rows:
            w.writerow([inv, d.isoformat(), customer, f"{amt:.2f}", status, src])
    with (out / "exceptions.csv").open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["SourceFile", "RowNumber", "InvoiceNumber", "Reason"])
        w.writerows(sorted(bad, key=lambda r: (r[0], r[1])))
    print(f"clean {len(rows)}, exceptions {len(bad)}, duplicates {len(good) - len(rows)}")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
