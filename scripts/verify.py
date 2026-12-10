"""Run both implementations on the sample data and compare them row by row.

Run from the demo folder: python3 scripts/verify.py [path-to-pwsh]
Exits non-zero on any difference.
"""

import csv
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PWSH = sys.argv[1] if len(sys.argv) > 1 else "pwsh"


def read(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f))


def main():
    with tempfile.TemporaryDirectory() as tmp:
        ps_out, py_out = Path(tmp, "ps"), Path(tmp, "py")
        subprocess.run([PWSH, "-NoLogo", "-NoProfile", "-File",
                        str(ROOT / "powershell" / "Clean-InvoiceExports.ps1"),
                        "-InputFolder", str(ROOT / "data" / "raw"),
                        "-OutputFolder", str(ps_out)], check=True, capture_output=True)
        subprocess.run([sys.executable, str(ROOT / "scripts" / "reference_clean.py"),
                        str(ROOT / "data" / "raw"), str(py_out)], check=True, capture_output=True)
        ok = True
        for name in ("clean.csv", "exceptions.csv"):
            a, b = read(ps_out / name), read(py_out / name)
            if a == b:
                print(f"{name}: identical ({len(a) - 1} rows)")
            else:
                ok = False
                print(f"{name}: DIFFERENT")
                for i, (x, y) in enumerate(zip(a, b)):
                    if x != y:
                        print(f"  row {i}: powershell={x} python={y}")
                if len(a) != len(b):
                    print(f"  row counts: powershell={len(a)} python={len(b)}")
        truth = read(ROOT / "data" / "expected_clean.csv")
        got = [row[:5] for row in read(ps_out / "clean.csv")]
        if got == truth:
            print(f"clean.csv matches the known answer ({len(truth) - 1} invoices)")
        else:
            ok = False
            print("clean.csv does NOT match the known answer")
            for x in got:
                if x not in truth:
                    print(f"  unexpected: {x}")
            for y in truth:
                if y not in got:
                    print(f"  missing: {y}")
        sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
