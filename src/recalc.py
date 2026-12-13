"""Recalculate the workbook with LibreOffice (headless) and print the Controls sheet.

openpyxl writes formulas but cannot calculate them, so the saved .xlsx has no
cached results. Excel recalculates on open. For automated checks we let
LibreOffice open the file, calculate every formula and save a copy; that copy
is then read back with openpyxl (data_only=True) to see the computed values.

Usage:
    python src/recalc.py                      # recalculates output/O2C_Workbook.xlsx
    python src/recalc.py path/to/book.xlsx
"""

from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_BOOK = ROOT / "output" / "O2C_Workbook.xlsx"


def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        path = shutil.which(name)
        if path:
            return path
    mac = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    return str(mac) if mac.exists() else None


def recalculate(book: Path, out_dir: Path, timeout: int = 180) -> Path:
    """Write a recalculated copy of `book` into `out_dir` and return its path."""
    soffice = find_soffice()
    if soffice is None:
        raise RuntimeError("LibreOffice (soffice) not found on PATH")
    out_dir.mkdir(parents=True, exist_ok=True)
    # A throwaway profile keeps this independent of any LibreOffice the user
    # has open and of their settings.
    with tempfile.TemporaryDirectory() as profile:
        cmd = [
            soffice,
            f"-env:UserInstallation={Path(profile).as_uri()}",
            "--headless",
            "--calc",
            "--convert-to",
            "xlsx:Calc MS Excel 2007 XML",
            "--outdir",
            str(out_dir),
            str(book),
        ]
        subprocess.run(cmd, check=True, capture_output=True, timeout=timeout)
    result = out_dir / book.name
    if not result.exists():
        raise RuntimeError(f"LibreOffice did not produce {result}")
    return result


def read_controls(recalculated: Path) -> list[tuple]:
    """Return [(number, name, value, passed, result), ...] from the Controls sheet."""
    wb = load_workbook(recalculated, data_only=True)
    ws = wb["Controls"]
    rows = []
    for r in range(6, 16):
        rows.append(tuple(ws[f"{c}{r}"].value for c in "ABDFG"))
    return rows


def main() -> int:
    parser = argparse.ArgumentParser(description="Recalculate the workbook and show the controls")
    parser.add_argument("book", nargs="?", type=Path, default=DEFAULT_BOOK)
    parser.add_argument("--out-dir", type=Path, default=ROOT / "output" / "_recalc")
    args = parser.parse_args()
    path = recalculate(args.book, args.out_dir)
    rows = read_controls(path)
    for num, name, value, _passed, result in rows:
        print(f"{num:>2}  {name:<34} {result:<5} (value: {value})")
    n_pass = sum(1 for row in rows if row[4] == "PASS")
    print(f"\n{n_pass}/{len(rows)} controls PASS  (recalculated copy: {path})")
    return 0 if n_pass == len(rows) else 1


if __name__ == "__main__":
    sys.exit(main())
