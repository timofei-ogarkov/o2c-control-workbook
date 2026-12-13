"""Shared fixtures.

How the workbook is verified (see README, "Tests"):
openpyxl writes formulas without results, so tests that need computed values
recalculate a copy of the workbook with LibreOffice in headless mode and read
it back with openpyxl (data_only=True). Those tests are skipped when
LibreOffice is not installed, unless REQUIRE_LIBREOFFICE=1 is set (CI sets it),
in which case a missing LibreOffice is an error rather than a silent skip.
"""

from __future__ import annotations

import csv
import os
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src"))

import build_workbook  # noqa: E402
import generate_data  # noqa: E402
import recalc  # noqa: E402


def _need_libreoffice():
    if recalc.find_soffice() is None:
        if os.environ.get("REQUIRE_LIBREOFFICE") == "1":
            pytest.fail("LibreOffice is required (REQUIRE_LIBREOFFICE=1) but soffice was not found")
        pytest.skip("LibreOffice not installed; recalculation tests skipped")


@pytest.fixture(scope="session")
def data_dir(tmp_path_factory) -> Path:
    """A fresh copy of the generated CSVs (seed 42)."""
    out = tmp_path_factory.mktemp("data")
    generate_data.write_csvs(generate_data.generate(), out)
    return out


@pytest.fixture(scope="session")
def book_path(data_dir, tmp_path_factory) -> Path:
    out = tmp_path_factory.mktemp("book") / "O2C_Workbook.xlsx"
    return build_workbook.build(data_dir, out)


@pytest.fixture(scope="session")
def recalculated(book_path, tmp_path_factory) -> Path:
    _need_libreoffice()
    return recalc.recalculate(book_path, tmp_path_factory.mktemp("recalc"))


@pytest.fixture
def need_libreoffice():
    _need_libreoffice()


def read_rows(path: Path) -> list[dict]:
    with path.open(newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def write_rows(path: Path, rows: list[dict]) -> None:
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=list(rows[0].keys()), lineterminator="\n")
        writer.writeheader()
        writer.writerows(rows)
