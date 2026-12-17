"""
Python Excel Automation
=======================
Convert, merge, clean, and summarize Excel/CSV files with openpyxl.

Author : Shareya Islam (DEVELOPER)
GitHub : shareyaislam02-bot (https://github.com/shareyaislam02-bot)
Email  : shareyaislam02@gmail.com

Install:
    pip install openpyxl

Usage:
    python excel_automation.py csv-to-excel data.csv data.xlsx
    python excel_automation.py excel-to-csv data.xlsx data.csv
    python excel_automation.py merge merged.xlsx jan.xlsx feb.xlsx mar.xlsx
    python excel_automation.py clean messy.xlsx clean.xlsx
    python excel_automation.py summary data.xlsx
"""

from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

try:
    from openpyxl import Workbook, load_workbook
except ImportError:
    sys.exit("Missing dependency: run  pip install openpyxl")


def cmd_csv_to_excel(source: Path, output: Path) -> int:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = source.stem[:31] or "Sheet1"
    with source.open(newline="", encoding="utf-8-sig") as handle:
        for row in csv.reader(handle):
            sheet.append(row)
    workbook.save(output)
    print(f"Converted {source} -> {output}")
    return 0


def cmd_excel_to_csv(source: Path, output: Path, sheet_name: str | None = None) -> int:
    workbook = load_workbook(source, read_only=True, data_only=True)
    sheet = workbook[sheet_name] if sheet_name else workbook.active
    with output.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        for row in sheet.iter_rows(values_only=True):
            writer.writerow(["" if cell is None else cell for cell in row])
    print(f"Converted {source} ({sheet.title}) -> {output}")
    return 0


def cmd_merge(output: Path, inputs: list[Path]) -> int:
    """Merge the first sheet of each workbook into one sheet (shared header)."""
    merged = Workbook()
    sheet = merged.active
    sheet.title = "Merged"
    total = 0
    for index, source in enumerate(inputs):
        workbook = load_workbook(source, read_only=True, data_only=True)
        rows = list(workbook.active.iter_rows(values_only=True))
        if index > 0 and rows:
            rows = rows[1:]  # skip repeated header
        for row in rows:
            sheet.append(list(row))
            total += 1
    merged.save(output)
    print(f"Merged {len(inputs)} file(s), {total} row(s) -> {output}")
    return 0


def cmd_clean(source: Path, output: Path) -> int:
    """Remove duplicate and empty rows from every sheet."""
    workbook = load_workbook(source)
    removed = 0
    for sheet in workbook.worksheets:
        seen: set[tuple] = set()
        rows_to_delete = []
        for row in sheet.iter_rows():
            values = tuple(
                str(cell.value).strip() if isinstance(cell.value, str) else cell.value
                for cell in row
            )
            if all(value in (None, "") for value in values) or values in seen:
                rows_to_delete.append(row[0].row)
            else:
                seen.add(values)
        for row_number in reversed(rows_to_delete):
            sheet.delete_rows(row_number)
        removed += len(rows_to_delete)
    workbook.save(output)
    print(f"Removed {removed} duplicate/empty row(s) -> {output}")
    return 0


def cmd_summary(source: Path) -> int:
    workbook = load_workbook(source, read_only=True, data_only=True)
    print(f"File: {source}")
    for sheet in workbook.worksheets:
        print(f"- {sheet.title}: {sheet.max_row} row(s) x {sheet.max_column} column(s)")
        header = next(sheet.iter_rows(values_only=True), ())
        print(f"  Columns: {', '.join(str(c) for c in header if c is not None)}")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Automate Excel and CSV files.")
    sub = parser.add_subparsers(dest="command", required=True)
    p = sub.add_parser("csv-to-excel"); p.add_argument("source", type=Path); p.add_argument("output", type=Path)
    p = sub.add_parser("excel-to-csv"); p.add_argument("source", type=Path); p.add_argument("output", type=Path); p.add_argument("--sheet", default=None)
    p = sub.add_parser("merge"); p.add_argument("output", type=Path); p.add_argument("inputs", nargs="+", type=Path)
    p = sub.add_parser("clean"); p.add_argument("source", type=Path); p.add_argument("output", type=Path)
    p = sub.add_parser("summary"); p.add_argument("source", type=Path)
    args = parser.parse_args(argv)
    if args.command == "csv-to-excel": return cmd_csv_to_excel(args.source, args.output)
    if args.command == "excel-to-csv": return cmd_excel_to_csv(args.source, args.output, args.sheet)
    if args.command == "merge": return cmd_merge(args.output, args.inputs)
    if args.command == "clean": return cmd_clean(args.source, args.output)
    if args.command == "summary": return cmd_summary(args.source)
    return 2


if __name__ == "__main__":
    sys.exit(main())
