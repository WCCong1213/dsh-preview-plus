"""Compare the plugin's OOXML reader against openpyxl on a real workbook.

The dump comes from `node test/ooxml.mjs <workbook> <dump.json>`; openpyxl reads
the same file (keep_vba, cached values), and every cell the plugin produced is
compared with the value Excel/openpyxl reports.

    python -X utf8 test/compare_openpyxl.py <workbook> <dump.json>
"""
import json
import sys
from datetime import datetime, date, time

import openpyxl


def normalize_text(text: str) -> str:
    return " ".join(text.replace("\r\n", "\n").split())


def main() -> int:
    workbook_path, dump_path = sys.argv[1], sys.argv[2]
    dump = json.loads(open(dump_path, encoding="utf-8").read())
    book = openpyxl.load_workbook(workbook_path, data_only=True, keep_vba=True)

    checked = 0
    mismatches = []
    missing_sheets = []

    for sheet_dump in dump["sheets"]:
        name = sheet_dump["name"]
        if name not in book.sheetnames:
            missing_sheets.append(name)
            continue
        sheet = book[name]
        for row_number, cells in sheet_dump["rows"]:
            for column, text in cells:
                checked += 1
                cell = sheet.cell(row=row_number, column=column + 1)
                value = cell.value
                if value is None:
                    mismatches.append((name, cell.coordinate, "openpyxl None", text))
                    continue
                if isinstance(value, bool):
                    expected = "TRUE" if value else "FALSE"
                elif isinstance(value, (datetime, date, time)):
                    expected = str(value)[:19].replace("T", " ")
                elif isinstance(value, (int, float)):
                    expected = None
                elif isinstance(value, str):
                    expected = value
                else:
                    continue
                if expected is not None:
                    if normalize_text(str(expected)) != normalize_text(text):
                        mismatches.append((name, cell.coordinate, expected, text))
                else:
                    try:
                        number = float(text.rstrip("%"))
                    except ValueError:
                        mismatches.append((name, cell.coordinate, value, text))
                        continue
                    if "%" in text:
                        number = number / 100
                    if abs(number - float(value)) > max(1e-6, abs(float(value)) * 1e-9):
                        mismatches.append((name, cell.coordinate, value, text))

    print(f"sheets in dump: {len(dump['sheets'])}, in workbook: {len(book.sheetnames)}")
    print(f"cells compared: {checked}")
    if missing_sheets:
        print(f"sheets openpyxl does not see: {missing_sheets}")
    print(f"mismatches: {len(mismatches)}")
    for entry in mismatches[:25]:
        print("  ", entry)
    return 0 if not mismatches else 1


if __name__ == "__main__":
    raise SystemExit(main())
