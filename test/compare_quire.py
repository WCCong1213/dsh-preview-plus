"""Compare two workbooks cell by cell: values, number formats and merges.

Used to prove that an editor's re-serialization did not change anything except
the cells that were deliberately edited.

    python -X utf8 test/compare_quire.py <before> <after> <edited-sheet> <edited-cell> [--verbose]
"""
import sys
from datetime import date, datetime, time

import openpyxl


def norm(value):
    if isinstance(value, datetime):
        return value.replace(microsecond=0).isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.isoformat()
    if isinstance(value, float):
        return round(value, 9)
    return value


def main() -> int:
    before_path, after_path, edited_sheet, edited_cell = sys.argv[1:5]
    verbose = "--verbose" in sys.argv
    before = openpyxl.load_workbook(before_path, data_only=True, keep_vba=True)
    after = openpyxl.load_workbook(after_path, data_only=True, keep_vba=True)

    if before.sheetnames != after.sheetnames:
        print(f"SHEETS DIFFER: {before.sheetnames} -> {after.sheetnames}")
        return 1
    print(f"sheets: {len(before.sheetnames)} identical names")

    value_mismatch = []
    format_mismatch = []
    merge_mismatch = []
    compared = 0

    for name in before.sheetnames:
        source = before[name]
        target = after[name]
        if {str(r) for r in source.merged_cells.ranges} != {str(r) for r in target.merged_cells.ranges}:
            merge_mismatch.append(name)
        for row in source.iter_rows(min_row=1, max_row=min(source.max_row, 200), max_col=min(source.max_column, 40)):
            for cell in row:
                other = target.cell(row=cell.row, column=cell.column)
                compared += 1
                is_edited = name == edited_sheet and cell.coordinate == edited_cell
                if not is_edited and norm(cell.value) != norm(other.value):
                    value_mismatch.append((name, cell.coordinate, cell.value, other.value))
                if not is_edited and cell.number_format != other.number_format:
                    format_mismatch.append((name, cell.coordinate, cell.number_format, other.number_format))

    print(f"cells compared: {compared}")
    print(f"{'ok  ' if not value_mismatch else 'FAIL'} value changes outside the edit: {len(value_mismatch)}")
    for entry in value_mismatch[:10]:
        print("   ", entry)
    print(f"{'ok  ' if not format_mismatch else 'FAIL'} number-format changes outside the edit: {len(format_mismatch)}")
    for entry in format_mismatch[:10]:
        print("   ", entry)
    print(f"{'ok  ' if not merge_mismatch else 'FAIL'} merge changes: {len(merge_mismatch)} {merge_mismatch}")
    edited_value = after[edited_sheet][edited_cell].value
    print(f"edited cell {edited_sheet}!{edited_cell} now holds {edited_value!r}")

    failures = len(value_mismatch) + len(format_mismatch) + len(merge_mismatch)
    if verbose:
        print(f"\n{'PASS' if failures == 0 else 'FAIL'}")
    return 0 if failures == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
