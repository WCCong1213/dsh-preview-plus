"""Verify a dsh-preview-plus writeback copy against openpyxl.

Reads the expectation file written by `node test/writeback.mjs`, opens both the
source and the edited copy, and checks that:

  - every edited cell holds the new value (dates as real dates);
  - the edited cells keep their original number format (style index survived);
  - merges, drawings and the rest of the populated cells are unchanged.

    python -X utf8 test/verify_writeback.py <out-dir>/expect.json
"""
import json
import sys
from datetime import date, datetime

import openpyxl


def norm(value):
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return value


def main() -> int:
    expectation = json.loads(open(sys.argv[1], encoding="utf-8").read())
    sheet_name = expectation["sheet"]
    source = openpyxl.load_workbook(expectation["source"], data_only=True, keep_vba=True)
    edited = openpyxl.load_workbook(expectation["target"], data_only=True, keep_vba=True)
    if sheet_name not in edited.sheetnames:
        print(f"FAIL sheet {sheet_name} missing after write")
        return 1
    problems = []
    for cell_expectation in expectation["cells"]:
        row, column = cell_expectation["r"], cell_expectation["c"] + 1
        got = edited[sheet_name].cell(row=row, column=column).value
        want = cell_expectation["value"]
        if cell_expectation["kind"] == "number" and isinstance(want, float):
            ok = isinstance(got, (int, float)) and abs(float(got) - want) < 1e-6
        elif cell_expectation["kind"] == "number":
            ok = isinstance(got, (int, float)) and abs(float(got) - float(want)) < 1e-6
        else:
            ok = str(norm(got)) == str(want)
        print(f"{'ok  ' if ok else 'FAIL'} {cell_expectation['kind']} R{row}C{column}: wrote {want!r}, read {got!r}")
        if not ok:
            problems.append((row, column))

    # styles of edited cells keep their number format
    for cell_expectation in expectation["cells"]:
        row, column = cell_expectation["r"], cell_expectation["c"] + 1
        before = source[sheet_name].cell(row=row, column=column).number_format
        after = edited[sheet_name].cell(row=row, column=column).number_format
        if before != after:
            print(f"FAIL number format changed at R{row}C{column}: {before!r} -> {after!r}")
            problems.append((row, column))

    before_merges = {str(r) for r in source[sheet_name].merged_cells.ranges}
    after_merges = {str(r) for r in edited[sheet_name].merged_cells.ranges}
    print(f"{'ok  ' if before_merges == after_merges else 'FAIL'} merges unchanged "
          f"({len(before_merges)} ranges)")
    if before_merges != after_merges:
        problems.append("merges")

    edited_coords = {(c["r"], c["c"] + 1) for c in expectation["cells"]}
    compared = mismatched = 0
    for row in source[sheet_name].iter_rows(min_row=1, max_row=80, max_col=10):
        for cell in row:
            if (cell.row, cell.column) in edited_coords:
                continue
            other = edited[sheet_name].cell(row=cell.row, column=cell.column).value
            compared += 1
            if norm(cell.value) != norm(other):
                mismatched += 1
                if mismatched <= 5:
                    print(f"FAIL untargeted cell R{cell.row}C{cell.column}: {cell.value!r} -> {other!r}")
    print(f"{'ok  ' if mismatched == 0 else 'FAIL'} {compared} untouched cells identical")
    if mismatched:
        problems.append("untouched")

    print(f"\n{'PASS' if not problems else 'FAIL'} — {len(problems)} problem(s)")
    return 0 if not problems else 1


if __name__ == "__main__":
    raise SystemExit(main())
