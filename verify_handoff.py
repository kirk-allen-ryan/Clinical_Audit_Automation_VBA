"""Read cached sample values only. No macros, recalculation or file writes."""
import sys
from pathlib import Path
from openpyxl import load_workbook

root = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent

def records(file, sheet, first, columns):
    book = load_workbook(root / file, read_only=True, data_only=True)
    try:
        for row in book[sheet].iter_rows(min_row=first, max_col=max(columns)+1, values_only=True):
            yield tuple('' if row[i] is None else str(row[i]).strip() for i in columns)
    finally:
        book.close()

source = records("Sample_Pain_Audit_Calculation_Workbook_UNLOCKED.xlsm",
                 "PRECOMBINE", 2, [0, 1, 36, 37, 38, 39])
expected = [r[:5] for r in source if r[5] in ('1', '1.0', 'True')]
received = list(records("Sample_Audit_Review_File_UNLOCKED.xlsm",
                        "DATA2", 9, [2, 3, 4, 5, 6]))
while received and not any(received[-1]):
    received.pop()
if len(expected) != 114 or len(received) != len(expected):
    sys.exit(f"Expected historical sample of 114. Selected {len(expected)}, imported {len(received)}.")
for i, (a, b) in enumerate(zip(expected, received), 1):
    if a != b:
        sys.exit(f"Mismatch at review item {i}. Values suppressed.")
print(f"{len(expected)} rows matched in order across five fields.")
print("Completion, timing, effectiveness:", [sum(bool(r[i]) for r in expected) for i in (2,3,4)])
print("Rows with two categories:", sum(sum(map(bool,r[2:])) == 2 for r in expected))
