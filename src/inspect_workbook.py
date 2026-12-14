"""Utility to print sheet names, dimensions and header rows so form_config.json can be corrected
to match the real master workbook layout, instead of guessing."""
import sys
from pathlib import Path

import openpyxl


def inspect(path: str, header_rows: int = 4, data_rows: int = 2) -> None:
    wb = openpyxl.load_workbook(path, data_only=True)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        print(f"\n=== Sheet: {sheet_name!r} (max_row={ws.max_row}, max_col={ws.max_column}) ===")
        print(f"merged ranges: {[str(r) for r in ws.merged_cells.ranges]}")
        for row_idx in range(1, min(header_rows, ws.max_row) + 1):
            values = [ws.cell(row=row_idx, column=c).value for c in range(1, ws.max_column + 1)]
            print(f"row {row_idx}: {values}")
        for row_idx in range(header_rows + 1, min(header_rows + data_rows, ws.max_row) + 1):
            values = [ws.cell(row=row_idx, column=c).value for c in range(1, ws.max_column + 1)]
            print(f"data row {row_idx}: {values}")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print("Usage: python -m src.inspect_workbook <path-to-xlsx>")
        sys.exit(1)
    inspect(sys.argv[1])