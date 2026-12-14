"""Prints, for a given form_type + sheet, the exact column headers (with merged group labels
resolved) that excel_writer.py will match against. Use this as the reference list when naming
fields while labeling samples in Document Intelligence Studio.

Usage: python -m src.print_field_map water_treatment_plant "WP 12 P1"
"""
import sys

import openpyxl
from openpyxl.utils import get_column_letter

from . import config
from .excel_writer import _build_header_index


def main(form_type: str, sheet_name: str) -> None:
    sheet_config = config.sheet_config_for(form_type, sheet_name)
    wb = openpyxl.load_workbook(config.master_workbook_path(form_type), data_only=True)
    ws = wb[sheet_name]
    header_index = _build_header_index(ws, sheet_config["header_rows"])
    overrides = sheet_config.get("column_overrides", {})

    print(f"{len(header_index)} distinct labels in '{sheet_name}':\n")
    for label, cols in sorted(header_index.items(), key=lambda kv: kv[1][0]):
        col_letters = ", ".join(get_column_letter(c) for c in cols)
        flag = "  ⚠️ AMBIGUOUS - add a column_overrides entry" if len(cols) > 1 else ""
        print(f"  col {col_letters:>8}  {label}{flag}")

    if overrides:
        print("\nconfigured column_overrides:")
        for field_name, col_letter in overrides.items():
            print(f"  {col_letter:>4}  {field_name}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        print('Usage: python -m src.print_field_map <form_type> "<sheet_name>"')
        sys.exit(1)
    main(sys.argv[1], sys.argv[2])
