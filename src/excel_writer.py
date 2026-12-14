"""Writes extracted field values into the correct row/column of a workbook export.

Matches columns by normalizing header text (using merged group labels to disambiguate
repeated sub-labels), and matches the existing row for entry_date.day since these sheets
are pre-populated with one row per calendar day. The master workbook is used as a clean
template and is never modified by the export workflow.
"""
import re
from io import BytesIO
from datetime import date

import openpyxl
from openpyxl.utils import column_index_from_string

from . import config


def _normalize(text) -> str:
    if text is None:
        return ""
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


def _forward_fill_merged(ws, header_rows: list[int], max_col: int) -> dict[int, list]:
    """Returns {row: [values]} for header_rows, propagating merged-cell group labels
    (e.g. 'CONDENSER TOWER 1 & 2') across their full column span so duplicate sub-labels
    like 'pH' can be disambiguated by the group they fall under."""
    grid = {r: [None] + [ws.cell(row=r, column=c).value for c in range(1, max_col + 1)] for r in header_rows}
    for merged_range in ws.merged_cells.ranges:
        top_value = ws.cell(row=merged_range.min_row, column=merged_range.min_col).value
        if top_value is None:
            continue
        for r in header_rows:
            if merged_range.min_row <= r <= merged_range.max_row:
                for c in range(merged_range.min_col, min(merged_range.max_col, max_col) + 1):
                    grid[r][c] = top_value
    return grid


def _build_header_index(ws, header_rows: list[int]) -> dict[str, list[int]]:
    """Concatenates text across the given header rows per column, using merged-cell group
    labels (forward-filled) to disambiguate repeated sub-labels across different sections.
    Returns label -> list of matching columns; a list with more than one entry means the
    label is ambiguous in this sheet and needs a column_overrides entry instead."""
    grid = _forward_fill_merged(ws, header_rows, ws.max_column)
    index: dict[str, list[int]] = {}
    for col in range(1, ws.max_column + 1):
        parts = []
        for r in header_rows:
            value = grid[r][col]
            if value and value != (parts[-1] if parts else None):
                parts.append(value)
        label = _normalize(" ".join(str(p) for p in parts))
        if label:
            index.setdefault(label, []).append(col)
    return index


def _resolve_column(header_index: dict[str, list[int]], overrides: dict[str, str], field_name: str) -> int | None:
    target = _normalize(field_name)
    normalized_overrides = {_normalize(k): v for k, v in overrides.items()}
    if target in normalized_overrides:
        return column_index_from_string(normalized_overrides[target])
    columns = header_index.get(target)
    if columns is None:
        # Some sheets mix a sheet-title row into column A's header (e.g. RO log sheets),
        # so fall back to a unique suffix match (concatenated label ends with the field name).
        candidates = {label: cols for label, cols in header_index.items() if label.endswith(target)}
        if len(candidates) == 1:
            columns = next(iter(candidates.values()))
        elif len(candidates) > 1:
            raise ValueError(
                f"Field '{field_name}' matches multiple header labels ending in '{target}': "
                f"{list(candidates)} - add a column_overrides entry to disambiguate."
            )
    if not columns:
        return None
    if len(columns) > 1:
        raise ValueError(
            f"Field '{field_name}' matches {len(columns)} columns ({columns}) - add a "
            f"column_overrides entry for it in form_config.json to disambiguate."
        )
    return columns[0]


def _find_row_for_day(ws, date_col: int, day_of_month: int, data_start_row: int) -> int:
    """These master sheets are pre-populated with one row per day-of-month (1-31) for the
    current month, so we locate the existing row rather than appending a new one."""
    for row in range(data_start_row, ws.max_row + 1):
        cell_value = ws.cell(row=row, column=date_col).value
        if cell_value == day_of_month:
            return row
    raise ValueError(
        f"No existing row found for day {day_of_month} in column {date_col} "
        f"(rows {data_start_row}-{ws.max_row}). Confirm this workbook is for the right month."
    )


def _open_sheet_context(form_type: str, sheet_name: str):
    sheet_config = config.sheet_config_for(form_type, sheet_name)
    workbook_path = config.master_workbook_path(form_type)

    wb = openpyxl.load_workbook(workbook_path)
    ws = wb[sheet_name]

    header_rows = sheet_config["header_rows"]
    overrides = sheet_config.get("column_overrides", {})
    header_index = _build_header_index(ws, header_rows)
    date_col = _resolve_column(header_index, overrides, sheet_config["date_field"])
    if date_col is None:
        raise KeyError(f"Could not find date column '{sheet_config['date_field']}' in sheet '{sheet_name}'")

    data_start_row = max(header_rows) + 1
    return sheet_config, workbook_path, wb, ws, overrides, header_index, date_col, data_start_row


def _write_row_fields(ws, row: int, overrides: dict, header_index: dict, sheet_config: dict, fields: dict[str, str]) -> list[str]:
    unmatched = []
    for field_name, value in fields.items():
        if _normalize(field_name) == _normalize(sheet_config["date_field"]):
            continue  # day-of-month is already fixed by the row we located; don't overwrite it
        col = _resolve_column(header_index, overrides, field_name)
        if col is None:
            unmatched.append(field_name)
            continue
        ws.cell(row=row, column=col, value=value)
    return unmatched


def _clear_data_area(ws, data_start_row: int, date_col: int) -> None:
    """Clear prior entries while retaining the date values used to locate rows."""
    for row in range(data_start_row, ws.max_row + 1):
        for column in range(1, ws.max_column + 1):
            if column != date_col:
                ws.cell(row=row, column=column).value = None


def _clear_other_configured_sheets(wb, form_type: str, selected_sheet: str) -> None:
    """Reset every non-selected configured sheet in the export to its template headers."""
    for sheet_config in config.FORM_CONFIG[form_type]["sheets"]:
        sheet_name = sheet_config["sheet_name"]
        if sheet_name == selected_sheet:
            continue

        ws = wb[sheet_name]
        header_rows = sheet_config["header_rows"]
        overrides = sheet_config.get("column_overrides", {})
        header_index = _build_header_index(ws, header_rows)
        date_col = _resolve_column(header_index, overrides, sheet_config["date_field"])
        if date_col is None:
            raise KeyError(f"Could not find date column '{sheet_config['date_field']}' in sheet '{sheet_name}'")
        _clear_data_area(ws, max(header_rows) + 1, date_col)


def _apply_remarks(ws, sheet_config: dict, remarks: str) -> None:
    remarks_config = sheet_config.get("remarks")
    if not remarks_config:
        return

    label_row = remarks_config["label_row"]
    start_row = remarks_config["start_row"]
    column = column_index_from_string(remarks_config["column"])
    ws.cell(row=label_row, column=column, value="Remarks")
    for row in range(start_row, ws.max_row + 1):
        ws.cell(row=row, column=column).value = None
    if remarks.strip():
        ws.cell(row=start_row, column=column, value=remarks.strip())
        ws.cell(row=start_row, column=column).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")


def build_export(form_type: str, sheet_name: str, rows: list[dict[str, str]], remarks: str = "") -> tuple[bytes, list[int]]:
    """Create a fresh workbook export containing only the supplied reviewed values."""
    sheet_config, _, wb, ws, overrides, header_index, date_col, data_start_row = _open_sheet_context(
        form_type, sheet_name
    )
    _clear_data_area(ws, data_start_row, date_col)
    _clear_other_configured_sheets(wb, form_type, sheet_name)

    written_rows = []
    unmatched_overall: set[str] = set()
    for i, fields in enumerate(rows):
        date_value = fields.get(sheet_config["date_field"])
        if date_value is None:
            raise KeyError(f"Row {i + 1} is missing a value for date_field '{sheet_config['date_field']}': {fields}")
        digits = re.sub(r"[^0-9]", "", str(date_value))
        if not digits:
            raise ValueError(
                f"Row {i + 1} has an unreadable Date value '{date_value}' - correct it in the table and try again."
            )
        row = _find_row_for_day(ws, date_col, int(digits), data_start_row)
        unmatched_overall.update(_write_row_fields(ws, row, overrides, header_index, sheet_config, fields))
        written_rows.append(row)

    _apply_remarks(ws, sheet_config, remarks)
    if unmatched_overall:
        raise ValueError(f"No matching Excel column for fields: {sorted(unmatched_overall)}. Matched fields were still written.")

    output = BytesIO()
    wb.save(output)
    return output.getvalue(), written_rows


def commit_extraction(form_type: str, sheet_name: str, entry_date: date, fields: dict[str, str]) -> int:
    """Writes `fields` (normalized-header -> value) into the sheet's row for entry_date.day. Returns the row number."""
    sheet_config, workbook_path, wb, ws, overrides, header_index, date_col, data_start_row = _open_sheet_context(
        form_type, sheet_name
    )
    row = _find_row_for_day(ws, date_col, entry_date.day, data_start_row)
    unmatched = _write_row_fields(ws, row, overrides, header_index, sheet_config, fields)

    wb.save(workbook_path)
    if unmatched:
        raise ValueError(f"No matching Excel column for fields: {unmatched}. Row {row} was still written for matched fields.")
    return row


def commit_rows(form_type: str, sheet_name: str, rows: list[dict[str, str]]) -> list[int]:
    """Writes multiple daily rows (e.g. from a table-shaped extraction) in one pass. Each row dict
    must include a value for the sheet's date_field (the day-of-month, e.g. '8') to locate its row."""
    sheet_config, workbook_path, wb, ws, overrides, header_index, date_col, data_start_row = _open_sheet_context(
        form_type, sheet_name
    )

    written_rows = []
    unmatched_overall: set[str] = set()
    for i, fields in enumerate(rows):
        date_value = fields.get(sheet_config["date_field"])
        if date_value is None:
            raise KeyError(f"Row {i + 1} is missing a value for date_field '{sheet_config['date_field']}': {fields}")
        digits = re.sub(r"[^0-9]", "", str(date_value))
        if not digits:
            raise ValueError(
                f"Row {i + 1} has an unreadable Date value '{date_value}' - correct it in the table and try again."
            )
        day = int(digits)
        row = _find_row_for_day(ws, date_col, day, data_start_row)
        unmatched_overall.update(_write_row_fields(ws, row, overrides, header_index, sheet_config, fields))
        written_rows.append(row)

    wb.save(workbook_path)
    if unmatched_overall:
        raise ValueError(f"No matching Excel column for fields: {sorted(unmatched_overall)}. Matched fields were still written.")
    return written_rows


def commit_remarks(form_type: str, sheet_name: str, remarks: str) -> None:
    """Writes the page-level remarks into the blank remarks area below the daily rows."""
    sheet_config = config.sheet_config_for(form_type, sheet_name)
    remarks_config = sheet_config.get("remarks")
    if not remarks_config or not remarks.strip():
        return

    workbook_path = config.master_workbook_path(form_type)
    wb = openpyxl.load_workbook(workbook_path)
    ws = wb[sheet_name]
    _apply_remarks(ws, sheet_config, remarks)
    wb.save(workbook_path)

