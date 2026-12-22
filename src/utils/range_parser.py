"""Excel A1 cell and range reference parsing and validation."""

from __future__ import annotations

import re

from openpyxl.utils import column_index_from_string, get_column_letter

from src.core.exceptions import InvalidRangeError

_CELL_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$")
_MAX_EXCEL_ROW = 1_048_576
_MAX_EXCEL_COL = 16_384  # XFD


def parse_cell_ref(cell_ref: str) -> tuple[int, int]:
    """Parse an A1 cell reference (e.g., 'B3') into (row, col) 1-based integers."""
    if not isinstance(cell_ref, str) or not cell_ref.strip():
        raise InvalidRangeError(
            "Cell reference must be a non-empty string in A1 notation (e.g., 'A1')."
        )

    cleaned = cell_ref.strip().upper()
    match = _CELL_RE.match(cleaned)
    if not match:
        raise InvalidRangeError(
            f"Invalid cell reference '{cell_ref}'. Expected A1 notation such as 'A1' or 'C12'."
        )

    col_str, row_str = match.groups()
    col = column_index_from_string(col_str)
    row = int(row_str)

    if row < 1 or row > _MAX_EXCEL_ROW or col < 1 or col > _MAX_EXCEL_COL:
        raise InvalidRangeError(
            f"Cell reference '{cell_ref}' is out of valid Excel bounds (A1:XFD1048576)."
        )

    return row, col


def parse_range_ref(range_ref: str) -> tuple[int, int, int, int]:
    """Parse an A1 cell or range reference into (min_col, min_row, max_col, max_row).

    Accepts single cells ('B2') or ranges ('A1:D10').
    """
    if not isinstance(range_ref, str) or not range_ref.strip():
        raise InvalidRangeError(
            "Range reference must be a non-empty string (e.g., 'A1' or 'A1:D10')."
        )

    cleaned = range_ref.strip().upper()
    if ":" in cleaned:
        parts = cleaned.split(":")
        if len(parts) != 2:
            raise InvalidRangeError(
                f"Invalid range '{range_ref}'. Expected format like 'A1:D10'."
            )
        r1, c1 = parse_cell_ref(parts[0])
        r2, c2 = parse_cell_ref(parts[1])
        if r1 > r2 or c1 > c2:
            raise InvalidRangeError(
                f"Invalid range '{range_ref}': start cell must be top-left of end cell."
            )
        return c1, r1, c2, r2

    r, c = parse_cell_ref(cleaned)
    return c, r, c, r


def format_range_ref(min_col: int, min_row: int, max_col: int, max_row: int) -> str:
    """Format 1-based bounds into an A1 range string."""
    start = f"{get_column_letter(min_col)}{min_row}"
    if min_col == max_col and min_row == max_row:
        return start
    end = f"{get_column_letter(max_col)}{max_row}"
    return f"{start}:{end}"


def validate_range_limits(
    min_col: int,
    min_row: int,
    max_col: int,
    max_row: int,
    *,
    max_cells: int,
) -> tuple[int, int, int]:
    """Validate total cells in a range against max_cells.

    Returns (num_rows, num_cols, total_cells).
    """
    num_rows = max_row - min_row + 1
    num_cols = max_col - min_col + 1
    total_cells = num_rows * num_cols

    if total_cells > max_cells:
        raise InvalidRangeError(
            f"Requested range contains {total_cells:,} cells, exceeding the limit of {max_cells:,} cells. "
            "Use a smaller range or pagination (offset/limit).",
            details={
                "rows": num_rows,
                "columns": num_cols,
                "total_cells": total_cells,
                "max_cells": max_cells,
            },
        )
    return num_rows, num_cols, total_cells
