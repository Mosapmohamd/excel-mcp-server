"""Formula writing, optional LibreOffice recalculation, and direct numerical calculation service."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

import numpy as np
from openpyxl.utils import get_column_letter

from src.core.config import Settings, get_settings
from src.core.exceptions import InvalidInputError
from src.core.security import atomic_save_workbook, require_write_access, resolve_workspace_path
from src.utils.file_validator import get_worksheet_or_raise, safe_load_workbook
from src.utils.range_parser import format_range_ref, parse_range_ref, validate_range_limits


def _try_libreoffice_recalculate(target_path: Path, cfg: Settings) -> tuple[bool, str]:
    """Optionally recalculate formulas via LibreOffice headless mode if enabled & installed."""
    if not cfg.enable_libreoffice:
        return False, "LibreOffice recalculation is disabled in configuration."

    soffice = shutil.which(cfg.libreoffice_path)
    if not soffice:
        return False, f"LibreOffice executable '{cfg.libreoffice_path}' was not found on PATH."

    with tempfile.TemporaryDirectory(prefix="excel_mcp_lo_") as tmp_dir:
        try:
            proc = subprocess.run(
                [
                    soffice,
                    "--headless",
                    "--convert-to",
                    "xlsx",
                    "--outdir",
                    tmp_dir,
                    str(target_path),
                ],
                capture_output=True,
                text=True,
                timeout=60,
                check=False,
            )
        except subprocess.TimeoutExpired:
            return False, "LibreOffice recalculation timed out after 60 seconds."
        except OSError as exc:
            return False, f"Failed to launch LibreOffice: {exc}"

        converted = Path(tmp_dir) / f"{target_path.stem}.xlsx"
        if proc.returncode != 0 or not converted.exists():
            return False, "LibreOffice conversion did not produce a recalculated workbook."

        shutil.copy2(converted, target_path)
        return True, "Formulas recalculated using LibreOffice."


def apply_formula(
    file_name: str,
    sheet_name: str,
    target: str,
    formula: str,
    *,
    recalculate: bool = False,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Write an Excel formula into a single cell or range.

    Explicitly reports formula_status ('calculated' only if LibreOffice ran,
    otherwise 'unavailable') so uncalculated formulas are never misrepresented.
    """
    cfg = settings or get_settings()
    require_write_access(cfg)

    if not isinstance(formula, str) or not formula.strip():
        raise InvalidInputError("Formula must be a non-empty string (e.g., '=SUM(A1:A10)').")

    expr = formula.strip()
    if not expr.startswith("="):
        expr = f"={expr}"

    min_col, min_row, max_col, max_row = parse_range_ref(target)
    _, _, total_cells = validate_range_limits(
        min_col, min_row, max_col, max_row, max_cells=cfg.max_cells
    )

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                ws.cell(row=r, column=c, value=expr)

        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
    finally:
        wb.close()

    formula_status = "unavailable"
    recalc_note = (
        "Formula written to workbook. openpyxl does not calculate formulas; "
        "open the workbook in Excel or enable LibreOffice recalculation to evaluate."
    )
    calculated_values: list[dict[str, Any]] | None = None

    if recalculate:
        ok, msg = _try_libreoffice_recalculate(path, cfg)
        recalc_note = msg
        if ok:
            formula_status = "calculated"
            wb_val = safe_load_workbook(path, read_only=True, data_only=True)
            try:
                ws_v = get_worksheet_or_raise(wb_val, sheet_name)
                calculated_values = []
                for r in range(min_row, max_row + 1):
                    for c in range(min_col, max_col + 1):
                        calculated_values.append(
                            {
                                "cell": f"{get_column_letter(c)}{r}",
                                "value": ws_v.cell(row=r, column=c).value,
                            }
                        )
            finally:
                wb_val.close()

    return {
        "affected_range": format_range_ref(min_col, min_row, max_col, max_row),
        "cells_updated": total_cells,
        "formula": expr,
        "formula_status": formula_status,
        "recalculation_note": recalc_note,
        "calculated_values": calculated_values,
        "backup_path": backup_rel,
    }


def _collect_range_values(
    file_name: str,
    sheet_name: str,
    cell_range: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Read values and formula status for a cell range to support direct Python calculations."""
    cfg = settings or get_settings()
    min_col, min_row, max_col, max_row = parse_range_ref(cell_range)
    _, _, total_cells = validate_range_limits(
        min_col, min_row, max_col, max_row, max_cells=cfg.max_cells
    )

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True)
    wb_f = safe_load_workbook(path, read_only=True, data_only=False)
    formula_positions: set[tuple[int, int]] = set()
    raw_values: list[list[Any]] = []
    try:
        ws_f = get_worksheet_or_raise(wb_f, sheet_name)
        for r_idx, row in enumerate(
            ws_f.iter_rows(
                min_row=min_row,
                max_row=max_row,
                min_col=min_col,
                max_col=max_col,
                values_only=True,
            )
        ):
            r_list = list(row)
            for c_idx, val in enumerate(r_list):
                if isinstance(val, str) and val.startswith("="):
                    formula_positions.add((r_idx, c_idx))
            raw_values.append(r_list)
    finally:
        wb_f.close()

    # Load cached values only if formulas exist
    values_grid = raw_values
    cached_formulas = 0
    unavailable_formulas = 0
    if formula_positions:
        wb_v = safe_load_workbook(path, read_only=True, data_only=True)
        try:
            ws_v = get_worksheet_or_raise(wb_v, sheet_name)
            values_grid = [
                list(row)
                for row in ws_v.iter_rows(
                    min_row=min_row,
                    max_row=max_row,
                    min_col=min_col,
                    max_col=max_col,
                    values_only=True,
                )
            ]
        finally:
            wb_v.close()

        for r_idx, c_idx in formula_positions:
            v = values_grid[r_idx][c_idx] if r_idx < len(values_grid) and c_idx < len(values_grid[r_idx]) else None
            if v is None:
                unavailable_formulas += 1
            else:
                cached_formulas += 1

    numeric_values: list[float] = []
    non_empty_count = 0
    blank_count = 0
    non_numeric_count = 0

    for row in values_grid:
        for val in row:
            if val is None or (isinstance(val, str) and val == ""):
                blank_count += 1
            else:
                non_empty_count += 1
                if isinstance(val, bool):
                    non_numeric_count += 1
                elif isinstance(val, (int, float)):
                    numeric_values.append(float(val))
                else:
                    non_numeric_count += 1

    if not formula_positions:
        formula_status = "none"
    elif unavailable_formulas == 0:
        formula_status = "cached"
    elif cached_formulas == 0:
        formula_status = "unavailable"
    else:
        formula_status = "mixed_cached_and_unavailable"

    return {
        "range": format_range_ref(min_col, min_row, max_col, max_row),
        "total_cells": total_cells,
        "numeric_values": numeric_values,
        "numeric_count": len(numeric_values),
        "non_empty_count": non_empty_count,
        "blank_count": blank_count,
        "non_numeric_count": non_numeric_count,
        "formula_count": len(formula_positions),
        "cached_formulas": cached_formulas,
        "unavailable_formulas": unavailable_formulas,
        "formula_status": formula_status,
    }


def _formula_warning(info: dict[str, Any]) -> str | None:
    if info["unavailable_formulas"] > 0:
        return (
            f"{info['unavailable_formulas']} formula cell(s) had no cached value and were excluded. "
            "Open the workbook in Excel or enable LibreOffice recalculation to populate cached results."
        )
    if info["cached_formulas"] > 0:
        return (
            f"{info['cached_formulas']} formula cell(s) used cached values saved in the workbook "
            "(not freshly recalculated)."
        )
    return None


def calculate_sum(
    file_name: str,
    sheet_name: str,
    cell_range: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Calculate the sum of numeric values in a cell range."""
    info = _collect_range_values(file_name, sheet_name, cell_range, settings=settings)
    nums = info["numeric_values"]
    result = float(np.sum(nums)) if nums else 0.0
    return {
        "range": info["range"],
        "sum": result,
        "numeric_count": info["numeric_count"],
        "non_numeric_ignored": info["non_numeric_count"],
        "blank_cells": info["blank_count"],
        "formula_status": info["formula_status"],
        "unavailable_formulas": info["unavailable_formulas"],
        "warning": _formula_warning(info),
    }


def calculate_average(
    file_name: str,
    sheet_name: str,
    cell_range: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Calculate the arithmetic mean of numeric values in a cell range."""
    info = _collect_range_values(file_name, sheet_name, cell_range, settings=settings)
    nums = info["numeric_values"]
    avg = float(np.mean(nums)) if nums else None
    return {
        "range": info["range"],
        "average": avg,
        "numeric_count": info["numeric_count"],
        "non_numeric_ignored": info["non_numeric_count"],
        "blank_cells": info["blank_count"],
        "formula_status": info["formula_status"],
        "unavailable_formulas": info["unavailable_formulas"],
        "warning": _formula_warning(info),
    }


def calculate_min_max(
    file_name: str,
    sheet_name: str,
    cell_range: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Calculate the minimum and maximum numeric values in a cell range."""
    info = _collect_range_values(file_name, sheet_name, cell_range, settings=settings)
    nums = info["numeric_values"]
    return {
        "range": info["range"],
        "min": float(np.min(nums)) if nums else None,
        "max": float(np.max(nums)) if nums else None,
        "numeric_count": info["numeric_count"],
        "non_numeric_ignored": info["non_numeric_count"],
        "blank_cells": info["blank_count"],
        "formula_status": info["formula_status"],
        "unavailable_formulas": info["unavailable_formulas"],
        "warning": _formula_warning(info),
    }


def count_values(
    file_name: str,
    sheet_name: str,
    cell_range: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Count total, non-empty, numeric, text/other, and blank cells in a range."""
    info = _collect_range_values(file_name, sheet_name, cell_range, settings=settings)
    return {
        "range": info["range"],
        "total_cells": info["total_cells"],
        "non_empty_count": info["non_empty_count"],
        "numeric_count": info["numeric_count"],
        "non_numeric_count": info["non_numeric_count"],
        "blank_count": info["blank_count"],
        "formula_count": info["formula_count"],
        "formula_status": info["formula_status"],
        "unavailable_formulas": info["unavailable_formulas"],
        "warning": _formula_warning(info),
    }
