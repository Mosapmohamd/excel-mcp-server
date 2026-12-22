"""Excel reading, metadata inspection, bounded range reading, and search service."""

from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from openpyxl.utils import get_column_letter

from src.core.config import Settings, get_settings
from src.core.exceptions import InvalidInputError, WorkspaceSecurityError
from src.core.security import SUPPORTED_EXTENSIONS, resolve_workspace_path, to_workspace_relative
from src.utils.file_validator import get_worksheet_or_raise, safe_load_workbook
from src.utils.range_parser import format_range_ref, parse_range_ref, validate_range_limits


def _is_formula(value: Any) -> bool:
    return isinstance(value, str) and value.startswith("=")


def list_excel_files(
    *,
    subdirectory: str | None = None,
    recursive: bool = True,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """List supported Excel files inside the configured workspace."""
    cfg = settings or get_settings()
    workspace = cfg.ensure_workspace()
    backup_dir = cfg.resolved_backup_dir

    if subdirectory:
        raw_sub = Path(subdirectory.strip())
        if raw_sub.is_absolute():
            raise WorkspaceSecurityError("Absolute paths are not permitted for subdirectory.")
        search_root = (workspace / raw_sub).resolve()
        try:
            search_root.relative_to(workspace)
        except ValueError as exc:
            raise WorkspaceSecurityError(
                "Requested subdirectory resolves outside the configured workspace."
            ) from exc
        if not search_root.exists() or not search_root.is_dir():
            raise InvalidInputError(f"Subdirectory '{subdirectory}' does not exist in workspace.")
    else:
        search_root = workspace

    allowed_exts = SUPPORTED_EXTENSIONS if cfg.allow_xlsm else {".xlsx"}
    iterator = search_root.rglob("*") if recursive else search_root.glob("*")

    files: list[dict[str, Any]] = []
    for path in sorted(iterator):
        if not path.is_file():
            continue
        resolved = path.resolve()
        # Skip internal backup directory and temporary files
        try:
            resolved.relative_to(backup_dir)
            continue
        except ValueError:
            pass
        if resolved.name.startswith(".tmp_excel_") or resolved.name.startswith("~$"):
            continue
        if resolved.suffix.lower() not in allowed_exts:
            continue

        stat = resolved.stat()
        files.append(
            {
                "file_name": to_workspace_relative(resolved, cfg),
                "name": resolved.name,
                "extension": resolved.suffix.lower(),
                "size_bytes": stat.st_size,
                "size_kb": round(stat.st_size / 1024, 2),
                "modified_at": datetime.fromtimestamp(stat.st_mtime, tz=timezone.utc).isoformat(),
                "macro_enabled": resolved.suffix.lower() == ".xlsm",
            }
        )

    return {
        "files": files,
        "count": len(files),
        "workspace_subdirectory": subdirectory or ".",
    }


def get_file_info(
    file_name: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Retrieve workbook metadata including size, modified time, and worksheet summaries."""
    cfg = settings or get_settings()
    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True)
    rel_name = to_workspace_relative(path, cfg)
    stat = path.stat()

    wb = safe_load_workbook(path, read_only=True, data_only=False)
    try:
        sheets_info: list[dict[str, Any]] = []
        for sname in wb.sheetnames:
            ws = wb[sname]
            max_row = ws.max_row or 0
            max_col = ws.max_column or 0
            sheets_info.append(
                {
                    "name": sname,
                    "max_row": max_row,
                    "max_column": max_col,
                    "used_range": (
                        format_range_ref(1, 1, max_col, max_row)
                        if max_row > 0 and max_col > 0
                        else None
                    ),
                }
            )
        active_sheet = wb.active.title if wb.active else (wb.sheetnames[0] if wb.sheetnames else None)
    finally:
        wb.close()

    return {
        "file_name": rel_name,
        "name": path.name,
        "extension": path.suffix.lower(),
        "size_bytes": stat.st_size,
        "size_kb": round(stat.st_size / 1024, 2),
        "modified_at": datetime.fromtimestamp(stat.st_mtime, tz=timezone.utc).isoformat(),
        "macro_enabled": path.suffix.lower() == ".xlsm",
        "read_only_file": path.suffix.lower() == ".xlsm" and cfg.xlsm_read_only,
        "sheet_count": len(sheets_info),
        "active_sheet": active_sheet,
        "sheets": sheets_info,
    }


def list_sheets(
    file_name: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """List all worksheet names in a workbook."""
    cfg = settings or get_settings()
    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True)
    wb = safe_load_workbook(path, read_only=True, data_only=False)
    try:
        names = list(wb.sheetnames)
        active = wb.active.title if wb.active else (names[0] if names else None)
    finally:
        wb.close()

    return {
        "sheets": names,
        "count": len(names),
        "active_sheet": active,
    }


def get_sheet_dimensions(
    file_name: str,
    sheet_name: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Retrieve exact dimensions and used range of a worksheet."""
    cfg = settings or get_settings()
    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        if ws.max_row == 1 and ws.max_column == 1 and ws.cell(1, 1).value is None:
            return {
                "sheet_name": sheet_name,
                "min_row": 0,
                "max_row": 0,
                "min_column": 0,
                "max_column": 0,
                "row_count": 0,
                "column_count": 0,
                "used_range": None,
                "is_empty": True,
            }

        min_row = ws.min_row
        max_row = ws.max_row
        min_col = ws.min_column
        max_col = ws.max_column
        return {
            "sheet_name": sheet_name,
            "min_row": min_row,
            "max_row": max_row,
            "min_column": min_col,
            "max_column": max_col,
            "row_count": max_row - min_row + 1,
            "column_count": max_col - min_col + 1,
            "used_range": format_range_ref(min_col, min_row, max_col, max_row),
            "is_empty": False,
        }
    finally:
        wb.close()


def read_range(
    file_name: str,
    sheet_name: str,
    *,
    cell_range: str | None = None,
    include_formulas: bool = False,
    offset: int = 0,
    limit: int | None = None,
    settings: Settings | None = None,
) -> tuple[list[list[Any]], dict[str, Any]]:
    """Read a cell or range with bounded pagination and explicit formula status reporting."""
    cfg = settings or get_settings()
    if offset < 0:
        raise InvalidInputError("offset must be >= 0.")
    effective_limit = cfg.max_rows if limit is None else limit
    if effective_limit < 1:
        raise InvalidInputError("limit must be >= 1.")

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True)
    wb_formula = safe_load_workbook(path, read_only=True, data_only=False)
    try:
        ws_f = get_worksheet_or_raise(wb_formula, sheet_name)

        if cell_range:
            min_col, min_row, max_col, max_row = parse_range_ref(cell_range)
        else:
            if not ws_f.max_row or not ws_f.max_column:
                return [], {
                    "range": None,
                    "rows_count": 0,
                    "columns_count": 0,
                    "total_rows": 0,
                    "offset": offset,
                    "limit": effective_limit,
                    "has_more": False,
                    "has_formulas": False,
                    "formula_status": "none",
                }
            min_col, min_row = 1, 1
            max_col, max_row = ws_f.max_column, ws_f.max_row

        total_rows = max_row - min_row + 1
        page_start_row = min_row + offset
        if page_start_row > max_row:
            return [], {
                "range": format_range_ref(min_col, min_row, max_col, max_row),
                "rows_count": 0,
                "columns_count": max_col - min_col + 1,
                "total_rows": total_rows,
                "offset": offset,
                "limit": effective_limit,
                "has_more": False,
                "has_formulas": False,
                "formula_status": "none",
            }

        page_end_row = min(max_row, page_start_row + effective_limit - 1)
        num_rows, num_cols, _ = validate_range_limits(
            min_col, page_start_row, max_col, page_end_row, max_cells=cfg.max_cells
        )

        raw_rows: list[list[Any]] = []
        formula_coords: list[tuple[int, int]] = []
        for r_idx, row in enumerate(
            ws_f.iter_rows(
                min_row=page_start_row,
                max_row=page_end_row,
                min_col=min_col,
                max_col=max_col,
                values_only=True,
            )
        ):
            row_list = list(row)
            # Pad short trailing rows in read_only mode
            if len(row_list) < num_cols:
                row_list.extend([None] * (num_cols - len(row_list)))
            for c_idx, val in enumerate(row_list):
                if _is_formula(val):
                    formula_coords.append((r_idx, c_idx))
            raw_rows.append(row_list)
    finally:
        wb_formula.close()

    # Only perform a second read (data_only=True) if formula cells were encountered (NFR-015)
    cached_count = 0
    unavailable_count = 0
    formula_cells_meta: list[dict[str, Any]] = []
    output_rows: list[list[Any]] = raw_rows

    if formula_coords:
        wb_val = safe_load_workbook(path, read_only=True, data_only=True)
        try:
            ws_v = get_worksheet_or_raise(wb_val, sheet_name)
            cached_rows: list[list[Any]] = []
            for row in ws_v.iter_rows(
                min_row=page_start_row,
                max_row=page_end_row,
                min_col=min_col,
                max_col=max_col,
                values_only=True,
            ):
                r_list = list(row)
                if len(r_list) < num_cols:
                    r_list.extend([None] * (num_cols - len(r_list)))
                cached_rows.append(r_list)
        finally:
            wb_val.close()

        output_rows = [list(r) for r in raw_rows]
        for r_idx, c_idx in formula_coords:
            expr = raw_rows[r_idx][c_idx]
            cached_val = cached_rows[r_idx][c_idx] if r_idx < len(cached_rows) else None
            status = "cached" if cached_val is not None else "unavailable"
            if status == "cached":
                cached_count += 1
            else:
                unavailable_count += 1

            coord = f"{get_column_letter(min_col + c_idx)}{page_start_row + r_idx}"
            if len(formula_cells_meta) < 50:
                formula_cells_meta.append(
                    {
                        "cell": coord,
                        "formula": expr,
                        "cached_value": cached_val,
                        "status": status,
                    }
                )
            if not include_formulas:
                output_rows[r_idx][c_idx] = cached_val

    if not formula_coords:
        overall_formula_status = "none"
    elif unavailable_count == 0:
        overall_formula_status = "cached"
    elif cached_count == 0:
        overall_formula_status = "unavailable"
    else:
        overall_formula_status = "mixed_cached_and_unavailable"

    metadata: dict[str, Any] = {
        "range": format_range_ref(min_col, page_start_row, max_col, page_end_row),
        "requested_range": format_range_ref(min_col, min_row, max_col, max_row),
        "rows_count": len(output_rows),
        "columns_count": num_cols,
        "total_rows": total_rows,
        "offset": offset,
        "limit": effective_limit,
        "has_more": page_end_row < max_row,
        "has_formulas": bool(formula_coords),
        "formula_status": overall_formula_status,
        "formula_summary": {
            "total_formulas": len(formula_coords),
            "cached_count": cached_count,
            "unavailable_count": unavailable_count,
            "note": (
                "Formula values shown are cached values saved by Excel, not freshly recalculated."
                if formula_coords and not include_formulas
                else (
                    "Formula expressions returned directly."
                    if formula_coords and include_formulas
                    else None
                )
            ),
            "sample_formulas": formula_cells_meta,
        },
    }
    return output_rows, metadata


def find_data(
    file_name: str,
    sheet_name: str,
    query: str,
    *,
    case_sensitive: bool = False,
    exact_match: bool = False,
    cell_range: str | None = None,
    max_results: int = 100,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Search for matching values in a worksheet or cell range."""
    cfg = settings or get_settings()
    if query is None or str(query) == "":
        raise InvalidInputError("Search query must be non-empty.")
    if max_results < 1:
        raise InvalidInputError("max_results must be >= 1.")

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True)
    needle = str(query) if case_sensitive else str(query).lower()

    wb = safe_load_workbook(path, read_only=True, data_only=True)
    matches: list[dict[str, Any]] = []
    truncated = False
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        if cell_range:
            min_col, min_row, max_col, max_row = parse_range_ref(cell_range)
        else:
            if not ws.max_row or not ws.max_column:
                return {"matches": [], "match_count": 0, "truncated": False}
            min_col, min_row, max_col, max_row = 1, 1, ws.max_column, ws.max_row

        for r_offset, row in enumerate(
            ws.iter_rows(
                min_row=min_row,
                max_row=max_row,
                min_col=min_col,
                max_col=max_col,
                values_only=True,
            )
        ):
            cur_row = min_row + r_offset
            for c_offset, val in enumerate(row):
                if val is None:
                    continue
                text = str(val)
                haystack = text if case_sensitive else text.lower()
                matched = (haystack == needle) if exact_match else (needle in haystack)
                if matched:
                    if len(matches) >= max_results:
                        truncated = True
                        break
                    cur_col = min_col + c_offset
                    matches.append(
                        {
                            "cell": f"{get_column_letter(cur_col)}{cur_row}",
                            "row": cur_row,
                            "column": cur_col,
                            "value": val,
                        }
                    )
            if truncated:
                break
    finally:
        wb.close()

    return {
        "matches": matches,
        "match_count": len(matches),
        "truncated": truncated,
    }
