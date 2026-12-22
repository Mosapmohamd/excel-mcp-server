"""Excel workbook, worksheet, and cell mutation service with backups and atomic saves."""

from __future__ import annotations

import shutil
from typing import Any

from openpyxl import Workbook

from src.core.config import Settings, get_settings
from src.core.exceptions import (
    FileLockedError,
    InvalidInputError,
    SaveFailureError,
    WorkbookNotFoundError,
)
from src.core.security import (
    atomic_save_workbook,
    create_backup,
    require_confirmation,
    require_write_access,
    resolve_workspace_path,
    to_workspace_relative,
)
from src.utils.file_validator import get_worksheet_or_raise, safe_load_workbook, validate_sheet_name
from src.utils.range_parser import format_range_ref, parse_cell_ref, validate_range_limits


def create_workbook(
    file_name: str,
    *,
    initial_sheets: list[str] | None = None,
    overwrite: bool = False,
    confirm: bool = False,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Create a new .xlsx workbook inside the workspace."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    path = resolve_workspace_path(
        file_name, settings=cfg, must_exist=False, check_extension=True, for_write=True
    )
    if path.suffix.lower() != ".xlsx":
        raise InvalidInputError("New workbooks must use the '.xlsx' extension.")

    if path.exists():
        if not overwrite:
            raise InvalidInputError(
                f"Workbook '{file_name}' already exists. Pass overwrite=true and confirm=true to replace it."
            )
        require_confirmation(
            confirm,
            f"overwrite existing workbook '{file_name}'",
            details={"file_name": file_name},
        )

    wb = Workbook()
    if initial_sheets:
        validated = [validate_sheet_name(s) for s in initial_sheets]
        if len(set(validated)) != len(validated):
            raise InvalidInputError("Duplicate worksheet names provided in initial_sheets.")
        wb.active.title = validated[0]
        for extra in validated[1:]:
            wb.create_sheet(title=extra)

    backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=path.exists())
    sheets = list(wb.sheetnames)
    wb.close()

    return {
        "file_name": to_workspace_relative(path, cfg),
        "sheets": sheets,
        "overwritten": bool(backup_rel),
        "backup_path": backup_rel,
    }


def copy_workbook(
    source_file: str,
    destination_file: str,
    *,
    overwrite: bool = False,
    confirm: bool = False,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Copy an existing workbook to a new path within the workspace."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    src_path = resolve_workspace_path(source_file, settings=cfg, must_exist=True)
    dst_path = resolve_workspace_path(
        destination_file, settings=cfg, must_exist=False, for_write=True
    )

    if src_path == dst_path:
        raise InvalidInputError("Source and destination paths must be different.")

    backup_rel = None
    if dst_path.exists():
        if not overwrite:
            raise InvalidInputError(
                f"Destination '{destination_file}' already exists. Pass overwrite=true and confirm=true to replace it."
            )
        require_confirmation(
            confirm,
            f"overwrite existing workbook '{destination_file}'",
            details={"destination_file": destination_file},
        )
        backup_rel = create_backup(dst_path, cfg)

    dst_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        shutil.copy2(src_path, dst_path)
    except PermissionError as exc:
        raise FileLockedError(f"Cannot copy '{source_file}': file is locked.") from exc
    except OSError as exc:
        raise SaveFailureError(f"Failed to copy '{source_file}' to '{destination_file}'.") from exc

    return {
        "source_file": to_workspace_relative(src_path, cfg),
        "destination_file": to_workspace_relative(dst_path, cfg),
        "backup_path": backup_rel,
    }


def rename_workbook(
    source_file: str,
    destination_file: str,
    *,
    overwrite: bool = False,
    confirm: bool = False,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Rename or move a workbook within the workspace."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    src_path = resolve_workspace_path(source_file, settings=cfg, must_exist=True, for_write=True)
    dst_path = resolve_workspace_path(
        destination_file, settings=cfg, must_exist=False, for_write=True
    )

    if src_path == dst_path:
        raise InvalidInputError("Source and destination paths must be different.")

    backup_rel = None
    if dst_path.exists():
        if not overwrite:
            raise InvalidInputError(
                f"Destination '{destination_file}' already exists. Pass overwrite=true and confirm=true to replace it."
            )
        require_confirmation(
            confirm,
            f"overwrite existing workbook '{destination_file}' during rename",
            details={"destination_file": destination_file},
        )
        backup_rel = create_backup(dst_path, cfg)

    dst_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        src_path.replace(dst_path)
    except PermissionError as exc:
        raise FileLockedError(
            f"Cannot rename '{source_file}': file may be open or locked."
        ) from exc
    except OSError as exc:
        raise SaveFailureError(f"Failed to rename '{source_file}'.") from exc

    return {
        "old_file_name": to_workspace_relative(src_path, cfg),
        "new_file_name": to_workspace_relative(dst_path, cfg),
        "backup_path": backup_rel,
    }


def delete_workbook(
    file_name: str,
    *,
    confirm: bool = False,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Delete a workbook from the workspace after explicit confirmation."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    rel_name = to_workspace_relative(path, cfg)

    require_confirmation(
        confirm,
        f"permanently delete workbook '{rel_name}'",
        details={"file_name": rel_name, "size_bytes": path.stat().st_size},
    )

    backup_rel = create_backup(path, cfg)
    try:
        path.unlink()
    except PermissionError as exc:
        raise FileLockedError(f"Cannot delete '{rel_name}': file is open or locked.") from exc
    except FileNotFoundError as exc:
        raise WorkbookNotFoundError(f"Workbook '{rel_name}' no longer exists.") from exc
    except OSError as exc:
        raise SaveFailureError(f"Failed to delete '{rel_name}'.") from exc

    return {
        "deleted_file": rel_name,
        "backup_path": backup_rel,
    }


def create_sheet(
    file_name: str,
    sheet_name: str,
    *,
    index: int | None = None,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Create a new worksheet inside an existing workbook."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    valid_name = validate_sheet_name(sheet_name)
    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)

    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        if valid_name in wb.sheetnames:
            raise InvalidInputError(f"Worksheet '{valid_name}' already exists in '{file_name}'.")
        wb.create_sheet(title=valid_name, index=index)
        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
        sheets = list(wb.sheetnames)
    finally:
        wb.close()

    return {
        "created_sheet": valid_name,
        "sheets": sheets,
        "backup_path": backup_rel,
    }


def rename_sheet(
    file_name: str,
    old_name: str,
    new_name: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Rename an existing worksheet."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    valid_new = validate_sheet_name(new_name)
    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)

    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        ws = get_worksheet_or_raise(wb, old_name)
        if valid_new in wb.sheetnames and valid_new != old_name:
            raise InvalidInputError(f"Worksheet '{valid_new}' already exists in '{file_name}'.")
        ws.title = valid_new
        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
        sheets = list(wb.sheetnames)
    finally:
        wb.close()

    return {
        "old_name": old_name,
        "new_name": valid_new,
        "sheets": sheets,
        "backup_path": backup_rel,
    }


def delete_sheet(
    file_name: str,
    sheet_name: str,
    *,
    confirm: bool = False,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Delete a worksheet after explicit confirmation."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        if len(wb.sheetnames) <= 1:
            raise InvalidInputError(
                "Cannot delete the only remaining worksheet in a workbook."
            )
        require_confirmation(
            confirm,
            f"delete worksheet '{sheet_name}' from '{file_name}'",
            details={
                "file_name": file_name,
                "sheet_name": sheet_name,
                "max_row": ws.max_row,
                "max_column": ws.max_column,
            },
        )
        del wb[sheet_name]
        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
        remaining = list(wb.sheetnames)
    finally:
        wb.close()

    return {
        "deleted_sheet": sheet_name,
        "remaining_sheets": remaining,
        "backup_path": backup_rel,
    }


def copy_sheet(
    file_name: str,
    source_sheet: str,
    new_sheet_name: str,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Duplicate an existing worksheet within the same workbook."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    valid_new = validate_sheet_name(new_sheet_name)
    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)

    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        src_ws = get_worksheet_or_raise(wb, source_sheet)
        if valid_new in wb.sheetnames:
            raise InvalidInputError(f"Worksheet '{valid_new}' already exists in '{file_name}'.")
        copied = wb.copy_worksheet(src_ws)
        copied.title = valid_new
        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
        sheets = list(wb.sheetnames)
    finally:
        wb.close()

    return {
        "source_sheet": source_sheet,
        "new_sheet_name": valid_new,
        "sheets": sheets,
        "backup_path": backup_rel,
    }


def write_range(
    file_name: str,
    sheet_name: str,
    start_cell: str,
    values: list[list[Any]],
    *,
    create_sheet_if_missing: bool = False,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Write a 2D array of values starting at start_cell."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    if not values or not isinstance(values, list) or not all(isinstance(r, list) for r in values):
        raise InvalidInputError("values must be a non-empty 2D list of rows (e.g., [[1, 2], [3, 4]]).")

    start_row, start_col = parse_cell_ref(start_cell)
    num_rows = len(values)
    num_cols = max((len(r) for r in values), default=0)
    if num_cols == 0:
        raise InvalidInputError("values rows cannot all be empty.")

    end_row = start_row + num_rows - 1
    end_col = start_col + num_cols - 1
    validate_range_limits(start_col, start_row, end_col, end_row, max_cells=cfg.max_cells)

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        elif create_sheet_if_missing:
            valid_name = validate_sheet_name(sheet_name)
            ws = wb.create_sheet(title=valid_name)
        else:
            ws = get_worksheet_or_raise(wb, sheet_name)

        cells_written = 0
        for r_offset, row_vals in enumerate(values):
            for c_offset, val in enumerate(row_vals):
                ws.cell(row=start_row + r_offset, column=start_col + c_offset, value=val)
                cells_written += 1

        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
    finally:
        wb.close()

    return {
        "affected_range": format_range_ref(start_col, start_row, end_col, end_row),
        "rows_written": num_rows,
        "columns_written": num_cols,
        "cells_written": cells_written,
        "backup_path": backup_rel,
    }


def update_cell(
    file_name: str,
    sheet_name: str,
    cell: str,
    value: Any,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Update a single cell's value and return previous and new values."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    row, col = parse_cell_ref(cell)
    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        old_val = ws.cell(row=row, column=col).value
        ws.cell(row=row, column=col, value=value)
        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
    finally:
        wb.close()

    return {
        "cell": cell.strip().upper(),
        "previous_value": old_val,
        "new_value": value,
        "backup_path": backup_rel,
    }


def append_rows(
    file_name: str,
    sheet_name: str,
    rows: list[list[Any]],
    *,
    create_sheet_if_missing: bool = False,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Append one or more rows to the bottom of a worksheet."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    if not rows or not isinstance(rows, list) or not all(isinstance(r, list) for r in rows):
        raise InvalidInputError("rows must be a non-empty 2D list of rows.")

    num_cols = max((len(r) for r in rows), default=0)
    if num_cols == 0:
        raise InvalidInputError("rows cannot all be empty.")
    if len(rows) * num_cols > cfg.max_cells:
        raise InvalidInputError(
            f"Appending {len(rows) * num_cols:,} cells exceeds max_cells limit ({cfg.max_cells:,})."
        )

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        elif create_sheet_if_missing:
            valid_name = validate_sheet_name(sheet_name)
            ws = wb.create_sheet(title=valid_name)
        else:
            ws = get_worksheet_or_raise(wb, sheet_name)

        is_empty = ws.max_row == 1 and ws.max_column == 1 and ws.cell(1, 1).value is None
        start_row = 1 if is_empty else ws.max_row + 1

        for r_offset, row_vals in enumerate(rows):
            for c_offset, val in enumerate(row_vals):
                ws.cell(row=start_row + r_offset, column=1 + c_offset, value=val)

        end_row = start_row + len(rows) - 1
        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
    finally:
        wb.close()

    return {
        "affected_range": format_range_ref(1, start_row, num_cols, end_row),
        "rows_appended": len(rows),
        "start_row": start_row,
        "end_row": end_row,
        "backup_path": backup_rel,
    }
