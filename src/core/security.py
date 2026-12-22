"""Workspace security, confirmation guards, backups, and atomic file saves."""

from __future__ import annotations

import logging
import os
import shutil
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from openpyxl import Workbook

from src.core.config import Settings, get_settings
from src.core.exceptions import (
    ConfirmationRequiredError,
    FileLockedError,
    FileSizeLimitError,
    InvalidInputError,
    ReadOnlyModeError,
    SaveFailureError,
    UnsupportedFormatError,
    WorkbookNotFoundError,
    WorkspaceSecurityError,
)

logger = logging.getLogger(__name__)

SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm"}


def resolve_workspace_path(
    file_name: str,
    *,
    settings: Settings | None = None,
    must_exist: bool = True,
    check_extension: bool = True,
    for_write: bool = False,
) -> Path:
    """Resolve and validate a relative path strictly inside the configured workspace.

    Blocks absolute paths outside workspace, '..' traversal, symlink escapes,
    access to internal backup directories, unsupported extensions, and oversized files.
    """
    cfg = settings or get_settings()
    workspace = cfg.ensure_workspace()

    if not file_name or not isinstance(file_name, str) or not file_name.strip():
        raise InvalidInputError("File name must be a non-empty string.")

    cleaned = file_name.strip()
    raw_path = Path(cleaned)

    # Reject absolute paths outright to enforce relative workspace addressing (NFR-001/002)
    if raw_path.is_absolute():
        raise WorkspaceSecurityError(
            "Absolute file paths are not permitted. Provide a path relative to the workspace."
        )

    candidate = (workspace / raw_path).resolve()

    # Ensure resolved path is strictly inside workspace (also defeats symlink escapes)
    try:
        candidate.relative_to(workspace)
    except ValueError as exc:
        raise WorkspaceSecurityError(
            "Access denied: requested path resolves outside the configured workspace."
        ) from exc

    if candidate == workspace:
        raise InvalidInputError("Path must refer to a file, not the workspace root directory.")

    # Block direct access to internal backup directory
    backup_dir = cfg.resolved_backup_dir
    try:
        candidate.relative_to(backup_dir)
        raise WorkspaceSecurityError(
            "Access denied: internal backup directory cannot be accessed directly."
        )
    except ValueError:
        pass

    if check_extension:
        ext = candidate.suffix.lower()
        if ext not in SUPPORTED_EXTENSIONS:
            allowed = ".xlsx, .xlsm" if cfg.allow_xlsm else ".xlsx"
            raise UnsupportedFormatError(
                f"Unsupported file format '{ext or '(none)'}'. Supported formats: {allowed}.",
                details={"supported_formats": sorted(SUPPORTED_EXTENSIONS if cfg.allow_xlsm else {".xlsx"})},
            )
        if ext == ".xlsm":
            if not cfg.allow_xlsm:
                raise UnsupportedFormatError(
                    "Macro-enabled workbooks (.xlsm) are disabled in server configuration. "
                    "Supported format: .xlsx.",
                    details={"supported_formats": [".xlsx"]},
                )
            if for_write and cfg.xlsm_read_only:
                raise WorkspaceSecurityError(
                    "Modifying .xlsm files is disabled by default to prevent macro loss. "
                    "Only .xlsx files can be modified.",
                    details={"file_extension": ".xlsm"},
                )

    if must_exist:
        if not candidate.exists():
            raise WorkbookNotFoundError(
                f"Workbook '{cleaned}' was not found in the workspace.",
                details={"file_name": cleaned},
            )
        if not candidate.is_file():
            raise InvalidInputError(f"Path '{cleaned}' is not a regular file.")

        size_bytes = candidate.stat().st_size
        if size_bytes > cfg.max_file_size_bytes:
            raise FileSizeLimitError(
                f"File '{cleaned}' exceeds the maximum allowed size of {cfg.max_file_size_mb} MB.",
                details={
                    "file_size_bytes": size_bytes,
                    "max_file_size_bytes": cfg.max_file_size_bytes,
                },
            )

    return candidate


def to_workspace_relative(path: Path, settings: Settings | None = None) -> str:
    """Convert a resolved path inside workspace to a normalized forward-slash relative path."""
    cfg = settings or get_settings()
    return path.resolve().relative_to(cfg.workspace_dir.resolve()).as_posix()


def require_write_access(settings: Settings | None = None) -> None:
    """Enforce read-only mode before any mutating operation."""
    cfg = settings or get_settings()
    if cfg.read_only:
        raise ReadOnlyModeError(
            "Server is running in read-only mode. Write and delete operations are disabled."
        )


def require_confirmation(
    confirm: bool,
    action: str,
    *,
    details: dict[str, Any] | None = None,
) -> None:
    """Require explicit confirmation for destructive or high-impact actions."""
    if not confirm:
        raise ConfirmationRequiredError(
            f"Confirmation required to {action}. Re-run this tool with confirm=true to proceed.",
            details=details or {},
        )


def create_backup(target_path: Path, settings: Settings | None = None) -> str | None:
    """Create a timestamped backup copy of target_path before modification.

    Returns the relative backup path (within workspace) if created, else None.
    """
    cfg = settings or get_settings()
    if not cfg.enable_backups or not target_path.exists():
        return None

    backup_root = cfg.resolved_backup_dir
    backup_root.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    rel = target_path.resolve().relative_to(cfg.workspace_dir.resolve())
    safe_stem = "_".join(rel.with_suffix("").parts)
    backup_name = f"{safe_stem}_{timestamp}{target_path.suffix}"
    backup_path = backup_root / backup_name

    # Ensure uniqueness if multiple backups happen within the same second
    counter = 1
    while backup_path.exists():
        backup_path = backup_root / f"{safe_stem}_{timestamp}_{counter}{target_path.suffix}"
        counter += 1

    try:
        shutil.copy2(target_path, backup_path)
    except PermissionError as exc:
        raise FileLockedError(
            f"Cannot create backup for '{rel.as_posix()}': file is locked or permission denied."
        ) from exc
    except OSError as exc:
        raise SaveFailureError(
            f"Failed to create backup before modifying '{rel.as_posix()}'."
        ) from exc

    logger.info("Created backup '%s'", backup_path.name)
    return backup_path.relative_to(cfg.workspace_dir.resolve()).as_posix()


def atomic_save_workbook(
    wb: Workbook,
    target_path: Path,
    *,
    settings: Settings | None = None,
    backup: bool = True,
) -> str | None:
    """Safely save an openpyxl Workbook using a temp file + atomic replace.

    Creates a backup first when requested and target_path already exists.
    Never leaves a partially written file on failure.
    Returns backup relative path if created, else None.
    """
    cfg = settings or get_settings()
    require_write_access(cfg)

    target_path.parent.mkdir(parents=True, exist_ok=True)
    backup_rel = create_backup(target_path, cfg) if backup and target_path.exists() else None

    tmp_fd, tmp_name = tempfile.mkstemp(
        prefix=".tmp_excel_",
        suffix=target_path.suffix or ".xlsx",
        dir=str(target_path.parent),
    )
    os.close(tmp_fd)
    tmp_path = Path(tmp_name)

    try:
        wb.save(tmp_path)
        os.replace(tmp_path, target_path)
    except PermissionError as exc:
        _cleanup_temp(tmp_path)
        raise FileLockedError(
            f"Could not save '{target_path.name}': the file may be open or locked by another program."
        ) from exc
    except OSError as exc:
        _cleanup_temp(tmp_path)
        raise SaveFailureError(
            f"Failed to save workbook '{target_path.name}'. Original file was preserved."
        ) from exc
    except Exception as exc:
        _cleanup_temp(tmp_path)
        raise SaveFailureError(
            f"Unexpected error while saving '{target_path.name}'. Original file was preserved."
        ) from exc

    return backup_rel


def _cleanup_temp(path: Path) -> None:
    try:
        if path.exists():
            path.unlink()
    except OSError:
        pass
