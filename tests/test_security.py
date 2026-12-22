"""Security, workspace isolation, read-only mode, confirmation, and safe-save tests."""

from __future__ import annotations

from pathlib import Path
from unittest.mock import patch

import pytest
from openpyxl import Workbook

from src.core.config import get_settings, reset_settings
from src.core.exceptions import (
    ConfirmationRequiredError,
    FileSizeLimitError,
    InvalidRangeError,
    ReadOnlyModeError,
    SaveFailureError,
    UnsupportedFormatError,
    WorkspaceSecurityError,
)
from src.core.security import atomic_save_workbook, resolve_workspace_path
from src.services import excel_reader, excel_writer


def test_blocks_path_traversal(workspace: Path) -> None:
    with pytest.raises(WorkspaceSecurityError):
        resolve_workspace_path("../outside.xlsx", must_exist=False)


def test_blocks_absolute_path(workspace: Path, tmp_path: Path) -> None:
    outside = tmp_path / "external.xlsx"
    with pytest.raises(WorkspaceSecurityError):
        resolve_workspace_path(str(outside), must_exist=False)


def test_blocks_backup_dir_direct_access(workspace: Path) -> None:
    with pytest.raises(WorkspaceSecurityError):
        resolve_workspace_path(".backups/secret.xlsx", must_exist=False)


def test_rejects_unsupported_extension(workspace: Path) -> None:
    with pytest.raises(UnsupportedFormatError):
        resolve_workspace_path("report.csv", must_exist=False)
    with pytest.raises(UnsupportedFormatError):
        resolve_workspace_path("legacy.xls", must_exist=False)


def test_xlsm_read_only_by_default(workspace: Path) -> None:
    xlsm_path = workspace / "macro.xlsm"
    wb = Workbook()
    wb.save(xlsm_path)
    wb.close()

    # Reading path resolution succeeds
    resolved = resolve_workspace_path("macro.xlsm", must_exist=True, for_write=False)
    assert resolved == xlsm_path.resolve()

    # Writing path resolution is blocked
    with pytest.raises(WorkspaceSecurityError):
        resolve_workspace_path("macro.xlsm", must_exist=True, for_write=True)


def test_read_only_mode_blocks_writes(
    sample_workbook: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("EXCEL_MCP_READ_ONLY", "true")
    reset_settings()

    # Read still works
    info = excel_reader.get_file_info("sales.xlsx")
    assert info["file_name"] == "sales.xlsx"

    # Writes fail
    with pytest.raises(ReadOnlyModeError):
        excel_writer.create_workbook("new.xlsx")
    with pytest.raises(ReadOnlyModeError):
        excel_writer.update_cell("sales.xlsx", "Sales", "A2", "Updated")


def test_destructive_operations_require_confirmation(sample_workbook: Path) -> None:
    with pytest.raises(ConfirmationRequiredError):
        excel_writer.delete_workbook("sales.xlsx", confirm=False)
    assert sample_workbook.exists()

    with pytest.raises(ConfirmationRequiredError):
        excel_writer.delete_sheet("sales.xlsx", "Formulas", confirm=False)

    # Confirming delete_sheet succeeds and creates a backup
    res = excel_writer.delete_sheet("sales.xlsx", "Formulas", confirm=True)
    assert res["deleted_sheet"] == "Formulas"
    assert res["backup_path"] is not None
    assert (sample_workbook.parent / res["backup_path"]).exists()


def test_atomic_save_preserves_original_on_failure(sample_workbook: Path) -> None:
    original_bytes = sample_workbook.read_bytes()
    wb = Workbook()

    with patch.object(wb, "save", side_effect=OSError("disk full")):
        with pytest.raises(SaveFailureError):
            atomic_save_workbook(wb, sample_workbook, settings=get_settings(), backup=True)

    # Original file is completely intact
    assert sample_workbook.read_bytes() == original_bytes
    # No leftover temp files
    temps = list(sample_workbook.parent.glob(".tmp_excel_*"))
    assert temps == []


def test_enforces_file_size_limit(
    sample_workbook: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("EXCEL_MCP_MAX_FILE_SIZE_MB", "0.0001")
    reset_settings()
    with pytest.raises(FileSizeLimitError):
        resolve_workspace_path("sales.xlsx", must_exist=True)


def test_enforces_max_cells_limit(
    sample_workbook: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setenv("EXCEL_MCP_MAX_CELLS", "5")
    reset_settings()
    with pytest.raises(InvalidRangeError):
        excel_reader.read_range("sales.xlsx", "Sales", cell_range="A1:F5")
