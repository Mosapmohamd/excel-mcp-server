"""Tests for file management and worksheet management operations."""

from __future__ import annotations

from pathlib import Path

import pytest

from src.core.exceptions import InvalidInputError, WorkbookNotFoundError, WorksheetNotFoundError
from src.services import excel_reader, excel_writer


def test_file_lifecycle(workspace: Path) -> None:
    # Create
    created = excel_writer.create_workbook("reports/q1.xlsx", initial_sheets=["Summary", "Raw"])
    assert created["file_name"] == "reports/q1.xlsx"
    assert created["sheets"] == ["Summary", "Raw"]

    # List
    listed = excel_reader.list_excel_files()
    assert listed["count"] == 1
    assert listed["files"][0]["file_name"] == "reports/q1.xlsx"

    # Info
    info = excel_reader.get_file_info("reports/q1.xlsx")
    assert info["sheet_count"] == 2

    # Copy
    copied = excel_writer.copy_workbook("reports/q1.xlsx", "reports/q1_copy.xlsx")
    assert copied["destination_file"] == "reports/q1_copy.xlsx"

    # Rename
    renamed = excel_writer.rename_workbook("reports/q1_copy.xlsx", "reports/q1_renamed.xlsx")
    assert renamed["new_file_name"] == "reports/q1_renamed.xlsx"

    # Delete with confirmation
    deleted = excel_writer.delete_workbook("reports/q1_renamed.xlsx", confirm=True)
    assert deleted["deleted_file"] == "reports/q1_renamed.xlsx"
    assert not (workspace / "reports/q1_renamed.xlsx").exists()

    with pytest.raises(WorkbookNotFoundError):
        excel_reader.get_file_info("reports/q1_renamed.xlsx")


def test_worksheet_lifecycle(sample_workbook: Path) -> None:
    sheets = excel_reader.list_sheets("sales.xlsx")
    assert sheets["sheets"] == ["Sales", "Formulas"]

    # Create
    excel_writer.create_sheet("sales.xlsx", "Archive")
    assert "Archive" in excel_reader.list_sheets("sales.xlsx")["sheets"]

    # Invalid sheet name
    with pytest.raises(InvalidInputError):
        excel_writer.create_sheet("sales.xlsx", "Bad:Name")

    # Rename
    excel_writer.rename_sheet("sales.xlsx", "Archive", "Archive2026")
    assert "Archive2026" in excel_reader.list_sheets("sales.xlsx")["sheets"]

    # Copy
    excel_writer.copy_sheet("sales.xlsx", "Sales", "SalesCopy")
    assert "SalesCopy" in excel_reader.list_sheets("sales.xlsx")["sheets"]

    # Dimensions
    dims = excel_reader.get_sheet_dimensions("sales.xlsx", "Sales")
    assert dims["row_count"] == 7
    assert dims["column_count"] == 6
    assert dims["used_range"] == "A1:F7"

    # Missing sheet
    with pytest.raises(WorksheetNotFoundError) as exc_info:
        excel_reader.get_sheet_dimensions("sales.xlsx", "DoesNotExist")
    assert "Sales" in exc_info.value.details["available_sheets"]

    # Cannot delete the last remaining sheet
    excel_writer.create_workbook("single.xlsx", initial_sheets=["OnlySheet"])
    with pytest.raises(InvalidInputError):
        excel_writer.delete_sheet("single.xlsx", "OnlySheet", confirm=True)
