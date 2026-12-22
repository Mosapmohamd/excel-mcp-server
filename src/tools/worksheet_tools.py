"""MCP tools for worksheet management (FR-007 to FR-012)."""

from __future__ import annotations

from typing import Any

from fastmcp import FastMCP

from src.schemas.responses import error_response, success_response
from src.services import excel_reader, excel_writer


def register_worksheet_tools(mcp: FastMCP) -> None:
    """Register worksheet management tools on the FastMCP server."""

    @mcp.tool()
    def list_sheets(file_name: str) -> dict[str, Any]:
        """List all worksheets in an Excel workbook.

        Args:
            file_name: Relative path to the workbook inside the workspace.
        """
        try:
            result = excel_reader.list_sheets(file_name)
            return success_response(
                f"Workbook '{file_name}' contains {result['count']} worksheet(s).",
                file_name=file_name,
                data=result,
                metadata={"sheet_count": result["count"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name)

    @mcp.tool()
    def create_sheet(
        file_name: str,
        sheet_name: str,
        index: int | None = None,
    ) -> dict[str, Any]:
        """Create a new worksheet inside an existing workbook.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Name for the new worksheet (max 31 chars, no : \\ / ? * [ ]).
            index: Optional 0-based position where the worksheet should be inserted.
        """
        try:
            result = excel_writer.create_sheet(file_name, sheet_name, index=index)
            return success_response(
                f"Worksheet '{result['created_sheet']}' created in '{file_name}'.",
                file_name=file_name,
                sheet_name=result["created_sheet"],
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def rename_sheet(
        file_name: str,
        old_name: str,
        new_name: str,
    ) -> dict[str, Any]:
        """Rename an existing worksheet in a workbook.

        Args:
            file_name: Relative path to the workbook.
            old_name: Current worksheet name.
            new_name: New worksheet name.
        """
        try:
            result = excel_writer.rename_sheet(file_name, old_name, new_name)
            return success_response(
                f"Renamed worksheet '{old_name}' to '{result['new_name']}'.",
                file_name=file_name,
                sheet_name=result["new_name"],
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=old_name)

    @mcp.tool()
    def delete_sheet(
        file_name: str,
        sheet_name: str,
        confirm: bool = False,
    ) -> dict[str, Any]:
        """Delete a worksheet from a workbook. Requires explicit confirm=True.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Name of the worksheet to delete.
            confirm: Must be True to execute deletion (safety guard).
        """
        try:
            result = excel_writer.delete_sheet(file_name, sheet_name, confirm=confirm)
            return success_response(
                f"Worksheet '{sheet_name}' deleted from '{file_name}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def get_sheet_dimensions(file_name: str, sheet_name: str) -> dict[str, Any]:
        """Retrieve row/column counts and used A1 range of a worksheet.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Name of the worksheet.
        """
        try:
            dims = excel_reader.get_sheet_dimensions(file_name, sheet_name)
            return success_response(
                f"Retrieved dimensions for worksheet '{sheet_name}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=dims,
                metadata={
                    "rows_count": dims["row_count"],
                    "columns_count": dims["column_count"],
                },
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def copy_sheet(
        file_name: str,
        source_sheet: str,
        new_sheet_name: str,
    ) -> dict[str, Any]:
        """Duplicate an existing worksheet within the same workbook.

        Args:
            file_name: Relative path to the workbook.
            source_sheet: Name of the worksheet to copy.
            new_sheet_name: Name for the copied worksheet.
        """
        try:
            result = excel_writer.copy_sheet(file_name, source_sheet, new_sheet_name)
            return success_response(
                f"Copied worksheet '{source_sheet}' to '{result['new_sheet_name']}'.",
                file_name=file_name,
                sheet_name=result["new_sheet_name"],
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=source_sheet)
