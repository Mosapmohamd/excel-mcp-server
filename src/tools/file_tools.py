"""MCP tools for Excel workbook file management (FR-001 to FR-006)."""

from __future__ import annotations

from typing import Any

from fastmcp import FastMCP

from src.schemas.responses import error_response, success_response
from src.services import excel_reader, excel_writer


def register_file_tools(mcp: FastMCP) -> None:
    """Register file management tools on the FastMCP server."""

    @mcp.tool()
    def list_excel_files(
        subdirectory: str | None = None,
        recursive: bool = True,
    ) -> dict[str, Any]:
        """List supported Excel workbooks (.xlsx/.xlsm) in the configured workspace.

        Args:
            subdirectory: Optional subdirectory relative to the workspace root.
            recursive: Search subdirectories recursively (default True).
        """
        try:
            result = excel_reader.list_excel_files(
                subdirectory=subdirectory, recursive=recursive
            )
            return success_response(
                f"Found {result['count']} Excel file(s).",
                data=result["files"],
                metadata={
                    "count": result["count"],
                    "workspace_subdirectory": result["workspace_subdirectory"],
                },
            )
        except Exception as exc:
            return error_response(exc)

    @mcp.tool()
    def get_file_info(file_name: str) -> dict[str, Any]:
        """Retrieve metadata for an Excel workbook (size, modified date, worksheets, dimensions).

        Args:
            file_name: Relative path to the workbook inside the workspace.
        """
        try:
            info = excel_reader.get_file_info(file_name)
            return success_response(
                f"Retrieved metadata for '{info['file_name']}'.",
                file_name=info["file_name"],
                data=info,
                metadata={"sheet_count": info["sheet_count"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name)

    @mcp.tool()
    def create_workbook(
        file_name: str,
        initial_sheets: list[str] | None = None,
        overwrite: bool = False,
        confirm: bool = False,
    ) -> dict[str, Any]:
        """Create a new .xlsx workbook in the workspace.

        Args:
            file_name: Relative path for the new .xlsx workbook.
            initial_sheets: Optional list of initial worksheet names.
            overwrite: Allow replacing an existing workbook (requires confirm=True).
            confirm: Explicit confirmation required when overwriting an existing file.
        """
        try:
            result = excel_writer.create_workbook(
                file_name,
                initial_sheets=initial_sheets,
                overwrite=overwrite,
                confirm=confirm,
            )
            return success_response(
                f"Workbook '{result['file_name']}' created successfully.",
                file_name=result["file_name"],
                data=result,
                metadata={"sheet_count": len(result["sheets"])},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name)

    @mcp.tool()
    def copy_workbook(
        source_file: str,
        destination_file: str,
        overwrite: bool = False,
        confirm: bool = False,
    ) -> dict[str, Any]:
        """Copy an existing Excel workbook to another path inside the workspace.

        Args:
            source_file: Relative path to the source workbook.
            destination_file: Relative path for the copied workbook.
            overwrite: Allow replacing an existing destination (requires confirm=True).
            confirm: Explicit confirmation required when overwriting an existing file.
        """
        try:
            result = excel_writer.copy_workbook(
                source_file,
                destination_file,
                overwrite=overwrite,
                confirm=confirm,
            )
            return success_response(
                f"Copied '{result['source_file']}' to '{result['destination_file']}'.",
                file_name=result["destination_file"],
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=source_file)

    @mcp.tool()
    def rename_workbook(
        source_file: str,
        destination_file: str,
        overwrite: bool = False,
        confirm: bool = False,
    ) -> dict[str, Any]:
        """Rename or move an Excel workbook within the workspace.

        Args:
            source_file: Current relative path of the workbook.
            destination_file: New relative path inside the workspace.
            overwrite: Allow replacing an existing destination (requires confirm=True).
            confirm: Explicit confirmation required when overwriting an existing file.
        """
        try:
            result = excel_writer.rename_workbook(
                source_file,
                destination_file,
                overwrite=overwrite,
                confirm=confirm,
            )
            return success_response(
                f"Renamed '{result['old_file_name']}' to '{result['new_file_name']}'.",
                file_name=result["new_file_name"],
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=source_file)

    @mcp.tool()
    def delete_workbook(
        file_name: str,
        confirm: bool = False,
    ) -> dict[str, Any]:
        """Delete an Excel workbook from the workspace. Requires explicit confirm=True.

        Args:
            file_name: Relative path to the workbook to delete.
            confirm: Must be True to execute deletion (safety guard).
        """
        try:
            result = excel_writer.delete_workbook(file_name, confirm=confirm)
            return success_response(
                f"Workbook '{result['deleted_file']}' deleted successfully.",
                file_name=result["deleted_file"],
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name)
