"""MCP tools for reading, writing, searching, filtering, sorting, and deduplicating data (FR-013 to FR-021)."""

from __future__ import annotations

from typing import Any

from fastmcp import FastMCP

from src.schemas.requests import FilterCondition, SortRule
from src.schemas.responses import error_response, success_response
from src.services import analytics_service, excel_reader, excel_writer


def register_data_tools(mcp: FastMCP) -> None:
    """Register data operation tools on the FastMCP server."""

    @mcp.tool()
    def read_range(
        file_name: str,
        sheet_name: str,
        cell_range: str | None = None,
        include_formulas: bool = False,
        offset: int = 0,
        limit: int | None = None,
    ) -> dict[str, Any]:
        """Read values from a cell, A1 range, or the used range of a worksheet with pagination.

        Explicitly reports whether formula cells use cached values or have unavailable results.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            cell_range: Optional A1 cell or range (e.g., 'A1:D20'). Omit to read used range.
            include_formulas: If True, return raw formula expressions instead of cached values.
            offset: 0-based row offset for pagination.
            limit: Maximum number of rows to return (defaults to server MAX_ROWS).
        """
        try:
            rows, meta = excel_reader.read_range(
                file_name,
                sheet_name,
                cell_range=cell_range,
                include_formulas=include_formulas,
                offset=offset,
                limit=limit,
            )
            return success_response(
                f"Read {meta['rows_count']} row(s) from '{sheet_name}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=rows,
                metadata=meta,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def write_range(
        file_name: str,
        sheet_name: str,
        start_cell: str,
        values: list[list[Any]],
        create_sheet_if_missing: bool = False,
    ) -> dict[str, Any]:
        """Write a 2D array of values starting at the specified top-left cell.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Target worksheet name.
            start_cell: Top-left A1 cell reference (e.g., 'A1').
            values: 2D list of rows (e.g., [['Name', 'Price'], ['Widget', 25.0]]).
            create_sheet_if_missing: Create the worksheet automatically if it does not exist.
        """
        try:
            result = excel_writer.write_range(
                file_name,
                sheet_name,
                start_cell,
                values,
                create_sheet_if_missing=create_sheet_if_missing,
            )
            return success_response(
                f"Wrote {result['cells_written']} cell(s) to '{sheet_name}!{result['affected_range']}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
                metadata={
                    "rows_count": result["rows_written"],
                    "columns_count": result["columns_written"],
                },
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def update_cell(
        file_name: str,
        sheet_name: str,
        cell: str,
        value: Any,
    ) -> dict[str, Any]:
        """Update the value of a single cell in a worksheet.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Target worksheet name.
            cell: A1 cell reference (e.g., 'C5').
            value: New value to write (string, number, boolean, or null).
        """
        try:
            result = excel_writer.update_cell(file_name, sheet_name, cell, value)
            return success_response(
                f"Updated cell '{sheet_name}!{result['cell']}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def append_rows(
        file_name: str,
        sheet_name: str,
        rows: list[list[Any]],
        create_sheet_if_missing: bool = False,
    ) -> dict[str, Any]:
        """Append one or more rows to the bottom of a worksheet.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Target worksheet name.
            rows: 2D list of rows to append.
            create_sheet_if_missing: Create the worksheet if it does not exist.
        """
        try:
            result = excel_writer.append_rows(
                file_name,
                sheet_name,
                rows,
                create_sheet_if_missing=create_sheet_if_missing,
            )
            return success_response(
                f"Appended {result['rows_appended']} row(s) to '{sheet_name}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
                metadata={"rows_count": result["rows_appended"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def find_data(
        file_name: str,
        sheet_name: str,
        query: str,
        case_sensitive: bool = False,
        exact_match: bool = False,
        cell_range: str | None = None,
        max_results: int = 100,
    ) -> dict[str, Any]:
        """Search for matching values in a worksheet or A1 range.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            query: Text or value to search for.
            case_sensitive: Match case strictly (default False).
            exact_match: Require exact cell match instead of substring (default False).
            cell_range: Optional A1 range to restrict search.
            max_results: Maximum number of matches to return (default 100).
        """
        try:
            result = excel_reader.find_data(
                file_name,
                sheet_name,
                query,
                case_sensitive=case_sensitive,
                exact_match=exact_match,
                cell_range=cell_range,
                max_results=max_results,
            )
            return success_response(
                f"Found {result['match_count']} match(es) for '{query}' in '{sheet_name}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result["matches"],
                metadata={
                    "match_count": result["match_count"],
                    "truncated": result["truncated"],
                },
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def filter_data(
        file_name: str,
        sheet_name: str,
        conditions: list[FilterCondition],
        combine: str = "and",
        header_row: int = 1,
        cell_range: str | None = None,
        offset: int = 0,
        limit: int | None = None,
    ) -> dict[str, Any]:
        """Filter tabular worksheet rows using one or more column conditions.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            conditions: List of filter conditions (column, operator, value, case_sensitive).
            combine: How to combine multiple conditions: 'and' (default) or 'or'.
            header_row: 1-based row number containing column headers (default 1).
            cell_range: Optional A1 range covering headers + data.
            offset: 0-based offset for paginated results.
            limit: Maximum number of matching records to return.
        """
        try:
            result = analytics_service.filter_data(
                file_name,
                sheet_name,
                conditions,
                combine=combine,
                header_row=header_row,
                cell_range=cell_range,
                offset=offset,
                limit=limit,
            )
            return success_response(
                f"Filtered '{sheet_name}': {result['matched_rows']} of {result['total_rows']} row(s) matched.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result["records"],
                metadata={
                    "columns": result["columns"],
                    "matched_rows": result["matched_rows"],
                    "total_rows": result["total_rows"],
                    "returned_rows": result["returned_rows"],
                    "has_more": result["has_more"],
                },
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def sort_data(
        file_name: str,
        sheet_name: str,
        sort_rules: list[SortRule],
        header_row: int = 1,
        cell_range: str | None = None,
        write_back: bool = False,
        output_sheet: str | None = None,
        offset: int = 0,
        limit: int | None = None,
    ) -> dict[str, Any]:
        """Sort tabular worksheet data by one or more columns.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            sort_rules: Ordered list of sort rules (column, ascending).
            header_row: 1-based row number containing column headers.
            cell_range: Optional A1 range covering headers + data.
            write_back: If True, overwrite the worksheet with sorted rows (creates backup).
            output_sheet: Optional worksheet name to write sorted data to instead of overwriting.
            offset: 0-based offset for returned preview rows.
            limit: Maximum number of rows to return in the response.
        """
        try:
            result = analytics_service.sort_data(
                file_name,
                sheet_name,
                sort_rules,
                header_row=header_row,
                cell_range=cell_range,
                write_back=write_back,
                output_sheet=output_sheet,
                offset=offset,
                limit=limit,
            )
            return success_response(
                f"Sorted {result['total_rows']} row(s) in '{sheet_name}'.",
                file_name=file_name,
                sheet_name=result["written_to_sheet"] or sheet_name,
                data=result["records"],
                metadata={
                    "columns": result["columns"],
                    "total_rows": result["total_rows"],
                    "returned_rows": result["returned_rows"],
                    "has_more": result["has_more"],
                    "written_to_sheet": result["written_to_sheet"],
                    "backup_path": result["backup_path"],
                },
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def remove_duplicates(
        file_name: str,
        sheet_name: str,
        subset_columns: list[str] | None = None,
        keep: str = "first",
        header_row: int = 1,
        confirm: bool = False,
    ) -> dict[str, Any]:
        """Detect and optionally remove duplicate rows from a worksheet.

        Runs in preview mode when confirm=False. Set confirm=True to remove duplicates in-place.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            subset_columns: Optional list of column names to check for duplicates (default: all).
            keep: Which occurrence to keep: 'first' (default) or 'last'.
            header_row: 1-based row number containing column headers.
            confirm: Must be True to modify the worksheet; False returns a non-destructive preview.
        """
        try:
            result = analytics_service.remove_duplicates(
                file_name,
                sheet_name,
                subset_columns=subset_columns,
                keep=keep,
                header_row=header_row,
                confirm=confirm,
            )
            msg = (
                f"Removed {result['duplicates_removed']} duplicate row(s) from '{sheet_name}'."
                if result.get("applied")
                else result.get("message", "Duplicate preview completed.")
            )
            return success_response(
                msg,
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)
