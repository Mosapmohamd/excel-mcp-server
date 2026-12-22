"""MCP tools for tabular dataset analysis, grouping, missing values, and statistics (FR-026 to FR-032)."""

from __future__ import annotations

from typing import Any

from fastmcp import FastMCP

from src.schemas.responses import error_response, success_response
from src.services import analytics_service


def register_analytics_tools(mcp: FastMCP) -> None:
    """Register analytics and reporting tools on the FastMCP server."""

    @mcp.tool()
    def analyze_dataset(
        file_name: str,
        sheet_name: str,
        header_row: int = 1,
        cell_range: str | None = None,
    ) -> dict[str, Any]:
        """Analyze a tabular worksheet: row/column counts, column types, missing values, duplicates, and numeric metrics.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            header_row: 1-based row number containing column headers (default 1).
            cell_range: Optional A1 range covering headers + data.
        """
        try:
            result = analytics_service.analyze_dataset(
                file_name,
                sheet_name,
                header_row=header_row,
                cell_range=cell_range,
            )
            return success_response(
                f"Analyzed dataset in '{sheet_name}' ({result['rows_count']} rows, {result['columns_count']} columns).",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
                metadata={
                    "rows_count": result["rows_count"],
                    "columns_count": result["columns_count"],
                },
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def generate_summary(
        file_name: str,
        sheet_name: str,
        group_by: list[str],
        aggregations: dict[str, list[str] | str],
        header_row: int = 1,
        cell_range: str | None = None,
        output_sheet: str | None = None,
    ) -> dict[str, Any]:
        """Group tabular data and compute aggregations (sum, mean, count, min, max, median).

        Optionally writes the summary table into a new or existing output_sheet.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Source worksheet name.
            group_by: List of column names to group by (e.g., ['Month']).
            aggregations: Mapping of column names to aggregation metrics (e.g., {'Revenue': ['sum', 'mean']}).
            header_row: 1-based row number containing column headers.
            cell_range: Optional A1 range covering headers + data.
            output_sheet: Optional worksheet name to write the summary results to.
        """
        try:
            result = analytics_service.generate_summary(
                file_name,
                sheet_name,
                group_by,
                aggregations,
                header_row=header_row,
                cell_range=cell_range,
                output_sheet=output_sheet,
            )
            msg = f"Generated summary with {result['groups_count']} group(s) from '{sheet_name}'."
            if result["output_sheet"]:
                msg += f" Saved to worksheet '{result['output_sheet']}'."
            return success_response(
                msg,
                file_name=file_name,
                sheet_name=result["output_sheet"] or sheet_name,
                data=result,
                metadata={"groups_count": result["groups_count"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def detect_missing_values(
        file_name: str,
        sheet_name: str,
        columns: list[str] | None = None,
        header_row: int = 1,
        cell_range: str | None = None,
    ) -> dict[str, Any]:
        """Detect missing or blank values across selected or all columns in a worksheet.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            columns: Optional list of column names to inspect (defaults to all columns).
            header_row: 1-based row number containing column headers.
            cell_range: Optional A1 range covering headers + data.
        """
        try:
            result = analytics_service.detect_missing_values(
                file_name,
                sheet_name,
                columns=columns,
                header_row=header_row,
                cell_range=cell_range,
            )
            return success_response(
                f"Detected {result['total_missing_cells']} missing cell(s) across {result['total_rows']} row(s).",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
                metadata={"total_missing_cells": result["total_missing_cells"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def calculate_statistics(
        file_name: str,
        sheet_name: str,
        columns: list[str] | None = None,
        header_row: int = 1,
        cell_range: str | None = None,
    ) -> dict[str, Any]:
        """Calculate descriptive statistics (count, sum, mean, std, min, quartiles, max) for numeric columns.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            columns: Optional list of column names (defaults to all numeric columns).
            header_row: 1-based row number containing column headers.
            cell_range: Optional A1 range covering headers + data.
        """
        try:
            result = analytics_service.calculate_statistics(
                file_name,
                sheet_name,
                columns=columns,
                header_row=header_row,
                cell_range=cell_range,
            )
            return success_response(
                f"Calculated descriptive statistics for {len(result['statistics'])} numeric column(s).",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)
