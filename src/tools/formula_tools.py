"""MCP tools for Excel formulas and direct numerical calculations (FR-022 to FR-025)."""

from __future__ import annotations

from typing import Any

from fastmcp import FastMCP

from src.schemas.responses import error_response, success_response
from src.services import formula_service


def register_formula_tools(mcp: FastMCP) -> None:
    """Register formula and calculation tools on the FastMCP server."""

    @mcp.tool()
    def apply_formula(
        file_name: str,
        sheet_name: str,
        target: str,
        formula: str,
        recalculate: bool = False,
    ) -> dict[str, Any]:
        """Write an Excel formula into a single cell or A1 range.

        Honesty guarantee: openpyxl does not calculate formulas. The response always reports
        formula_status ('calculated' only if optional LibreOffice recalculation ran, otherwise 'unavailable').

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            target: Target A1 cell or range (e.g., 'E2' or 'E2:E10').
            formula: Excel formula expression (e.g., '=SUM(B2:D2)').
            recalculate: Attempt optional LibreOffice headless recalculation if enabled.
        """
        try:
            result = formula_service.apply_formula(
                file_name,
                sheet_name,
                target,
                formula,
                recalculate=recalculate,
            )
            return success_response(
                f"Applied formula to '{sheet_name}!{result['affected_range']}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
                metadata={"formula_status": result["formula_status"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def calculate_sum(
        file_name: str,
        sheet_name: str,
        cell_range: str,
    ) -> dict[str, Any]:
        """Calculate the sum of numeric values in a cell range.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            cell_range: A1 cell range (e.g., 'C2:C50').
        """
        try:
            result = formula_service.calculate_sum(file_name, sheet_name, cell_range)
            return success_response(
                f"Calculated sum for '{sheet_name}!{result['range']}': {result['sum']}.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
                metadata={"formula_status": result["formula_status"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def calculate_average(
        file_name: str,
        sheet_name: str,
        cell_range: str,
    ) -> dict[str, Any]:
        """Calculate the arithmetic average of numeric values in a cell range.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            cell_range: A1 cell range (e.g., 'C2:C50').
        """
        try:
            result = formula_service.calculate_average(file_name, sheet_name, cell_range)
            return success_response(
                f"Calculated average for '{sheet_name}!{result['range']}': {result['average']}.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
                metadata={"formula_status": result["formula_status"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def calculate_min_max(
        file_name: str,
        sheet_name: str,
        cell_range: str,
    ) -> dict[str, Any]:
        """Calculate minimum and maximum numeric values in a cell range.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            cell_range: A1 cell range (e.g., 'C2:C50').
        """
        try:
            result = formula_service.calculate_min_max(file_name, sheet_name, cell_range)
            return success_response(
                f"Calculated min/max for '{sheet_name}!{result['range']}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
                metadata={"formula_status": result["formula_status"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def count_values(
        file_name: str,
        sheet_name: str,
        cell_range: str,
    ) -> dict[str, Any]:
        """Count total, non-empty, numeric, non-numeric, blank, and formula cells in a range.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            cell_range: A1 cell range (e.g., 'A1:D100').
        """
        try:
            result = formula_service.count_values(file_name, sheet_name, cell_range)
            return success_response(
                f"Counted cells in '{sheet_name}!{result['range']}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
                metadata={"formula_status": result["formula_status"]},
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)
