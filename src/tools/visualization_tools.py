"""MCP tools for cell formatting, header styling, column widths, conditional formatting, and charts (FR-033 to FR-037)."""

from __future__ import annotations

from typing import Any

from fastmcp import FastMCP

from src.schemas.requests import CellFormatStyle, ConditionalFormatRule
from src.schemas.responses import error_response, success_response
from src.services import chart_service


def register_visualization_tools(mcp: FastMCP) -> None:
    """Register formatting and visualization tools on the FastMCP server."""

    @mcp.tool()
    def format_cells(
        file_name: str,
        sheet_name: str,
        cell_range: str,
        style: CellFormatStyle,
    ) -> dict[str, Any]:
        """Apply formatting styles (font, fill, alignment, number format, borders) to a cell range.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            cell_range: A1 cell or range (e.g., 'B2:D20').
            style: Style attributes to apply.
        """
        try:
            result = chart_service.format_cells(file_name, sheet_name, cell_range, style)
            return success_response(
                f"Formatted {result['cells_formatted']} cell(s) in '{sheet_name}!{result['affected_range']}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def format_header(
        file_name: str,
        sheet_name: str,
        header_row: int = 1,
        fill_color: str = "1F4E78",
        font_color: str = "FFFFFF",
        font_size: int = 11,
        bold: bool = True,
        freeze_header: bool = True,
    ) -> dict[str, Any]:
        """Format a worksheet header row with bold typography, background fill, borders, and optional frozen panes.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            header_row: 1-based row number to format as header (default 1).
            fill_color: Background hex color (default '1F4E78').
            font_color: Font hex color (default 'FFFFFF').
            font_size: Font size in points (default 11).
            bold: Bold header text (default True).
            freeze_header: Freeze panes below the header row (default True).
        """
        try:
            result = chart_service.format_header(
                file_name,
                sheet_name,
                header_row=header_row,
                fill_color=fill_color,
                font_color=font_color,
                font_size=font_size,
                bold=bold,
                freeze_header=freeze_header,
            )
            return success_response(
                f"Formatted header row {header_row} in '{sheet_name}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def auto_adjust_columns(
        file_name: str,
        sheet_name: str,
        min_width: float = 10.0,
        max_width: float = 50.0,
        padding: float = 3.0,
    ) -> dict[str, Any]:
        """Auto-fit column widths on a worksheet based on content length.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            min_width: Minimum column width (default 10.0).
            max_width: Maximum column width (default 50.0).
            padding: Extra character padding (default 3.0).
        """
        try:
            result = chart_service.auto_adjust_columns(
                file_name,
                sheet_name,
                min_width=min_width,
                max_width=max_width,
                padding=padding,
            )
            return success_response(
                f"Auto-adjusted {result['columns_adjusted']} column(s) in '{sheet_name}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def apply_conditional_formatting(
        file_name: str,
        sheet_name: str,
        cell_range: str,
        rule: ConditionalFormatRule,
    ) -> dict[str, Any]:
        """Apply a conditional formatting rule (greater_than, less_than, equal, between, contains_text, color_scale).

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            cell_range: A1 range to format.
            rule: Conditional formatting rule definition.
        """
        try:
            result = chart_service.apply_conditional_formatting(
                file_name, sheet_name, cell_range, rule
            )
            return success_response(
                f"Applied '{rule.rule_type}' conditional formatting to '{sheet_name}!{result['affected_range']}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)

    @mcp.tool()
    def create_chart(
        file_name: str,
        sheet_name: str,
        chart_type: str,
        data_range: str,
        categories_range: str | None = None,
        title: str | None = None,
        position: str = "E2",
        x_axis_title: str | None = None,
        y_axis_title: str | None = None,
        titles_from_data: bool = True,
    ) -> dict[str, Any]:
        """Create a bar, column, line, pie, or scatter chart from worksheet data.

        Args:
            file_name: Relative path to the workbook.
            sheet_name: Worksheet name.
            chart_type: One of 'bar', 'column', 'line', 'pie', or 'scatter'.
            data_range: A1 range containing numeric data series (e.g., 'B1:C13').
            categories_range: Optional A1 range for category/X-axis labels (e.g., 'A2:A13'). Required for scatter.
            title: Optional chart title.
            position: Top-left A1 anchor cell where the chart is placed (default 'E2').
            x_axis_title: Optional X-axis label.
            y_axis_title: Optional Y-axis label.
            titles_from_data: Treat the first row of data_range as series titles (default True).
        """
        try:
            result = chart_service.create_chart(
                file_name,
                sheet_name,
                chart_type,
                data_range,
                categories_range=categories_range,
                title=title,
                position=position,
                x_axis_title=x_axis_title,
                y_axis_title=y_axis_title,
                titles_from_data=titles_from_data,
            )
            return success_response(
                f"Created {result['chart_type']} chart at '{sheet_name}!{result['position']}'.",
                file_name=file_name,
                sheet_name=sheet_name,
                data=result,
            )
        except Exception as exc:
            return error_response(exc, file_name=file_name, sheet_name=sheet_name)
