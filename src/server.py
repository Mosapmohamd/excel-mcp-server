"""Main entry point for the Excel MCP Server."""

from __future__ import annotations

import argparse
import json
import logging

from fastmcp import FastMCP

from src.core.config import get_settings
from src.schemas.responses import error_response, serialize_value
from src.services import excel_reader
from src.tools.analytics_tools import register_analytics_tools
from src.tools.data_tools import register_data_tools
from src.tools.file_tools import register_file_tools
from src.tools.formula_tools import register_formula_tools
from src.tools.visualization_tools import register_visualization_tools
from src.tools.worksheet_tools import register_worksheet_tools


def create_server() -> FastMCP:
    """Create and configure the Excel MCP Server with all tools, resources, and prompts."""
    settings = get_settings()
    logging.basicConfig(
        level=getattr(logging, settings.log_level.upper(), logging.INFO),
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    )

    mcp = FastMCP(
        name="Excel MCP Server",
        instructions=(
            "A secure local MCP server for reading, modifying, analyzing, formatting, and "
            "visualizing Microsoft Excel workbooks inside a configured workspace. "
            "Always confirm destructive operations (deleting workbooks/worksheets or removing "
            "duplicates) with the user before passing confirm=true. Never fabricate formula results "
            "when formula_status is 'unavailable'."
        ),
    )

    # Register all tool modules
    register_file_tools(mcp)
    register_worksheet_tools(mcp)
    register_data_tools(mcp)
    register_formula_tools(mcp)
    register_analytics_tools(mcp)
    register_visualization_tools(mcp)

    # Register MCP Resources (FR-040)
    @mcp.resource("excel://workspace/files")
    def workspace_files_resource() -> str:
        """List all accessible Excel workbooks in the configured workspace as JSON."""
        try:
            data = excel_reader.list_excel_files()
            return json.dumps(serialize_value(data), indent=2)
        except Exception as exc:
            return json.dumps(error_response(exc), indent=2)

    @mcp.resource("excel://workbook/{file_name}/metadata")
    def workbook_metadata_resource(file_name: str) -> str:
        """Return workbook metadata (sheets, dimensions, file size) as JSON."""
        try:
            info = excel_reader.get_file_info(file_name)
            return json.dumps(serialize_value(info), indent=2)
        except Exception as exc:
            return json.dumps(error_response(exc, file_name=file_name), indent=2)

    # Register MCP Prompts (FR-041)
    @mcp.prompt()
    def analyze_workbook(file_name: str, sheet_name: str = "") -> str:
        """Guided workflow to inspect and summarize an Excel workbook."""
        target = f"worksheet '{sheet_name}' of workbook '{file_name}'" if sheet_name else f"workbook '{file_name}'"
        return (
            f"Please analyze {target}:\n"
            f"1. Call `get_file_info` for '{file_name}' to inspect available worksheets and dimensions.\n"
            "2. Call `analyze_dataset` and `calculate_statistics` on the relevant worksheet(s).\n"
            "3. Call `detect_missing_values` to flag any data quality issues.\n"
            "4. Present a concise, factual summary of key metrics and anomalies without inventing numbers."
        )

    @mcp.prompt()
    def clean_dataset(file_name: str, sheet_name: str) -> str:
        """Guided workflow to inspect data quality and safely remove duplicates."""
        return (
            f"Please help clean '{sheet_name}' in '{file_name}':\n"
            f"1. Call `detect_missing_values` on '{file_name}' / '{sheet_name}'.\n"
            f"2. Call `remove_duplicates` with `confirm=false` first to preview duplicate rows.\n"
            "3. Report the findings and ask for explicit confirmation before calling `remove_duplicates` with `confirm=true`."
        )

    @mcp.prompt()
    def generate_report(file_name: str, sheet_name: str, group_by_column: str, metric_column: str) -> str:
        """Guided workflow to create a formatted summary sheet and chart."""
        return (
            f"Please build a summary report from '{sheet_name}' in '{file_name}':\n"
            f"1. Call `generate_summary` grouping by ['{group_by_column}'] with aggregations "
            f"{{'{metric_column}': ['sum', 'mean', 'count']}} and `output_sheet='Summary'`.\n"
            "2. Call `format_header` and `auto_adjust_columns` on the 'Summary' worksheet.\n"
            "3. Call `create_chart` to visualize the summarized metric on the 'Summary' worksheet."
        )

    return mcp


mcp = create_server()


def main() -> None:
    """CLI entry point for launching the Excel MCP Server."""
    settings = get_settings()
    parser = argparse.ArgumentParser(description="Run the Excel MCP Server.")
    parser.add_argument(
        "--transport",
        choices=["stdio", "streamable-http"],
        default=settings.transport,
        help="MCP transport mode (default from EXCEL_MCP_TRANSPORT or 'stdio').",
    )
    parser.add_argument("--host", default=settings.host, help="Host for HTTP transport.")
    parser.add_argument("--port", type=int, default=settings.port, help="Port for HTTP transport.")
    args = parser.parse_args()

    if args.transport == "streamable-http":
        mcp.run(transport="streamable-http", host=args.host, port=args.port)
    else:
        mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
