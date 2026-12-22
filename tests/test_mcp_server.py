"""End-to-end MCP protocol tests using FastMCP's in-memory Client."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from fastmcp import Client

from src.server import create_server


@pytest.mark.asyncio
async def test_mcp_tool_discovery_and_invocation(sample_workbook: Path) -> None:
    server = create_server()
    async with Client(server) as client:
        tools = await client.list_tools()
        tool_names = {t.name for t in tools}

        expected_tools = {
            # Files
            "list_excel_files",
            "get_file_info",
            "create_workbook",
            "copy_workbook",
            "rename_workbook",
            "delete_workbook",
            # Worksheets
            "list_sheets",
            "create_sheet",
            "rename_sheet",
            "delete_sheet",
            "get_sheet_dimensions",
            "copy_sheet",
            # Data
            "read_range",
            "write_range",
            "update_cell",
            "append_rows",
            "find_data",
            "filter_data",
            "sort_data",
            "remove_duplicates",
            # Formulas & Calculations
            "apply_formula",
            "calculate_sum",
            "calculate_average",
            "calculate_min_max",
            "count_values",
            # Analytics
            "analyze_dataset",
            "generate_summary",
            "detect_missing_values",
            "calculate_statistics",
            # Visualization
            "format_cells",
            "format_header",
            "auto_adjust_columns",
            "apply_conditional_formatting",
            "create_chart",
        }
        assert expected_tools.issubset(tool_names)

        # Invoke list_excel_files
        res = await client.call_tool("list_excel_files", {})
        payload = json.loads(res.content[0].text)
        assert payload["success"] is True
        assert payload["metadata"]["count"] == 1

        # Invoke calculate_sum
        sum_res = await client.call_tool(
            "calculate_sum",
            {"file_name": "sales.xlsx", "sheet_name": "Sales", "cell_range": "D2:D7"},
        )
        sum_payload = json.loads(sum_res.content[0].text)
        assert sum_payload["success"] is True
        assert sum_payload["data"]["sum"] == 59.0

        # Security check via MCP tool: path traversal must return structured error
        sec_res = await client.call_tool("get_file_info", {"file_name": "../secret.xlsx"})
        sec_payload = json.loads(sec_res.content[0].text)
        assert sec_payload["success"] is False
        assert sec_payload["errors"][0]["code"] == "PERMISSION_DENIED"

        # Resources check
        resources = await client.list_resources()
        resource_uris = {str(r.uri) for r in resources}
        assert "excel://workspace/files" in resource_uris

        files_res = await client.read_resource("excel://workspace/files")
        files_json = json.loads(files_res[0].text)
        assert files_json["count"] == 1

        # Prompts check
        prompts = await client.list_prompts()
        prompt_names = {p.name for p in prompts}
        assert {"analyze_workbook", "clean_dataset", "generate_report"}.issubset(prompt_names)
