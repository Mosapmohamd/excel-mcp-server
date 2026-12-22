# Excel MCP Server

A secure, modular local **Model Context Protocol (MCP)** server that enables AI assistants and agents to read, modify, analyze, format, and visualize Microsoft Excel workbooks inside a configured local workspace.

## Features

- **34 Structured MCP Tools** across 6 modules:
  - **File Management**: `list_excel_files`, `get_file_info`, `create_workbook`, `copy_workbook`, `rename_workbook`, `delete_workbook`
  - **Worksheet Management**: `list_sheets`, `create_sheet`, `rename_sheet`, `delete_sheet`, `get_sheet_dimensions`, `copy_sheet`
  - **Data Operations**: `read_range` (with pagination), `write_range`, `update_cell`, `append_rows`, `find_data`, `filter_data`, `sort_data`, `remove_duplicates`
  - **Formulas & Calculations**: `apply_formula`, `calculate_sum`, `calculate_average`, `calculate_min_max`, `count_values`
  - **Analytics & Reporting**: `analyze_dataset`, `generate_summary` (group-by + optional summary sheet), `detect_missing_values`, `calculate_statistics`
  - **Formatting & Visualization**: `format_cells`, `format_header`, `auto_adjust_columns`, `apply_conditional_formatting`, `create_chart`
- **MCP Resources**: `excel://workspace/files` and `excel://workbook/{file_name}/metadata`
- **MCP Prompts**: `analyze_workbook`, `clean_dataset`, `generate_report`
- **Security & Data Integrity**:
  - Strict workspace jail blocking absolute paths, `..` traversal, symlink escapes, and direct `.backups` access.
  - Configurable read-only mode (`EXCEL_MCP_READ_ONLY=true`).
  - Explicit `confirm=true` guard for destructive operations (`delete_workbook`, `delete_sheet`, `remove_duplicates`, overwrites).
  - Automatic timestamped backups and atomic temp-file saves (`os.replace`) so failed writes never corrupt existing workbooks.
  - Formula honesty: explicitly reports `formula_status` (`calculated`, `cached`, or `unavailable`) and never fabricates uncalculated formula results.

## Installation

Requires **Python 3.11+** and [`uv`](https://docs.astral.sh/uv/) (or `pip`).

```bash
# Using uv (recommended)
uv sync --extra dev

# Or using pip
python -m venv .venv
.venv\Scripts\activate      # Windows
# source .venv/bin/activate # macOS / Linux
pip install -r requirements.txt
```

## Configuration

Copy `.env.example` to `.env` and adjust as needed:

```env
EXCEL_MCP_WORKSPACE_DIR=./workspace
EXCEL_MCP_TRANSPORT=stdio
EXCEL_MCP_READ_ONLY=false
EXCEL_MCP_ALLOW_XLSM=true
EXCEL_MCP_XLSM_READ_ONLY=true
EXCEL_MCP_MAX_FILE_SIZE_MB=50
EXCEL_MCP_MAX_ROWS=1000
EXCEL_MCP_MAX_CELLS=25000
EXCEL_MCP_ENABLE_BACKUPS=true
EXCEL_MCP_BACKUP_DIR=.backups
EXCEL_MCP_ENABLE_LIBREOFFICE=false
EXCEL_MCP_LIBREOFFICE_PATH=soffice
EXCEL_MCP_LOG_LEVEL=INFO
```

Place Excel workbooks (`.xlsx`) inside `./workspace` (or the directory set in `EXCEL_MCP_WORKSPACE_DIR`).

## Running the Server

### Stdio Transport (Default for Local MCP Clients)

```bash
uv run excel-mcp-server
# or
uv run python -m src.server
```

### Streamable HTTP Transport

```bash
uv run excel-mcp-server --transport streamable-http --host 127.0.0.1 --port 8000
```

## Connecting an MCP Client

### Claude Desktop / Cursor / Antigravity MCP Config

Add the following entry to your MCP client configuration (`claude_desktop_config.json`, `mcp.json`, etc.):

```json
{
  "mcpServers": {
    "excel": {
      "command": "uv",
      "args": [
        "--directory",
        "D:/Projects/Excel MCP Server",
        "run",
        "excel-mcp-server"
      ],
      "env": {
        "EXCEL_MCP_WORKSPACE_DIR": "D:/Projects/Excel MCP Server/workspace",
        "EXCEL_MCP_READ_ONLY": "false"
      }
    }
  }
}
```

## Known Limitations & Safety Notes

- **Formula Recalculation**: `openpyxl` reads and writes formula expressions but does not evaluate them. The server reports cached values when available (`formula_status: "cached"`) or `unavailable` when no cached value exists. For automatic recalculation after `apply_formula`, install LibreOffice and set `EXCEL_MCP_ENABLE_LIBREOFFICE=true`.
- **Macro-Enabled Files (`.xlsm`)**: Macros are never executed. By default (`EXCEL_MCP_XLSM_READ_ONLY=true`), `.xlsm` files are read-only to prevent macro or feature loss when saving.
- **Legacy `.xls`**: Not supported in v1.0; convert legacy files to `.xlsx`.

## Running Tests

```bash
uv run pytest -v
```
