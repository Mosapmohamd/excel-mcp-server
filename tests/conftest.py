"""Shared pytest fixtures for Excel MCP Server tests."""

from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook

from src.core.config import Settings, get_settings, reset_settings


@pytest.fixture()
def workspace(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """Configure an isolated temporary workspace for each test."""
    ws_dir = tmp_path / "workspace"
    ws_dir.mkdir(parents=True, exist_ok=True)

    monkeypatch.setenv("EXCEL_MCP_WORKSPACE_DIR", str(ws_dir))
    monkeypatch.setenv("EXCEL_MCP_READ_ONLY", "false")
    monkeypatch.setenv("EXCEL_MCP_ENABLE_BACKUPS", "true")
    monkeypatch.setenv("EXCEL_MCP_ALLOW_XLSM", "true")
    monkeypatch.setenv("EXCEL_MCP_XLSM_READ_ONLY", "true")
    monkeypatch.setenv("EXCEL_MCP_MAX_FILE_SIZE_MB", "50")
    monkeypatch.setenv("EXCEL_MCP_MAX_ROWS", "1000")
    monkeypatch.setenv("EXCEL_MCP_MAX_CELLS", "25000")
    monkeypatch.setenv("EXCEL_MCP_ENABLE_LIBREOFFICE", "false")
    reset_settings()
    yield ws_dir
    reset_settings()


@pytest.fixture()
def settings(workspace: Path) -> Settings:
    """Return active Settings bound to the temporary workspace."""
    return get_settings()


@pytest.fixture()
def sample_workbook(workspace: Path) -> Path:
    """Create a representative multi-sheet sales.xlsx workbook in the workspace."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sales"

    ws.append(["Month", "Product", "Region", "Quantity", "Revenue", "OrderDate"])
    ws.append(["Jan", "Widget A", "North", 12, 1200.0, date(2026, 1, 10)])
    ws.append(["Jan", "Widget B", "South", 5, 750.0, date(2026, 1, 15)])
    ws.append(["Feb", "Widget A", "North", 8, 800.0, date(2026, 2, 5)])
    ws.append(["Feb", "Widget B", "East", 15, 2250.0, date(2026, 2, 20)])
    ws.append(["Feb", "Widget B", "East", 15, 2250.0, date(2026, 2, 20)])  # duplicate
    ws.append(["Mar", "Widget A", None, 4, None, date(2026, 3, 2)])  # missing values

    ws2 = wb.create_sheet("Formulas")
    ws2.append(["Item", "Value", "Double"])
    ws2.append(["A", 10, "=B2*2"])
    ws2.append(["B", 20, "=B3*2"])
    ws2.append(["Total", "=SUM(B2:B3)", "=SUM(C2:C3)"])

    path = workspace / "sales.xlsx"
    wb.save(path)
    wb.close()
    return path
