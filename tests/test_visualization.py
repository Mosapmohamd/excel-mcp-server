"""Tests for cell formatting, header styling, column widths, conditional formatting, and charts."""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from src.schemas.requests import CellFormatStyle, ConditionalFormatRule
from src.services import chart_service


def test_formatting_and_auto_adjust(sample_workbook: Path) -> None:
    hdr = chart_service.format_header("sales.xlsx", "Sales", header_row=1, freeze_header=True)
    assert hdr["columns_formatted"] == 6
    assert hdr["freeze_panes"] == "A2"

    fmt = chart_service.format_cells(
        "sales.xlsx",
        "Sales",
        "E2:E7",
        CellFormatStyle(
            bold=True,
            number_format="$#,##0.00",
            fill_color="#E2EFDA",
            border_style="thin",
        ),
    )
    assert fmt["cells_formatted"] == 6

    adj = chart_service.auto_adjust_columns("sales.xlsx", "Sales")
    assert adj["columns_adjusted"] == 6

    cf = chart_service.apply_conditional_formatting(
        "sales.xlsx",
        "Sales",
        "D2:D7",
        ConditionalFormatRule(rule_type="less_than", values=[10], fill_color="FFC7CE"),
    )
    assert cf["rule_type"] == "less_than"

    wb = load_workbook(sample_workbook)
    try:
        ws = wb["Sales"]
        assert ws.freeze_panes == "A2"
        assert ws["E2"].number_format == "$#,##0.00"
        assert ws["E2"].font.bold is True
        assert len(ws.conditional_formatting) == 1
    finally:
        wb.close()


def test_create_charts(sample_workbook: Path) -> None:
    bar = chart_service.create_chart(
        "sales.xlsx",
        "Sales",
        chart_type="column",
        data_range="E1:E6",
        categories_range="A2:A6",
        title="Revenue by Row",
        position="H2",
    )
    assert bar["chart_type"] == "column"
    assert bar["position"] == "H2"

    scatter = chart_service.create_chart(
        "sales.xlsx",
        "Sales",
        chart_type="scatter",
        data_range="E1:E6",
        categories_range="D2:D6",
        title="Quantity vs Revenue",
        position="H18",
    )
    assert scatter["chart_type"] == "scatter"

    wb = load_workbook(sample_workbook)
    try:
        ws = wb["Sales"]
        assert len(ws._charts) == 2
    finally:
        wb.close()
