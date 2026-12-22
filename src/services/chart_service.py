"""Cell formatting, header styling, column auto-sizing, conditional formatting, and chart service."""

from __future__ import annotations

import re
from typing import Any

from openpyxl.chart import BarChart, LineChart, PieChart, Reference, ScatterChart, Series
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.core.config import Settings, get_settings
from src.core.exceptions import InvalidInputError
from src.core.security import atomic_save_workbook, require_write_access, resolve_workspace_path
from src.schemas.requests import CellFormatStyle, ConditionalFormatRule
from src.utils.file_validator import get_worksheet_or_raise, safe_load_workbook
from src.utils.range_parser import format_range_ref, parse_cell_ref, parse_range_ref, validate_range_limits

_HEX_COLOR_RE = re.compile(r"^#?([0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$")


def _normalize_hex_color(color: str) -> str:
    """Validate and normalize a hex color string to 6- or 8-char uppercase ARGB/RGB without '#'."""
    match = _HEX_COLOR_RE.match(color.strip())
    if not match:
        raise InvalidInputError(
            f"Invalid hex color '{color}'. Expected 6-digit RGB hex like '1F4E78' or '#1F4E78'."
        )
    return match.group(1).upper()


def format_cells(
    file_name: str,
    sheet_name: str,
    cell_range: str,
    style: CellFormatStyle,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Apply font, fill, alignment, number format, and border styles to a cell range."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    min_col, min_row, max_col, max_row = parse_range_ref(cell_range)
    _, _, total_cells = validate_range_limits(
        min_col, min_row, max_col, max_row, max_cells=cfg.max_cells
    )

    font_color = _normalize_hex_color(style.font_color) if style.font_color else None
    fill_color = _normalize_hex_color(style.fill_color) if style.fill_color else None

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                cell = ws.cell(row=r, column=c)

                if any(
                    v is not None
                    for v in (style.font_name, style.font_size, style.bold, style.italic, font_color)
                ):
                    cur_font = cell.font
                    cell.font = Font(
                        name=style.font_name if style.font_name is not None else cur_font.name,
                        size=style.font_size if style.font_size is not None else cur_font.size,
                        bold=style.bold if style.bold is not None else cur_font.bold,
                        italic=style.italic if style.italic is not None else cur_font.italic,
                        color=font_color if font_color is not None else cur_font.color,
                    )

                if fill_color is not None:
                    cell.fill = PatternFill(
                        fill_type="solid", start_color=fill_color, end_color=fill_color
                    )

                if any(
                    v is not None
                    for v in (style.horizontal_alignment, style.vertical_alignment, style.wrap_text)
                ):
                    cur_align = cell.alignment
                    cell.alignment = Alignment(
                        horizontal=(
                            style.horizontal_alignment
                            if style.horizontal_alignment is not None
                            else cur_align.horizontal
                        ),
                        vertical=(
                            style.vertical_alignment
                            if style.vertical_alignment is not None
                            else cur_align.vertical
                        ),
                        wrap_text=(
                            style.wrap_text if style.wrap_text is not None else cur_align.wrap_text
                        ),
                    )

                if style.number_format is not None:
                    cell.number_format = style.number_format

                if style.border_style is not None:
                    if style.border_style == "none":
                        cell.border = Border()
                    else:
                        side = Side(style=style.border_style, color="000000")
                        cell.border = Border(left=side, right=side, top=side, bottom=side)

        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
    finally:
        wb.close()

    return {
        "affected_range": format_range_ref(min_col, min_row, max_col, max_row),
        "cells_formatted": total_cells,
        "backup_path": backup_rel,
    }


def format_header(
    file_name: str,
    sheet_name: str,
    *,
    header_row: int = 1,
    fill_color: str = "1F4E78",
    font_color: str = "FFFFFF",
    font_size: int = 11,
    bold: bool = True,
    freeze_header: bool = True,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Style a worksheet header row and optionally freeze panes below it."""
    cfg = settings or get_settings()
    require_write_access(cfg)
    if header_row < 1:
        raise InvalidInputError("header_row must be >= 1.")

    norm_fill = _normalize_hex_color(fill_color)
    norm_font = _normalize_hex_color(font_color)

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        max_col = ws.max_column or 1
        side = Side(style="thin", color="D9D9D9")
        border = Border(left=side, right=side, top=side, bottom=side)

        for c in range(1, max_col + 1):
            cell = ws.cell(row=header_row, column=c)
            cell.font = Font(bold=bold, size=font_size, color=norm_font)
            cell.fill = PatternFill(fill_type="solid", start_color=norm_fill, end_color=norm_fill)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border

        if freeze_header:
            ws.freeze_panes = f"A{header_row + 1}"

        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
    finally:
        wb.close()

    return {
        "affected_range": format_range_ref(1, header_row, max_col, header_row),
        "columns_formatted": max_col,
        "freeze_panes": f"A{header_row + 1}" if freeze_header else None,
        "backup_path": backup_rel,
    }


def auto_adjust_columns(
    file_name: str,
    sheet_name: str,
    *,
    min_width: float = 10.0,
    max_width: float = 50.0,
    padding: float = 3.0,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Automatically adjust column widths based on cell content lengths."""
    cfg = settings or get_settings()
    require_write_access(cfg)
    if min_width <= 0 or max_width < min_width:
        raise InvalidInputError("Invalid width bounds: require 0 < min_width <= max_width.")

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    adjusted: dict[str, float] = {}
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        for col_idx in range(1, (ws.max_column or 0) + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for row_idx in range(1, (ws.max_row or 0) + 1):
                val = ws.cell(row=row_idx, column=col_idx).value
                if val is not None:
                    # Use longest line if multi-line string
                    text = str(val)
                    line_max = max((len(line) for line in text.splitlines()), default=0)
                    if line_max > max_len:
                        max_len = line_max

            width = round(max(min_width, min(max_width, max_len + padding)), 2)
            ws.column_dimensions[col_letter].width = width
            adjusted[col_letter] = width

        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
    finally:
        wb.close()

    return {
        "columns_adjusted": len(adjusted),
        "widths": adjusted,
        "backup_path": backup_rel,
    }


def apply_conditional_formatting(
    file_name: str,
    sheet_name: str,
    cell_range: str,
    rule: ConditionalFormatRule,
    *,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Apply a conditional formatting rule to a range (FR-036)."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    min_col, min_row, max_col, max_row = parse_range_ref(cell_range)
    norm_range = format_range_ref(min_col, min_row, max_col, max_row)
    fill_hex = _normalize_hex_color(rule.fill_color)
    font_hex = _normalize_hex_color(rule.font_color) if rule.font_color else None

    fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
    font = Font(color=font_hex) if font_hex else None

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        rt = rule.rule_type
        if rt == "color_scale":
            cf_rule = ColorScaleRule(
                start_type="min",
                start_color="F8696B",
                mid_type="percentile",
                mid_value=50,
                mid_color="FFEB84",
                end_type="max",
                end_color="63BE7B",
            )
        elif rt in {"greater_than", "less_than", "equal"}:
            if len(rule.values) != 1:
                raise InvalidInputError(f"Rule '{rt}' requires exactly 1 threshold value.")
            op_map = {"greater_than": "greaterThan", "less_than": "lessThan", "equal": "equal"}
            cf_rule = CellIsRule(
                operator=op_map[rt], formula=[str(rule.values[0])], fill=fill, font=font
            )
        elif rt == "between":
            if len(rule.values) != 2:
                raise InvalidInputError("Rule 'between' requires exactly 2 threshold values.")
            cf_rule = CellIsRule(
                operator="between",
                formula=[str(rule.values[0]), str(rule.values[1])],
                fill=fill,
                font=font,
            )
        elif rt == "contains_text":
            if len(rule.values) != 1:
                raise InvalidInputError("Rule 'contains_text' requires 1 search string.")
            top_left = f"{get_column_letter(min_col)}{min_row}"
            escaped = str(rule.values[0]).replace('"', '""')
            cf_rule = FormulaRule(
                formula=[f'ISNUMBER(SEARCH("{escaped}",{top_left}))'],
                fill=fill,
                font=font,
            )
        else:
            raise InvalidInputError(f"Unsupported conditional formatting rule_type: '{rt}'.")

        ws.conditional_formatting.add(norm_range, cf_rule)
        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
    finally:
        wb.close()

    return {
        "affected_range": norm_range,
        "rule_type": rt,
        "backup_path": backup_rel,
    }


def create_chart(
    file_name: str,
    sheet_name: str,
    chart_type: str,
    data_range: str,
    *,
    categories_range: str | None = None,
    title: str | None = None,
    position: str = "E2",
    x_axis_title: str | None = None,
    y_axis_title: str | None = None,
    titles_from_data: bool = True,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Create a bar, column, line, pie, or scatter chart on a worksheet."""
    cfg = settings or get_settings()
    require_write_access(cfg)

    ctype = chart_type.strip().lower()
    if ctype not in {"bar", "column", "line", "pie", "scatter"}:
        raise InvalidInputError(
            f"Unsupported chart_type '{chart_type}'. Supported types: bar, column, line, pie, scatter."
        )

    d_min_col, d_min_row, d_max_col, d_max_row = parse_range_ref(data_range)
    parse_cell_ref(position)
    anchor = position.strip().upper()

    c_bounds = parse_range_ref(categories_range) if categories_range else None

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)

        data_ref = Reference(
            ws,
            min_col=d_min_col,
            min_row=d_min_row,
            max_col=d_max_col,
            max_row=d_max_row,
        )

        if ctype in {"bar", "column"}:
            chart = BarChart()
            chart.type = "col" if ctype == "column" else "bar"
            chart.add_data(data_ref, titles_from_data=titles_from_data)
            if c_bounds:
                cat_ref = Reference(
                    ws,
                    min_col=c_bounds[0],
                    min_row=c_bounds[1],
                    max_col=c_bounds[2],
                    max_row=c_bounds[3],
                )
                chart.set_categories(cat_ref)
        elif ctype == "line":
            chart = LineChart()
            chart.add_data(data_ref, titles_from_data=titles_from_data)
            if c_bounds:
                cat_ref = Reference(
                    ws,
                    min_col=c_bounds[0],
                    min_row=c_bounds[1],
                    max_col=c_bounds[2],
                    max_row=c_bounds[3],
                )
                chart.set_categories(cat_ref)
        elif ctype == "pie":
            chart = PieChart()
            chart.add_data(data_ref, titles_from_data=titles_from_data)
            if c_bounds:
                cat_ref = Reference(
                    ws,
                    min_col=c_bounds[0],
                    min_row=c_bounds[1],
                    max_col=c_bounds[2],
                    max_row=c_bounds[3],
                )
                chart.set_categories(cat_ref)
        else:
            # scatter requires xvalues (categories_range) and yvalues (data_range)
            if not c_bounds:
                raise InvalidInputError(
                    "Scatter charts require categories_range for the X-axis values."
                )
            chart = ScatterChart()
            xvalues = Reference(
                ws,
                min_col=c_bounds[0],
                min_row=c_bounds[1],
                max_col=c_bounds[2],
                max_row=c_bounds[3],
            )
            series = Series(data_ref, xvalues, title_from_data=titles_from_data)
            chart.series.append(series)

        if title:
            chart.title = title
        if x_axis_title and hasattr(chart, "x_axis"):
            chart.x_axis.title = x_axis_title
        if y_axis_title and hasattr(chart, "y_axis"):
            chart.y_axis.title = y_axis_title

        ws.add_chart(chart, anchor)
        backup_rel = atomic_save_workbook(wb, path, settings=cfg, backup=True)
    finally:
        wb.close()

    return {
        "chart_type": ctype,
        "title": title,
        "data_range": format_range_ref(d_min_col, d_min_row, d_max_col, d_max_row),
        "categories_range": (
            format_range_ref(*c_bounds) if c_bounds else None
        ),
        "position": anchor,
        "backup_path": backup_rel,
    }
