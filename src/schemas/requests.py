"""Pydantic input schemas for complex Excel MCP tool parameters."""

from __future__ import annotations

from typing import Any, Literal

from pydantic import BaseModel, Field


class FilterCondition(BaseModel):
    """A single column filter predicate."""

    column: str = Field(..., description="Column header name to filter on.")
    operator: Literal[
        "==",
        "!=",
        ">",
        ">=",
        "<",
        "<=",
        "contains",
        "not_contains",
        "startswith",
        "endswith",
        "in",
        "is_null",
        "not_null",
    ] = Field(..., description="Comparison operator.")
    value: Any = Field(
        default=None,
        description="Target value (ignored for is_null/not_null; list for 'in').",
    )
    case_sensitive: bool = Field(
        default=False,
        description="Whether string comparisons are case-sensitive.",
    )


class SortRule(BaseModel):
    """A single column sort specification."""

    column: str = Field(..., description="Column header name to sort by.")
    ascending: bool = Field(default=True, description="True for ascending, False for descending.")


class CellFormatStyle(BaseModel):
    """Styling properties for cells or ranges."""

    font_name: str | None = Field(default=None, description="Font family (e.g., 'Calibri', 'Arial').")
    font_size: int | None = Field(default=None, ge=6, le=72, description="Font size in points.")
    bold: bool | None = Field(default=None, description="Bold text.")
    italic: bool | None = Field(default=None, description="Italic text.")
    font_color: str | None = Field(
        default=None,
        description="Font hex color (e.g., 'FFFFFF' or '#1F4E78').",
    )
    fill_color: str | None = Field(
        default=None,
        description="Solid background fill hex color (e.g., 'D9E1F2' or '#D9E1F2').",
    )
    horizontal_alignment: Literal["left", "center", "right", "justify"] | None = Field(
        default=None,
        description="Horizontal text alignment.",
    )
    vertical_alignment: Literal["top", "center", "bottom"] | None = Field(
        default=None,
        description="Vertical text alignment.",
    )
    wrap_text: bool | None = Field(default=None, description="Enable text wrapping.")
    number_format: str | None = Field(
        default=None,
        description="Excel number format string (e.g., '#,##0.00', '0.0%', 'yyyy-mm-dd').",
    )
    border_style: Literal["thin", "medium", "thick", "double", "dashed", "none"] | None = Field(
        default=None,
        description="Border style applied to all four sides of each cell.",
    )


class ConditionalFormatRule(BaseModel):
    """Conditional formatting rule specification."""

    rule_type: Literal[
        "greater_than",
        "less_than",
        "equal",
        "between",
        "contains_text",
        "color_scale",
    ] = Field(..., description="Type of conditional formatting rule.")
    values: list[Any] = Field(
        default_factory=list,
        description="Threshold values (1 value for >/</=, 2 values for between, 1 string for contains_text).",
    )
    fill_color: str = Field(
        default="FFF2CC",
        description="Highlight fill hex color for matching cells.",
    )
    font_color: str | None = Field(
        default=None,
        description="Optional font hex color for matching cells.",
    )
