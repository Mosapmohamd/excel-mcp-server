"""Unified structured response models and JSON serialization helpers."""

from __future__ import annotations

import math
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from typing import Any

import numpy as np
from pydantic import BaseModel, Field

from src.core.exceptions import ExcelMCPError


class ErrorDetail(BaseModel):
    """Structured error entry inside ToolResponse."""

    code: str
    message: str
    details: dict[str, Any] = Field(default_factory=dict)


class ToolResponse(BaseModel):
    """Standardized response envelope across all Excel MCP tools (BRD §12.4)."""

    success: bool
    message: str
    file_name: str | None = None
    sheet_name: str | None = None
    data: Any = None
    metadata: dict[str, Any] = Field(default_factory=dict)
    errors: list[ErrorDetail] = Field(default_factory=list)


def serialize_value(val: Any) -> Any:
    """Convert Python/Excel/NumPy/pandas values into clean JSON-serializable primitives."""
    if val is None:
        return None
    if isinstance(val, bool):
        return val
    if isinstance(val, (np.bool_,)):
        return bool(val)
    if isinstance(val, (int, np.integer)):
        return int(val)
    if isinstance(val, (float, np.floating)):
        f = float(val)
        if math.isnan(f) or math.isinf(f):
            return None
        return f
    if isinstance(val, Decimal):
        return float(val)
    if isinstance(val, datetime):
        return val.isoformat()
    if isinstance(val, date):
        return val.isoformat()
    if isinstance(val, time):
        return val.isoformat()
    if isinstance(val, timedelta):
        return str(val)
    if isinstance(val, dict):
        return {str(k): serialize_value(v) for k, v in val.items()}
    if isinstance(val, (list, tuple)):
        return [serialize_value(item) for item in val]
    # Handle pandas NaT / NA gracefully
    if type(val).__name__ in {"NaTType", "NAType"}:
        return None
    return val


def success_response(
    message: str,
    *,
    file_name: str | None = None,
    sheet_name: str | None = None,
    data: Any = None,
    metadata: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Build a serialized successful ToolResponse dict."""
    resp = ToolResponse(
        success=True,
        message=message,
        file_name=file_name,
        sheet_name=sheet_name,
        data=serialize_value(data),
        metadata=serialize_value(metadata or {}),
        errors=[],
    )
    return resp.model_dump()


def error_response(
    exc: Exception,
    *,
    file_name: str | None = None,
    sheet_name: str | None = None,
) -> dict[str, Any]:
    """Build a serialized error ToolResponse dict without exposing internal stack traces."""
    if isinstance(exc, ExcelMCPError):
        err = ErrorDetail(code=exc.code, message=exc.message, details=serialize_value(exc.details))
        msg = exc.message
    else:
        err = ErrorDetail(
            code="INTERNAL_ERROR",
            message="An unexpected error occurred while processing the request.",
            details={"error_type": type(exc).__name__},
        )
        msg = err.message

    resp = ToolResponse(
        success=False,
        message=msg,
        file_name=file_name,
        sheet_name=sheet_name,
        data=None,
        metadata={},
        errors=[err],
    )
    return resp.model_dump()
