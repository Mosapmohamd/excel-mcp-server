"""Typed domain exceptions mapped to structured MCP error responses."""

from __future__ import annotations

from typing import Any


class ExcelMCPError(Exception):
    """Base exception for all Excel MCP Server errors."""

    code: str = "EXCEL_MCP_ERROR"

    def __init__(
        self,
        message: str,
        *,
        code: str | None = None,
        details: dict[str, Any] | None = None,
    ) -> None:
        super().__init__(message)
        self.message = message
        if code is not None:
            self.code = code
        self.details = details or {}


class WorkbookNotFoundError(ExcelMCPError):
    code = "FILE_NOT_FOUND"


class UnsupportedFormatError(ExcelMCPError):
    code = "UNSUPPORTED_FORMAT"


class WorksheetNotFoundError(ExcelMCPError):
    code = "WORKSHEET_NOT_FOUND"


class InvalidRangeError(ExcelMCPError):
    code = "INVALID_RANGE"


class WorkspaceSecurityError(ExcelMCPError):
    code = "PERMISSION_DENIED"


class ReadOnlyModeError(ExcelMCPError):
    code = "READ_ONLY_MODE"


class ConfirmationRequiredError(ExcelMCPError):
    code = "CONFIRMATION_REQUIRED"


class FileLockedError(ExcelMCPError):
    code = "FILE_LOCKED"


class InvalidInputError(ExcelMCPError):
    code = "INVALID_INPUT"


class FileSizeLimitError(ExcelMCPError):
    code = "FILE_SIZE_LIMIT_EXCEEDED"


class FormulaUnavailableError(ExcelMCPError):
    code = "FORMULA_RESULT_UNAVAILABLE"


class SaveFailureError(ExcelMCPError):
    code = "SAVE_FAILURE"
