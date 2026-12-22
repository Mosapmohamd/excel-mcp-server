"""Workbook loading, extension checks, and sheet name validation."""

from __future__ import annotations

import re
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from src.core.exceptions import (
    FileLockedError,
    InvalidInputError,
    UnsupportedFormatError,
    WorksheetNotFoundError,
)

# Excel sheet name rules: max 31 chars, cannot contain : \ / ? * [ ] or be blank
_INVALID_SHEET_CHARS_RE = re.compile(r"[:\\/?*\[\]]")


def validate_sheet_name(sheet_name: str) -> str:
    """Validate an Excel worksheet name according to Excel's naming rules."""
    if not isinstance(sheet_name, str) or not sheet_name.strip():
        raise InvalidInputError("Worksheet name must be a non-empty string.")

    name = sheet_name.strip()
    if len(name) > 31:
        raise InvalidInputError(
            f"Worksheet name '{name}' exceeds Excel's 31-character limit.",
            details={"length": len(name), "max_length": 31},
        )
    if _INVALID_SHEET_CHARS_RE.search(name):
        raise InvalidInputError(
            f"Worksheet name '{name}' contains invalid characters (: \\ / ? * [ ])."
        )
    if name.startswith("'") or name.endswith("'"):
        raise InvalidInputError(
            f"Worksheet name '{name}' cannot begin or end with an apostrophe (')."
        )
    return name


def get_worksheet_or_raise(wb: Workbook, sheet_name: str):
    """Return the requested worksheet or raise WorksheetNotFoundError with available names."""
    if sheet_name not in wb.sheetnames:
        raise WorksheetNotFoundError(
            f"Worksheet '{sheet_name}' not found. Available worksheets: {', '.join(wb.sheetnames)}.",
            details={"available_sheets": list(wb.sheetnames)},
        )
    return wb[sheet_name]


def safe_load_workbook(
    path: Path,
    *,
    read_only: bool = False,
    data_only: bool = False,
) -> Workbook:
    """Load an Excel workbook safely without executing macros.

    Converts openpyxl/OS exceptions into structured ExcelMCPError subclasses.
    """
    keep_vba = path.suffix.lower() == ".xlsm" and not read_only
    try:
        return load_workbook(
            filename=path,
            read_only=read_only,
            data_only=data_only,
            keep_vba=keep_vba,
        )
    except PermissionError as exc:
        raise FileLockedError(
            f"Cannot open '{path.name}': the file is locked or permission was denied."
        ) from exc
    except (InvalidFileException, BadZipFile, KeyError) as exc:
        raise UnsupportedFormatError(
            f"File '{path.name}' is corrupted or not a valid OpenXML (.xlsx/.xlsm) workbook."
        ) from exc
    except OSError as exc:
        raise FileLockedError(
            f"Unable to read '{path.name}': {exc.strerror or 'OS file access error'}."
        ) from exc
