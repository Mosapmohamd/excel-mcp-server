"""Pandas-powered tabular data filtering, sorting, deduplication, and analytics service."""

from __future__ import annotations

from typing import Any

import numpy as np
import pandas as pd

from src.core.config import Settings, get_settings
from src.core.exceptions import InvalidInputError
from src.core.security import (
    atomic_save_workbook,
    require_write_access,
    resolve_workspace_path,
)
from src.schemas.requests import FilterCondition, SortRule
from src.utils.file_validator import get_worksheet_or_raise, safe_load_workbook, validate_sheet_name
from src.utils.range_parser import parse_range_ref

_ALLOWED_AGG_MAP = {
    "sum": "sum",
    "mean": "mean",
    "avg": "mean",
    "average": "mean",
    "count": "count",
    "min": "min",
    "max": "max",
    "median": "median",
}


def _load_dataframe(
    file_name: str,
    sheet_name: str,
    *,
    header_row: int = 1,
    cell_range: str | None = None,
    settings: Settings | None = None,
) -> tuple[pd.DataFrame, list[str]]:
    """Load a worksheet or range into a pandas DataFrame using cached values."""
    cfg = settings or get_settings()
    if header_row < 1:
        raise InvalidInputError("header_row must be >= 1.")

    path = resolve_workspace_path(file_name, settings=cfg, must_exist=True)
    wb = safe_load_workbook(path, read_only=True, data_only=True)
    try:
        ws = get_worksheet_or_raise(wb, sheet_name)
        if cell_range:
            min_col, min_row, max_col, max_row = parse_range_ref(cell_range)
        else:
            if not ws.max_row or not ws.max_column:
                return pd.DataFrame(), []
            min_col, min_row = 1, header_row
            max_col, max_row = ws.max_column, ws.max_row

        rows = [
            list(r)
            for r in ws.iter_rows(
                min_row=min_row,
                max_row=max_row,
                min_col=min_col,
                max_col=max_col,
                values_only=True,
            )
        ]
    finally:
        wb.close()

    if not rows:
        return pd.DataFrame(), []

    raw_headers = rows[0]
    seen: dict[str, int] = {}
    headers: list[str] = []
    for idx, h in enumerate(raw_headers):
        base = str(h).strip() if h is not None and str(h).strip() else f"Column_{idx + 1}"
        if base in seen:
            seen[base] += 1
            col_name = f"{base}_{seen[base]}"
        else:
            seen[base] = 0
            col_name = base
        headers.append(col_name)

    data_rows = rows[1:]
    # Drop completely empty trailing rows
    data_rows = [r for r in data_rows if any(v is not None and v != "" for v in r)]

    df = pd.DataFrame(data_rows, columns=headers)
    return df, headers


def _validate_columns(df: pd.DataFrame, columns: list[str]) -> None:
    missing = [c for c in columns if c not in df.columns]
    if missing:
        raise InvalidInputError(
            f"Column(s) not found: {', '.join(missing)}. Available columns: {', '.join(df.columns)}.",
            details={"missing_columns": missing, "available_columns": list(df.columns)},
        )


def _df_to_records(df: pd.DataFrame) -> list[dict[str, Any]]:
    """Convert DataFrame to clean JSON-ready records with None for NaN/NaT."""
    cleaned = df.replace({np.nan: None})
    return cleaned.to_dict(orient="records")


def filter_data(
    file_name: str,
    sheet_name: str,
    conditions: list[FilterCondition],
    *,
    combine: str = "and",
    header_row: int = 1,
    cell_range: str | None = None,
    offset: int = 0,
    limit: int | None = None,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Filter tabular worksheet rows using one or more structured conditions."""
    cfg = settings or get_settings()
    if not conditions:
        raise InvalidInputError("At least one filter condition is required.")
    if combine not in {"and", "or"}:
        raise InvalidInputError("combine must be 'and' or 'or'.")
    if offset < 0:
        raise InvalidInputError("offset must be >= 0.")
    effective_limit = cfg.max_rows if limit is None else limit
    if effective_limit < 1:
        raise InvalidInputError("limit must be >= 1.")

    df, headers = _load_dataframe(
        file_name, sheet_name, header_row=header_row, cell_range=cell_range, settings=cfg
    )
    if df.empty:
        return {
            "columns": headers,
            "records": [],
            "matched_rows": 0,
            "total_rows": 0,
            "returned_rows": 0,
            "has_more": False,
        }

    _validate_columns(df, [c.column for c in conditions])

    masks: list[pd.Series] = []
    for cond in conditions:
        series = df[cond.column]
        op = cond.operator
        val = cond.value

        if op == "is_null":
            mask = series.isna() | (series.astype(str).str.strip() == "")
        elif op == "not_null":
            mask = ~(series.isna() | (series.astype(str).str.strip() == ""))
        elif op in {"contains", "not_contains", "startswith", "endswith"}:
            if val is None:
                raise InvalidInputError(f"Operator '{op}' requires a non-null string value.")
            str_s = series.fillna("").astype(str)
            target = str(val)
            if not cond.case_sensitive:
                str_s = str_s.str.lower()
                target = target.lower()
            if op == "contains":
                mask = str_s.str.contains(target, regex=False)
            elif op == "not_contains":
                mask = ~str_s.str.contains(target, regex=False)
            elif op == "startswith":
                mask = str_s.str.startswith(target)
            else:
                mask = str_s.str.endswith(target)
        elif op == "in":
            if not isinstance(val, list):
                raise InvalidInputError("Operator 'in' requires a list of values.")
            if not cond.case_sensitive and all(isinstance(v, str) for v in val):
                lower_targets = {v.lower() for v in val}
                mask = series.astype(str).str.lower().isin(lower_targets)
            else:
                mask = series.isin(val)
        elif op in {"==", "!="}:
            if isinstance(val, str) and not cond.case_sensitive:
                eq = series.fillna("").astype(str).str.lower() == val.lower()
            else:
                eq = series == val
            mask = eq if op == "==" else ~eq
        else:
            # Numeric / ordered comparison
            num_series = pd.to_numeric(series, errors="coerce")
            try:
                num_val = float(val)
                comp_series = num_series
                comp_val: Any = num_val
            except (TypeError, ValueError):
                comp_series = series.astype(str)
                comp_val = str(val)

            if op == ">":
                mask = comp_series > comp_val
            elif op == ">=":
                mask = comp_series >= comp_val
            elif op == "<":
                mask = comp_series < comp_val
            else:
                mask = comp_series <= comp_val

        masks.append(mask.fillna(False))

    combined_mask = masks[0]
    for m in masks[1:]:
        combined_mask = (combined_mask & m) if combine == "and" else (combined_mask | m)

    filtered = df[combined_mask]
    matched_total = len(filtered)
    page = filtered.iloc[offset : offset + effective_limit]

    return {
        "columns": headers,
        "records": _df_to_records(page),
        "matched_rows": matched_total,
        "total_rows": len(df),
        "returned_rows": len(page),
        "offset": offset,
        "limit": effective_limit,
        "has_more": (offset + len(page)) < matched_total,
    }


def sort_data(
    file_name: str,
    sheet_name: str,
    sort_rules: list[SortRule],
    *,
    header_row: int = 1,
    cell_range: str | None = None,
    write_back: bool = False,
    output_sheet: str | None = None,
    offset: int = 0,
    limit: int | None = None,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Sort tabular data by one or more columns, optionally saving to sheet."""
    cfg = settings or get_settings()
    if not sort_rules:
        raise InvalidInputError("At least one sort rule is required.")
    effective_limit = cfg.max_rows if limit is None else limit

    df, headers = _load_dataframe(
        file_name, sheet_name, header_row=header_row, cell_range=cell_range, settings=cfg
    )
    if df.empty:
        return {
            "columns": headers,
            "records": [],
            "total_rows": 0,
            "written_to_sheet": None,
            "backup_path": None,
        }

    cols = [r.column for r in sort_rules]
    asc = [r.ascending for r in sort_rules]
    _validate_columns(df, cols)

    sorted_df = df.sort_values(by=cols, ascending=asc, na_position="last", kind="mergesort")

    written_sheet: str | None = None
    backup_rel: str | None = None
    if write_back or output_sheet:
        require_write_access(cfg)
        target_sheet = validate_sheet_name(output_sheet) if output_sheet else sheet_name
        backup_rel = _write_dataframe_to_sheet(
            file_name, target_sheet, sorted_df, header_row=1 if output_sheet else header_row, settings=cfg
        )
        written_sheet = target_sheet

    page = sorted_df.iloc[offset : offset + effective_limit]
    return {
        "columns": headers,
        "records": _df_to_records(page),
        "total_rows": len(sorted_df),
        "returned_rows": len(page),
        "has_more": (offset + len(page)) < len(sorted_df),
        "written_to_sheet": written_sheet,
        "backup_path": backup_rel,
    }


def remove_duplicates(
    file_name: str,
    sheet_name: str,
    *,
    subset_columns: list[str] | None = None,
    keep: str = "first",
    header_row: int = 1,
    confirm: bool = False,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Detect and optionally remove duplicate rows from a worksheet.

    When confirm=False, returns a non-destructive preview of duplicate counts and samples.
    When confirm=True, removes duplicates in-place with automatic backup and atomic save.
    """
    cfg = settings or get_settings()
    if keep not in {"first", "last"}:
        raise InvalidInputError("keep must be 'first' or 'last'.")

    df, headers = _load_dataframe(file_name, sheet_name, header_row=header_row, settings=cfg)
    if df.empty:
        return {
            "applied": False,
            "rows_before": 0,
            "duplicates_found": 0,
            "rows_after": 0,
            "sample_duplicates": [],
            "backup_path": None,
        }

    if subset_columns:
        _validate_columns(df, subset_columns)

    dup_mask = df.duplicated(subset=subset_columns, keep=keep)
    dup_count = int(dup_mask.sum())
    sample_dups = _df_to_records(df[dup_mask].head(10))

    if not confirm:
        return {
            "applied": False,
            "confirmation_required": True,
            "message": (
                f"Preview only: found {dup_count} duplicate row(s). "
                "Re-run with confirm=true to permanently remove them."
            ),
            "rows_before": len(df),
            "duplicates_found": dup_count,
            "rows_after": len(df) - dup_count,
            "subset_columns": subset_columns or headers,
            "sample_duplicates": sample_dups,
            "backup_path": None,
        }

    require_write_access(cfg)
    deduped = df[~dup_mask]
    backup_rel = _write_dataframe_to_sheet(
        file_name, sheet_name, deduped, header_row=header_row, settings=cfg
    )
    return {
        "applied": True,
        "rows_before": len(df),
        "duplicates_removed": dup_count,
        "rows_after": len(deduped),
        "subset_columns": subset_columns or headers,
        "backup_path": backup_rel,
    }


def analyze_dataset(
    file_name: str,
    sheet_name: str,
    *,
    header_row: int = 1,
    cell_range: str | None = None,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Perform comprehensive tabular analysis: schema, types, missing values, duplicates, numeric summary."""
    cfg = settings or get_settings()
    df, headers = _load_dataframe(
        file_name, sheet_name, header_row=header_row, cell_range=cell_range, settings=cfg
    )
    if df.empty:
        return {
            "rows_count": 0,
            "columns_count": len(headers),
            "columns": [],
            "duplicate_rows": 0,
            "total_missing_cells": 0,
        }

    total_rows = len(df)
    column_profiles: list[dict[str, Any]] = []
    total_missing = 0

    for col in df.columns:
        s = df[col]
        is_missing = s.isna() | (s.astype(str).str.strip() == "")
        missing_count = int(is_missing.sum())
        total_missing += missing_count
        non_null = s[~is_missing]

        numeric_s = pd.to_numeric(non_null, errors="coerce")
        is_numeric = len(non_null) > 0 and numeric_s.notna().all()

        profile: dict[str, Any] = {
            "name": col,
            "inferred_type": "numeric" if is_numeric else str(s.dtype),
            "non_null_count": int(len(non_null)),
            "missing_count": missing_count,
            "missing_pct": round((missing_count / total_rows) * 100, 2) if total_rows else 0.0,
            "unique_count": int(non_null.nunique(dropna=True)),
            "sample_values": list(non_null.head(3).tolist()),
        }
        if is_numeric and len(numeric_s) > 0:
            profile["min"] = float(numeric_s.min())
            profile["max"] = float(numeric_s.max())
            profile["mean"] = round(float(numeric_s.mean()), 4)
            profile["sum"] = round(float(numeric_s.sum()), 4)
        column_profiles.append(profile)

    dup_rows = int(df.duplicated().sum())
    return {
        "rows_count": total_rows,
        "columns_count": len(headers),
        "duplicate_rows": dup_rows,
        "total_missing_cells": total_missing,
        "columns": column_profiles,
    }


def generate_summary(
    file_name: str,
    sheet_name: str,
    group_by: list[str],
    aggregations: dict[str, list[str] | str],
    *,
    header_row: int = 1,
    cell_range: str | None = None,
    output_sheet: str | None = None,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Group tabular data and compute aggregations, optionally writing a summary worksheet."""
    cfg = settings or get_settings()
    if not group_by:
        raise InvalidInputError("group_by must include at least one column name.")
    if not aggregations:
        raise InvalidInputError(
            "aggregations must map column names to metrics (e.g., {'Revenue': ['sum', 'mean']})."
        )

    df, _ = _load_dataframe(
        file_name, sheet_name, header_row=header_row, cell_range=cell_range, settings=cfg
    )
    if df.empty:
        return {"columns": [], "records": [], "groups_count": 0, "output_sheet": None, "backup_path": None}

    _validate_columns(df, group_by)
    _validate_columns(df, list(aggregations.keys()))

    normalized_aggs: dict[str, list[str]] = {}
    for col, funcs in aggregations.items():
        func_list = [funcs] if isinstance(funcs, str) else list(funcs)
        if not func_list:
            raise InvalidInputError(f"No aggregation metrics provided for column '{col}'.")
        mapped: list[str] = []
        for fn in func_list:
            key = fn.strip().lower()
            if key not in _ALLOWED_AGG_MAP:
                raise InvalidInputError(
                    f"Unsupported aggregation '{fn}'. Supported: {', '.join(sorted(_ALLOWED_AGG_MAP))}."
                )
            mapped.append(_ALLOWED_AGG_MAP[key])
        normalized_aggs[col] = mapped
        # Ensure numeric coercion for numerical aggregations
        if any(m in {"sum", "mean", "min", "max", "median"} for m in mapped):
            df[col] = pd.to_numeric(df[col], errors="coerce")

    grouped = df.groupby(group_by, dropna=False).agg(normalized_aggs)
    # Flatten MultiIndex columns cleanly
    grouped.columns = [f"{col}_{fn}" for col, fn in grouped.columns]
    summary_df = grouped.reset_index()

    backup_rel: str | None = None
    created_sheet: str | None = None
    if output_sheet:
        require_write_access(cfg)
        valid_out = validate_sheet_name(output_sheet)
        backup_rel = _write_dataframe_to_sheet(
            file_name, valid_out, summary_df, header_row=1, settings=cfg
        )
        created_sheet = valid_out

    return {
        "columns": list(summary_df.columns),
        "records": _df_to_records(summary_df),
        "groups_count": len(summary_df),
        "output_sheet": created_sheet,
        "backup_path": backup_rel,
    }


def detect_missing_values(
    file_name: str,
    sheet_name: str,
    *,
    columns: list[str] | None = None,
    header_row: int = 1,
    cell_range: str | None = None,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Identify missing/blank values across selected or all columns."""
    cfg = settings or get_settings()
    df, headers = _load_dataframe(
        file_name, sheet_name, header_row=header_row, cell_range=cell_range, settings=cfg
    )
    if df.empty:
        return {
            "total_rows": 0,
            "total_missing_cells": 0,
            "columns": [],
        }

    target_cols = columns if columns else list(df.columns)
    _validate_columns(df, target_cols)

    total_rows = len(df)
    total_missing = 0
    col_reports: list[dict[str, Any]] = []

    for col in target_cols:
        s = df[col]
        mask = s.isna() | (s.astype(str).str.strip() == "")
        count = int(mask.sum())
        total_missing += count
        # Convert 0-based dataframe index to 1-based Excel row number
        missing_excel_rows = [int(idx) + header_row + 1 for idx in df.index[mask].tolist()[:25]]
        col_reports.append(
            {
                "column": col,
                "missing_count": count,
                "missing_pct": round((count / total_rows) * 100, 2) if total_rows else 0.0,
                "sample_missing_rows": missing_excel_rows,
            }
        )

    return {
        "total_rows": total_rows,
        "total_missing_cells": total_missing,
        "columns": col_reports,
    }


def calculate_statistics(
    file_name: str,
    sheet_name: str,
    *,
    columns: list[str] | None = None,
    header_row: int = 1,
    cell_range: str | None = None,
    settings: Settings | None = None,
) -> dict[str, Any]:
    """Calculate descriptive statistics for numeric columns."""
    cfg = settings or get_settings()
    df, _ = _load_dataframe(
        file_name, sheet_name, header_row=header_row, cell_range=cell_range, settings=cfg
    )
    if df.empty:
        return {"statistics": {}, "skipped_non_numeric_columns": []}

    target_cols = columns if columns else list(df.columns)
    _validate_columns(df, target_cols)

    stats: dict[str, dict[str, Any]] = {}
    skipped: list[str] = []

    for col in target_cols:
        num_s = pd.to_numeric(df[col], errors="coerce").dropna()
        if num_s.empty:
            skipped.append(col)
            continue
        stats[col] = {
            "count": int(num_s.count()),
            "sum": float(num_s.sum()),
            "mean": float(num_s.mean()),
            "std": float(num_s.std(ddof=1)) if len(num_s) > 1 else 0.0,
            "min": float(num_s.min()),
            "q25": float(num_s.quantile(0.25)),
            "median": float(num_s.median()),
            "q75": float(num_s.quantile(0.75)),
            "max": float(num_s.max()),
        }

    return {
        "statistics": stats,
        "skipped_non_numeric_columns": skipped,
    }


def _write_dataframe_to_sheet(
    file_name: str,
    sheet_name: str,
    df: pd.DataFrame,
    *,
    header_row: int = 1,
    settings: Settings,
) -> str | None:
    """Write a DataFrame (headers + rows) into a new or existing worksheet atomically."""
    path = resolve_workspace_path(file_name, settings=settings, must_exist=True, for_write=True)
    wb = safe_load_workbook(path, read_only=False, data_only=False)
    try:
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            # Clear existing rows from header_row downwards
            if ws.max_row >= header_row:
                ws.delete_rows(header_row, ws.max_row - header_row + 1)
        else:
            ws = wb.create_sheet(title=sheet_name)

        # Write header
        for c_idx, col_name in enumerate(df.columns, start=1):
            ws.cell(row=header_row, column=c_idx, value=str(col_name))

        # Write rows
        clean_df = df.replace({np.nan: None})
        for r_offset, row_vals in enumerate(clean_df.itertuples(index=False, name=None), start=1):
            for c_idx, val in enumerate(row_vals, start=1):
                if isinstance(val, (np.integer,)):
                    val = int(val)
                elif isinstance(val, (np.floating,)):
                    val = float(val)
                elif isinstance(val, (np.bool_,)):
                    val = bool(val)
                ws.cell(row=header_row + r_offset, column=c_idx, value=val)

        return atomic_save_workbook(wb, path, settings=settings, backup=True)
    finally:
        wb.close()
