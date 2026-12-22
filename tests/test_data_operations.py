"""Tests for reading, writing, searching, filtering, sorting, and deduplication."""

from __future__ import annotations

from pathlib import Path

from src.schemas.requests import FilterCondition, SortRule
from src.services import analytics_service, excel_reader, excel_writer


def test_read_range_and_pagination(sample_workbook: Path) -> None:
    rows, meta = excel_reader.read_range("sales.xlsx", "Sales", cell_range="A1:E7", offset=0, limit=3)
    assert len(rows) == 3
    assert rows[0] == ["Month", "Product", "Region", "Quantity", "Revenue"]
    assert meta["has_more"] is True
    assert meta["total_rows"] == 7
    assert meta["formula_status"] == "none"

    rows2, meta2 = excel_reader.read_range("sales.xlsx", "Sales", cell_range="A1:E7", offset=3, limit=10)
    assert len(rows2) == 4
    assert meta2["has_more"] is False


def test_read_range_reports_uncalculated_formulas(sample_workbook: Path) -> None:
    # Uncalculated formulas saved by openpyxl have None cached values
    rows, meta = excel_reader.read_range("sales.xlsx", "Formulas", include_formulas=False)
    assert meta["has_formulas"] is True
    assert meta["formula_status"] == "unavailable"
    assert meta["formula_summary"]["unavailable_count"] == 4
    assert rows[1][2] is None  # not fabricated

    # Requesting formula expressions returns raw strings
    f_rows, f_meta = excel_reader.read_range("sales.xlsx", "Formulas", include_formulas=True)
    assert f_rows[1][2] == "=B2*2"
    assert f_meta["has_formulas"] is True


def test_write_update_append_and_find(sample_workbook: Path) -> None:
    excel_writer.write_range(
        "sales.xlsx",
        "NewData",
        "A1",
        [["Item", "Price"], ["Alpha", 100], ["Beta", 200]],
        create_sheet_if_missing=True,
    )
    upd = excel_writer.update_cell("sales.xlsx", "NewData", "B2", 150)
    assert upd["previous_value"] == 100
    assert upd["new_value"] == 150

    app = excel_writer.append_rows("sales.xlsx", "NewData", [["Gamma", 300]])
    assert app["rows_appended"] == 1
    assert app["start_row"] == 4

    found = excel_reader.find_data("sales.xlsx", "NewData", "gamma", case_sensitive=False)
    assert found["match_count"] == 1
    assert found["matches"][0]["cell"] == "A4"


def test_filter_sort_and_deduplicate(sample_workbook: Path) -> None:
    filtered = analytics_service.filter_data(
        "sales.xlsx",
        "Sales",
        [FilterCondition(column="Quantity", operator="<", value=10)],
    )
    assert filtered["matched_rows"] == 3

    sorted_res = analytics_service.sort_data(
        "sales.xlsx",
        "Sales",
        [SortRule(column="Quantity", ascending=False)],
        output_sheet="SortedSales",
    )
    assert sorted_res["written_to_sheet"] == "SortedSales"
    assert sorted_res["records"][0]["Quantity"] == 15

    # Preview deduplication (non-destructive)
    preview = analytics_service.remove_duplicates("sales.xlsx", "Sales", confirm=False)
    assert preview["applied"] is False
    assert preview["duplicates_found"] == 1
    assert preview["rows_before"] == 6
    assert preview["rows_after"] == 5

    # Apply deduplication
    applied = analytics_service.remove_duplicates("sales.xlsx", "Sales", confirm=True)
    assert applied["applied"] is True
    assert applied["duplicates_removed"] == 1
    assert applied["rows_after"] == 5
    assert applied["backup_path"] is not None
