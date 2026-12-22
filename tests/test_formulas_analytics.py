"""Tests for formulas, numerical calculations, and dataset analytics."""

from __future__ import annotations

from pathlib import Path

from src.services import analytics_service, excel_reader, formula_service


def test_apply_formula_honesty(sample_workbook: Path) -> None:
    res = formula_service.apply_formula("sales.xlsx", "Sales", "G2", "D2*E2", recalculate=False)
    assert res["formula"] == "=D2*E2"
    assert res["formula_status"] == "unavailable"
    assert res["calculated_values"] is None


def test_calculations(sample_workbook: Path) -> None:
    s = formula_service.calculate_sum("sales.xlsx", "Sales", "D2:D7")
    assert s["sum"] == 59.0
    assert s["numeric_count"] == 6
    assert s["formula_status"] == "none"

    avg = formula_service.calculate_average("sales.xlsx", "Sales", "D2:D7")
    assert round(avg["average"], 2) == 9.83

    mm = formula_service.calculate_min_max("sales.xlsx", "Sales", "D2:D7")
    assert mm["min"] == 4.0
    assert mm["max"] == 15.0

    cnt = formula_service.count_values("sales.xlsx", "Sales", "E2:E7")
    assert cnt["total_cells"] == 6
    assert cnt["numeric_count"] == 5
    assert cnt["blank_count"] == 1

    # Formula sheet reports unavailable formulas clearly
    f_sum = formula_service.calculate_sum("sales.xlsx", "Formulas", "C2:C4")
    assert f_sum["formula_status"] == "unavailable"
    assert f_sum["unavailable_formulas"] == 3
    assert f_sum["warning"] is not None


def test_analytics_and_summary(sample_workbook: Path) -> None:
    analysis = analytics_service.analyze_dataset("sales.xlsx", "Sales")
    assert analysis["rows_count"] == 6
    assert analysis["columns_count"] == 6
    assert analysis["duplicate_rows"] == 1
    assert analysis["total_missing_cells"] == 2

    missing = analytics_service.detect_missing_values("sales.xlsx", "Sales")
    assert missing["total_missing_cells"] == 2
    by_col = {c["column"]: c["missing_count"] for c in missing["columns"]}
    assert by_col["Region"] == 1
    assert by_col["Revenue"] == 1

    stats = analytics_service.calculate_statistics("sales.xlsx", "Sales", columns=["Quantity", "Revenue"])
    assert stats["statistics"]["Quantity"]["sum"] == 59.0
    assert stats["statistics"]["Revenue"]["count"] == 5

    summary = analytics_service.generate_summary(
        "sales.xlsx",
        "Sales",
        group_by=["Month"],
        aggregations={"Revenue": ["sum", "mean"], "Quantity": "sum"},
        output_sheet="MonthlySummary",
    )
    assert summary["groups_count"] == 3
    assert summary["output_sheet"] == "MonthlySummary"
    assert "MonthlySummary" in excel_reader.list_sheets("sales.xlsx")["sheets"]
