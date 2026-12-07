#!/usr/bin/env python3
"""
Excel controller roundtrip test using isolated pytest tmp_path (never writes to ~/Desktop).
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent / "src"))

from controllers.excel_controller import ExcelController


@pytest.mark.asyncio
async def test_excel_operations(tmp_path):
    """Verify workbook creation, sheet addition, writes, formulas, charts, and isolated save/close."""
    excel = ExcelController()
    workbook = await excel.create_workbook(title="Test Workbook")
    workbook_id = workbook["workbook_id"]
    try:
        worksheet = await excel.add_worksheet(workbook_id=workbook_id, sheet_name="Sales Data")
        assert worksheet["sheet_name"] == "Sales Data"

        await excel.write_cell(
            workbook_id=workbook_id,
            sheet_name="Sheet1",
            cell="A1",
            value="Product",
            formatting={"bold": True, "font_size": 14},
        )
        await excel.write_range(
            workbook_id=workbook_id,
            sheet_name="Sales Data",
            start_cell="A1",
            data=[
                ["Product", "Q1", "Q2", "Q3", "Q4"],
                ["Laptops", 100, 150, 200, 180],
                ["Tablets", 80, 90, 110, 120],
                ["Phones", 200, 250, 300, 350],
            ],
            formatting={"bold": True},
        )
        fml = await excel.add_formula(
            workbook_id=workbook_id,
            sheet_name="Sales Data",
            cell="F2",
            formula="=SUM(B2:E2)",
        )
        assert fml["formula"] == "=SUM(B2:E2)"

        chart = await excel.create_chart(
            workbook_id=workbook_id,
            sheet_name="Sales Data",
            chart_type="bar",
            data_range="A1:E4",
            chart_title="Quarterly Sales",
            position="G2",
        )
        assert chart["status"] == "success"

        sheets = await excel.list_worksheets(workbook_id)
        assert sheets == ["Sheet1", "Sales Data"]

        save_path = tmp_path / "test_excel_output.xlsx"
        result = await excel.save_workbook(workbook_id=workbook_id, file_path=str(save_path))
        assert result["status"] == "success"
        assert save_path.exists()
    finally:
        await excel.close_workbook(workbook_id)


@pytest.mark.asyncio
async def test_key_value_and_dropdown_rows_never_misclassified_as_navy_header():
    """Verify Row 2 dropdown/text input rows (e.g. 'Active Scenario | Base' or 'Accounting Basis | US GAAP')
    are styled as Wall Street input cells (#0000FF) rather than a 2nd stacked navy header (#1F4E79)."""
    excel = ExcelController()
    wb = await excel.create_workbook(
        title="HeaderGuard",
        sheet_names=["Summary", "Assumptions", "MultiPeriod"],
        include_title_header=False,
    )
    wid = wb["workbook_id"]
    try:
        await excel.batch_write_ranges(
            workbook_id=wid,
            operations=[
                {
                    "sheet_name": "Summary",
                    "range": "A1:B3",
                    "data": [
                        ["Summary Metric", "Value ($)"],
                        ["Active Scenario", "Base"],
                        ["Quarterly Sales Grand Total", "='MultiPeriod'!C4"],
                    ],
                },
                {
                    "sheet_name": "Assumptions",
                    "range": "A1:C4",
                    "data": [
                        ["Parameter", "Value", "Notes"],
                        ["Accounting Basis", "US GAAP", "ASC 360"],
                        ["Corporate Tax Rate", 0.25, "Statutory"],
                        ["WACC", 0.105, "CAPM"],
                    ],
                },
                {
                    "sheet_name": "MultiPeriod",
                    "range": "A1:C4",
                    "data": [
                        [None, "Historical", "Projected"],
                        ["Line Item", "FY25A", "FY26E"],
                        ["Revenue", 100, 120],
                        ["Total", "=B3", "=C3"],
                    ],
                },
            ],
        )
        await excel.add_data_validation(
            workbook_id=wid,
            sheet_name="Summary",
            cell_range="B2",
            validation_type="list",
            formula1=["Base", "Upside", "Downside"],
        )
        fmt_res = await excel.batch_format_workbook(
            workbook_id=wid,
            operations=[
                {
                    "auto_color_financial_model": True,
                    "auto_fit_columns": True,
                    "freeze_panes": "auto",
                }
            ],
        )
        by_sheet = {s["sheet_name"]: s for s in fmt_res["sheets"]}
        assert by_sheet["Summary"]["freeze_panes"] == "B2"
        assert by_sheet["Assumptions"]["freeze_panes"] == "B2"
        assert by_sheet["MultiPeriod"]["freeze_panes"] == "B3"

        wb_obj = excel.active_workbooks[wid]["workbook_object"]
        sum_ws = wb_obj["Summary"]
        assert sum_ws["A1"].fill.start_color.rgb.endswith("1F4E79")
        assert not (sum_ws["A2"].fill.start_color.rgb or "").endswith("1F4E79")
        assert sum_ws["B2"].font.color.rgb.endswith("0000FF")
        assert sum_ws["B2"].fill.start_color.rgb.endswith("EEF4FF")
        assert sum_ws["B3"].font.color.rgb.endswith("008000")

        assump_ws = wb_obj["Assumptions"]
        assert assump_ws["A1"].fill.start_color.rgb.endswith("1F4E79")
        assert not (assump_ws["A2"].fill.start_color.rgb or "").endswith("1F4E79")
        assert assump_ws["B2"].font.color.rgb.endswith("0000FF")
    finally:
        await excel.close_workbook(wid)
