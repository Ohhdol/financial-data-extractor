import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook
from modules.excel_builder import write_period_sheet


def test_write_period_sheet_renders_title_and_period_headers():
    wb = Workbook()
    ws = wb.active
    row_defs = [
        ("revenue", "매출액 (Revenue)", "total", "krw"),
        ("cogs", "매출원가 (COGS)", "data", "krw"),
    ]
    values = {
        "FY2020": {"revenue": 1000.0, "cogs": 600.0},
        "FY2021": {"revenue": 1200.0, "cogs": 650.0},
    }
    write_period_sheet(
        ws, "손익계산서 (Income Statement)", "테스트기업",
        ["FY2020", "FY2021"], row_defs, values, "2026-08-05 12:00:00",
    )
    assert "테스트기업" in ws.cell(row=1, column=1).value
    assert "손익계산서" in ws.cell(row=1, column=1).value


def test_write_period_sheet_writes_correct_values_and_labels():
    wb = Workbook()
    ws = wb.active
    row_defs = [("revenue", "매출액 (Revenue)", "total", "krw")]
    values = {"FY2020": {"revenue": 1000.0}, "FY2021": {"revenue": 1200.0}}
    write_period_sheet(
        ws, "IS", "회사", ["FY2020", "FY2021"], row_defs, values, "2026-08-05",
    )
    # Row 2 = period header row, Row 3 = first data row (see Step 3 layout)
    header_row = [c.value for c in ws[2]]
    assert "FY2020" in header_row
    assert "FY2021" in header_row
    data_row = [c.value for c in ws[3]]
    assert 1000.0 in data_row
    assert 1200.0 in data_row


def test_write_period_sheet_blank_row_type_stays_empty():
    wb = Workbook()
    ws = wb.active
    row_defs = [
        ("revenue", "매출액", "total", "krw"),
        (None, "", "blank", "krw"),
        ("cogs", "매출원가", "data", "krw"),
    ]
    values = {"FY2020": {"revenue": 1000.0, "cogs": 600.0}}
    write_period_sheet(ws, "IS", "회사", ["FY2020"], row_defs, values, "2026-08-05")
    # blank row (row 4, since row 3 = revenue) must have no label text
    assert ws.cell(row=4, column=1).value in (None, "")


def test_write_period_sheet_missing_value_renders_dash():
    wb = Workbook()
    ws = wb.active
    row_defs = [("revenue", "매출액", "total", "krw")]
    values = {"FY2020": {}}  # revenue missing for this period
    write_period_sheet(ws, "IS", "회사", ["FY2020"], row_defs, values, "2026-08-05")
    assert ws.cell(row=3, column=2).value == "–"


def test_write_period_sheet_pct_row_uses_pct_number_format():
    wb = Workbook()
    ws = wb.active
    row_defs = [("margin", "영업이익률", "data", "pct")]
    values = {"FY2020": {"margin": 12.5}}
    write_period_sheet(ws, "IS", "회사", ["FY2020"], row_defs, values, "2026-08-05")
    assert "%" in ws.cell(row=3, column=2).number_format


def test_write_period_sheet_pct_format_does_not_double_scale():
    """Regression test: calc_metrics()'s _pct() already multiplies values by
    100 (e.g. 61.02 meaning "61.02%"). If the pct number format is Excel's
    native '%' format code (unquoted), Excel multiplies by 100 AGAIN on
    display, turning 61.02 into "6102.0%". The format must quote the "%"
    literal instead so the stored value is shown as-is."""
    wb = Workbook()
    ws = wb.active
    row_defs = [("cost_ratio", "원가비율", "data", "pct")]
    values = {"FY2020": {"cost_ratio": 61.02}}
    write_period_sheet(ws, "IS", "회사", ["FY2020"], row_defs, values, "2026-08-05")
    cell = ws.cell(row=3, column=2)
    assert cell.value == 61.02
    assert '"%"' in cell.number_format, (
        f"pct format must quote the % literal, not use Excel's "
        f"auto-multiplying percent code — got: {cell.number_format!r}"
    )


def test_write_period_sheet_section_row_writes_bold_label_no_data_cells():
    wb = Workbook()
    ws = wb.active
    row_defs = [
        ("revenue", "매출액", "total", "krw"),
        (None, "━━ 섹션 헤더 ━━", "section", "krw"),
        ("cogs", "매출원가", "data", "krw"),
    ]
    values = {
        "FY2020": {"revenue": 1000.0, "cogs": 600.0},
        "FY2021": {"revenue": 1200.0, "cogs": 650.0},
    }
    write_period_sheet(
        ws, "IS", "회사", ["FY2020", "FY2021"], row_defs, values, "2026-08-05"
    )
    # section row should be row 4 (title=1, headers=2, revenue=3, section=4)
    section_row = 4
    # Verify section label is bold
    assert ws.cell(row=section_row, column=1).font.bold is True
    # Verify section label text
    assert "섹션 헤더" in ws.cell(row=section_row, column=1).value
    # Verify period columns have NO value (section rows skip data-cell writing)
    assert ws.cell(row=section_row, column=2).value is None
    assert ws.cell(row=section_row, column=3).value is None


def test_write_period_sheet_subtotal_row_writes_bold_label_and_values():
    wb = Workbook()
    ws = wb.active
    row_defs = [
        ("revenue", "매출액", "data", "krw"),
        ("cogs", "매출원가", "data", "krw"),
        ("gross_profit", "매출총이익", "subtotal", "krw"),
    ]
    values = {
        "FY2020": {"revenue": 1000.0, "cogs": 600.0, "gross_profit": 400.0},
        "FY2021": {"revenue": 1200.0, "cogs": 650.0, "gross_profit": 550.0},
    }
    write_period_sheet(
        ws, "IS", "회사", ["FY2020", "FY2021"], row_defs, values, "2026-08-05"
    )
    # subtotal row should be row 5 (title=1, headers=2, revenue=3, cogs=4, subtotal=5)
    subtotal_row = 5
    # Verify subtotal label is bold
    assert ws.cell(row=subtotal_row, column=1).font.bold is True
    # Verify subtotal label text
    assert "매출총이익" in ws.cell(row=subtotal_row, column=1).value
    # Verify subtotal values are written correctly
    assert ws.cell(row=subtotal_row, column=2).value == 400.0
    assert ws.cell(row=subtotal_row, column=3).value == 550.0


def test_write_period_sheet_renders_snapshot_column_when_provided():
    wb = Workbook()
    ws = wb.active
    row_defs = [
        ("revenue", "매출액", "total", "krw"),
        ("ev_ebitda", "EV/EBITDA", "data", "ratio"),
    ]
    values = {"FY2020": {"revenue": 1000.0}, "FY2021": {"revenue": 1200.0}}
    write_period_sheet(
        ws, "Metrics", "회사", ["FY2020", "FY2021"], row_defs, values, "2026-08-05",
        snapshot_label="시가총액 산정일: 2026-08-05",
        snapshot_values={"ev_ebitda": 8.4},
    )
    header_row = [c.value for c in ws[2]]
    assert "시가총액 산정일: 2026-08-05" in header_row
    # ev_ebitda is row 4 (row 3 = revenue); snapshot col is last column (4)
    assert ws.cell(row=4, column=4).value == 8.4
    # revenue row's snapshot cell must stay blank — revenue isn't a snapshot metric
    assert ws.cell(row=3, column=4).value in (None, "–")


def test_write_period_sheet_omits_snapshot_column_when_label_is_none():
    wb = Workbook()
    ws = wb.active
    row_defs = [("revenue", "매출액", "total", "krw")]
    values = {"FY2020": {"revenue": 1000.0}}
    write_period_sheet(
        ws, "Metrics", "회사", ["FY2020"], row_defs, values, "2026-08-05",
        snapshot_label=None, snapshot_values=None,
    )
    # only 1 period column + label column = 2 total columns; nothing in column 3
    assert ws.cell(row=2, column=3).value is None
