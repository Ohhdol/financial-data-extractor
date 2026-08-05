import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook
from modules.excel_builder import _write_cover


def test_write_cover_still_shows_company_and_period():
    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "테스트기업", "K", "KRW", 1.0, [2020, 2021], "2026-08-05 12:00:00")
    all_values = [c.value for row in ws.iter_rows() for c in row if c.value]
    assert any("테스트기업" in str(v) for v in all_values)
    assert any("FY2020" in str(v) and "FY2021" in str(v) for v in all_values)


def test_write_cover_no_yahoo_region_label():
    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "회사", "K", "KRW", 1.0, [2020], "2026-08-05")
    all_values = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
    assert not any("Yahoo" in v for v in all_values)
