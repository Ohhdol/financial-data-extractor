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


def test_write_cover_metrics_description_makes_no_false_formula_claim():
    """The Cover sheet ships inside every generated workbook, so stale copy
    there is user-visible. It claimed "23개 재무지표 (수식 포함)": the count is
    stale after ADR 0021's ten new metrics, and ADR 0025 writes literal
    computed values, not live Excel formulas."""
    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "회사", "K", "KRW", 1.0, [2020], "2026-08-05")
    all_values = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
    metrics_row = [v for v in all_values if "Financial Metrics" in v]
    assert metrics_row, "Cover sheet must still list the Financial Metrics sheet"
    joined = " ".join(all_values)
    assert "수식" not in joined, (
        "the Cover sheet must not claim the metrics sheet contains Excel formulas "
        "(ADR 0025: literal computed values)"
    )
    assert "23개" not in joined, (
        "don't hardcode a metric count on the Cover sheet — it drifts"
    )


def test_write_cover_shows_missing_years_warning():
    """When a requested year has no disclosed DART/EDGAR data (a real gap,
    not a bug), Cover must surface it instead of leaving silent blank rows
    downstream in every other sheet — the user's explicit ask after finding
    unexplained blanks in a real 한국투자증권 output: '예외 처리 좀 해줘.
    다음 비슷해도 같은 상황 안나오게끔'."""
    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "회사", "K", "KRW", 1.0, [2023, 2024, 2025], "2026-08-06",
                 missing_years=[2020, 2021, 2022])
    all_values = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
    warning_row = [v for v in all_values if "데이터 없음" in v]
    assert warning_row, "missing years must produce a visible warning row on Cover"
    joined = " ".join(all_values)
    assert "FY2020" in joined and "FY2021" in joined and "FY2022" in joined


def test_write_cover_no_warning_when_no_years_missing():
    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "회사", "K", "KRW", 1.0, [2023, 2024, 2025], "2026-08-06",
                 missing_years=None)
    all_values = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
    assert not any("데이터 없음" in v for v in all_values)
