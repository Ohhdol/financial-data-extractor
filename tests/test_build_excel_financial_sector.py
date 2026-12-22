# tests/test_build_excel_financial_sector.py — ADR 0029: N/A cells on the Financial Metrics sheet
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
import modules.excel_builder as excel_builder

# Modeled on NH투자증권 FY2023/24: no revenue total, but the rows a securities
# firm does disclose. 발행사채(long_term_debt) − cash is what used to render as a
# confidently wrong 순차입금.
_YEAR_DATA = {
    2023: {"operating_income": 725_757e6, "net_income": 553_048e6, "sga": 952_720e6,
           "total_assets": 56_697_893e6, "total_liabilities": 49_084_465e6,
           "stockholders_equity": 7_613_428e6, "ppe": 182_713e6,
           "long_term_debt": 2_914_953e6, "cash": 2_175_480e6,
           "operating_cashflow": -1_154_046e6, "capex": -41_213e6,
           "interest_expense": 820_967e6},
    2024: {"operating_income": 901_069e6, "net_income": 686_638e6, "sga": 1_110_899e6,
           "total_assets": 62_427_065e6, "total_liabilities": 54_307_696e6,
           "stockholders_equity": 8_119_369e6, "ppe": 138_608e6,
           "long_term_debt": 2_850_402e6, "cash": 1_584_469e6,
           "operating_cashflow": -4_196_698e6, "capex": -32_136e6,
           "interest_expense": 938_662e6},
}


def _build(tmp_path, sector, year_data=None, **kw):
    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트증권", region="K",
        currency_original="KRW", year_data=year_data or _YEAR_DATA,
        valid_years=[2023, 2024], raw_by_year_dart=None, krw_rate=1.0,
        log=lambda *a, **k: None, sector=sector, **kw)
    return load_workbook(path)


def _row(ws, label_prefix):
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if v and str(v).startswith(label_prefix):
            return [ws.cell(row=r, column=c).value for c in (2, 3)]
    raise AssertionError(f"row {label_prefix!r} not found")


def test_financial_sector_misleading_metrics_render_na_not_numbers(tmp_path):
    ws = _build(tmp_path, "financial")["Financial Metrics"]
    for label in ("순차입금", "FCF", "이자보상배율", "매출", "영업이익률", "재고자산"):
        assert _row(ws, label) == ["N/A", "N/A"], label


def test_financial_sector_keeps_applicable_metrics_as_numbers(tmp_path):
    ws = _build(tmp_path, "financial")["Financial Metrics"]
    assert _row(ws, "영업이익") == [725_757, 901_069]
    assert _row(ws, "ROE(%)") == [round(553_048 / 7_613_428 * 100, 2),
                                   round(686_638 / 8_119_369 * 100, 2)]


def test_financial_sector_applicable_but_undisclosed_stays_dash_not_na(tmp_path):
    # ADR 0029: N/A means "meaningless for the industry"; `–` means "applicable, no data".
    no_sga = {y: {k: v for k, v in d.items() if k != "sga"} for y, d in _YEAR_DATA.items()}
    ws = _build(tmp_path, "financial", year_data=no_sga)["Financial Metrics"]
    assert _row(ws, "판관비") == ["–", "–"]


def test_unclassified_sector_output_is_unchanged(tmp_path):
    # Control: without a sector the old behavior — numbers, never "N/A".
    ws = _build(tmp_path, None)["Financial Metrics"]
    assert _row(ws, "순차입금")[0] == round((2_914_953 - 2_175_480), 0)
    assert _row(ws, "FCF")[0] == round(-1_154_046 - 41_213, 0)
    values = [c.value for row in ws.iter_rows() for c in row]
    assert "N/A" not in values


def test_financial_sector_skips_ev_ebitda_snapshot_and_price_lookup(monkeypatch, tmp_path):
    # 순차입금 and EBITDA are both N/A for Financial-sector filers, so EV/EBITDA
    # can't be computed — don't spend the network call either.
    def boom(*a, **k):
        raise AssertionError("price lookup must not run for a Financial-sector filer")
    monkeypatch.setattr(excel_builder.price_lookup, "get_market_cap", boom)
    ws = _build(tmp_path, "financial", price_lookup_identifier="005940")["Financial Metrics"]
    assert not any(h and "시가총액" in str(h) for h in [c.value for c in ws[2]])
