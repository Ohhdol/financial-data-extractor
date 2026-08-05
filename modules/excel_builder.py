"""
IB-Style Excel Builder
 - KRW 단위 (백만원) 표기
 - 전체 계정 목록 (full line items)
 - Metrics 시트: 수식 컬럼 + Excel cell-reference 수식
"""
from __future__ import annotations

import os
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
import yaml
from openpyxl import Workbook
from modules.dart_client import DART_ACCOUNT_MAP, _match as _dart_match
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side
)
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

# ── 색상 팔레트 (IB 스타일: 절제된 네이비/흑백) ─────────────────────
C_NAVY        = "0A1628"   # 최상위 헤더 배경
C_NAVY_MID    = "1A3A5C"   # 섹션 헤더
C_NAVY_LIGHT  = "2E6DA4"   # 서브섹션
C_STRIPE      = "F7F9FC"   # 짝수 행 연한 배경
C_SUBTOTAL_BG = "EBF0F7"   # 소계 행 배경
C_TOTAL_BG    = "D4E0EF"   # 합계 행 배경
C_WHITE       = "FFFFFF"
C_BLACK       = "000000"
C_GREY_TEXT   = "595959"
C_GREY_BORDER = "C8CDD4"
C_RED         = "C0392B"
C_GREEN       = "1A7A4A"
C_FORMULA_BG  = "FFFBEE"   # 수식 설명 컬럼 배경

# ── 폰트 ──────────────────────────────────────────────────────────
def _F(size=10, bold=False, color=C_BLACK, italic=False):
    return Font(name="Calibri", size=size, bold=bold,
                color=color, italic=italic)

F_TITLE      = _F(14, True, C_WHITE)
F_HDR        = _F(10, True, C_WHITE)
F_SECT       = _F(10, True, C_WHITE)
F_SUBSECT    = _F(10, True, C_WHITE)
F_LABEL      = _F(10, False, C_BLACK)
F_LABEL_IND  = _F(10, False, C_GREY_TEXT)  # 들여쓰기 항목
F_BOLD       = _F(10, True,  C_BLACK)
F_TOTAL      = _F(10, True,  C_NAVY_MID)
F_NUM        = _F(10, False, C_BLACK)
F_NUM_NEG    = _F(10, False, C_RED)
F_NUM_BOLD   = _F(10, True,  C_BLACK)
F_FORMULA    = _F(9,  False, "705000", italic=True)
F_SMALL      = _F(9,  False, C_GREY_TEXT)

# ── 정렬 ──────────────────────────────────────────────────────────
AL = Alignment(horizontal="left",   vertical="center")
AR = Alignment(horizontal="right",  vertical="center")
AC = Alignment(horizontal="center", vertical="center")
AW = Alignment(horizontal="left",   vertical="top", wrap_text=True)
AL2 = Alignment(horizontal="left",  vertical="center", indent=2)  # 들여쓰기

# ── 테두리 ────────────────────────────────────────────────────────
_thin  = Side(border_style="thin",   color=C_GREY_BORDER)
_med   = Side(border_style="medium", color=C_NAVY_MID)
_thick = Side(border_style="thick",  color=C_NAVY)
_none  = Side(border_style=None)

B_ROW   = Border(bottom=_thin)
B_SECT  = Border(bottom=_med)
B_TOTAL = Border(top=_med, bottom=_med)
B_TOP   = Border(top=_thin)
B_NONE  = Border()

# ── 채우기 ────────────────────────────────────────────────────────
def _fill(hex_color: str):
    return PatternFill("solid", fgColor=hex_color)

FILL_NAVY      = _fill(C_NAVY)
FILL_NAVY_MID  = _fill(C_NAVY_MID)
FILL_NAVY_LT   = _fill(C_NAVY_LIGHT)
FILL_STRIPE    = _fill(C_STRIPE)
FILL_SUBTOTAL  = _fill(C_SUBTOTAL_BG)
FILL_TOTAL     = _fill(C_TOTAL_BG)
FILL_WHITE     = _fill(C_WHITE)
FILL_FORMULA   = _fill(C_FORMULA_BG)
FILL_NONE      = PatternFill("none")

# ── 숫자 포맷 ─────────────────────────────────────────────────────
FMT_KRW   = '#,##0'            # ₩ 표기는 헤더에, 셀 값은 숫자로
FMT_PCT   = '0.0%'
FMT_PCT1  = '0.00%'
FMT_DAY   = '0.0"일"'
FMT_RATIO = '0.0x'
FMT_EPS   = '#,##0.00'

UNIT_DIVISOR = 1_000_000   # 백만원 단위

# EPS 등 per-share 지표는 UNIT_DIVISOR 나누지 않음 (이미 주당 단위)
PER_SHARE_KEYS = frozenset({"eps_basic", "eps_diluted"})

# ── 레이아웃 상수: 행 번호 (1-based) ──────────────────────────────
HDR_ROW   = 1   # 타이틀 행
META_ROW  = 2   # 메타정보 행
COL_HDR_ROW = 3 # 연도 헤더 행
DATA_START  = 4 # 데이터 시작 행

# 열 배치: A=라벨, B=수식설명(Metrics만), B(또는C)~= 연도 데이터
LABEL_COL  = 1
FORMULA_COL = 2   # Metrics 시트 전용


# ─────────────────────────────────────────────────────────────────
# 저수준 유틸
# ─────────────────────────────────────────────────────────────────

def _s(ws, r: int, c: int, val=None, font=None, fill=None,
       border=None, align=None, fmt=None):
    cell = ws.cell(row=r, column=c)
    if val is not None:
        cell.value = val
    if font:   cell.font       = font
    if fill:   cell.fill       = fill
    if border: cell.border     = border
    if align:  cell.alignment  = align
    if fmt:    cell.number_format = fmt
    return cell


def _merge_fill(ws, r: int, c1: int, c2: int, val, font, fill, align=AC):
    ws.merge_cells(start_row=r, start_column=c1,
                   end_row=r,   end_column=c2)
    _s(ws, r, c1, val, font=font, fill=fill, align=align)
    for c in range(c1+1, c2+1):
        _s(ws, r, c, fill=fill)


def _col_width(ws, col: int, width: float):
    ws.column_dimensions[get_column_letter(col)].width = width


def _row_height(ws, row: int, height: float):
    ws.row_dimensions[row].height = height


# ─────────────────────────────────────────────────────────────────
# IS / BS / CF 레이아웃 정의
# (key, label, row_type)
# row_type: 'data'|'total'|'subtotal'|'section'|'blank'|'indent'|'formula_row'
# ─────────────────────────────────────────────────────────────────

IS_LAYOUT = [
    # key                 label                              type
    ("revenue",           "매출액 (Revenue)",                "total"),
    ("cogs",              "매출원가 (Cost of Revenue)",       "indent"),
    ("gross_profit",      "매출총이익 (Gross Profit)",        "subtotal"),
    (None,                "",                                "blank"),
    ("sga",               "판매비와관리비 (SG&A)",             "indent"),
    ("rd_expense",        "연구개발비 (R&D)",                  "indent"),
    ("restructuring",     "구조조정비용 (Restructuring)",      "indent"),
    ("impairment",        "자산손상차손 (Impairment)",          "indent"),
    ("other_op_expense",  "기타 영업비용 (Other Op. Exp.)",    "indent"),
    (None,                "",                                "blank"),
    ("operating_income",  "영업이익 (Operating Income)",      "total"),
    (None,                "",                                "blank"),
    ("interest_income",   "이자수익 (Interest Income)",        "indent"),
    ("interest_expense",  "이자비용 (Interest Expense)",       "indent"),
    ("other_nonop",       "기타 영업외손익 (Other Non-op.)",   "indent"),
    ("pretax_income",     "법인세비용차감전이익 (Pre-tax)",     "subtotal"),
    ("income_tax",        "법인세비용 (Income Tax)",           "indent"),
    ("net_income",        "당기순이익 (Net Income)",           "total"),
    (None,                "",                                "blank"),
    ("eps_basic",         "기본주당이익 (EPS Basic)",          "data"),
    ("eps_diluted",       "희석주당이익 (EPS Diluted)",        "data"),
    ("shares_diluted",    "희석주식수 (Diluted Shares)",       "data"),
]

BS_LAYOUT = [
    (None,                "━━ ASSETS / 자산 ━━",             "section"),
    ("current_assets",    "유동자산 (Current Assets)",        "subtotal"),
    ("cash",              "  현금및현금성자산 (Cash)",          "indent"),
    ("short_term_investments", "  단기금융상품 (ST Invest.)",  "indent"),
    ("accounts_receivable","  매출채권 (Accounts Receivable)","indent"),
    ("inventory",         "  재고자산 (Inventory)",           "indent"),
    ("prepaid_other_current","  기타유동자산 (Other Current)", "indent"),
    (None,                "",                                "blank"),
    ("ppe",               "유형자산 (PP&E, net)",             "data"),
    ("ppe_gross",         "  유형자산 총액 (PP&E Gross)",      "indent"),
    ("accumulated_dep",   "  감가상각누계 (Accum. Depr.)",     "indent"),
    ("operating_lease_rou","  사용권자산 (ROU Asset)",         "indent"),
    ("goodwill",          "  영업권 (Goodwill)",              "indent"),
    ("intangible_assets", "  무형자산 (Intangibles)",          "indent"),
    ("long_term_investments","  장기투자자산 (LT Invest.)",    "indent"),
    ("deferred_tax_asset","  이연법인세자산 (DTA)",             "indent"),
    ("other_lt_assets",   "  기타비유동자산 (Other LT)",       "indent"),
    ("total_assets",      "자산총계 (Total Assets)",          "total"),
    (None,                "",                                "blank"),
    (None,                "━━ LIABILITIES / 부채 ━━",        "section"),
    ("current_liabilities","유동부채 (Current Liabilities)",  "subtotal"),
    ("accounts_payable",  "  매입채무 (Accounts Payable)",    "indent"),
    ("accrued_liabilities","  미지급비용 (Accrued Liab.)",     "indent"),
    ("deferred_revenue",  "  선수수익 (Deferred Revenue)",    "indent"),
    ("short_term_debt",   "  단기차입금 (ST Debt)",            "indent"),
    (None,                "",                                "blank"),
    ("long_term_debt",    "장기차입금 (Long-term Debt)",       "data"),
    ("deferred_revenue_lt","  장기선수수익 (LT Deferred Rev.)", "indent"),
    ("operating_lease_lt","  리스부채 (LT Lease)",             "indent"),
    ("deferred_tax_liab", "  이연법인세부채 (DTL)",             "indent"),
    ("other_lt_liabilities","  기타비유동부채 (Other LT)",     "indent"),
    ("total_liabilities", "부채총계 (Total Liabilities)",     "total"),
    (None,                "",                                "blank"),
    (None,                "━━ EQUITY / 자본 ━━",             "section"),
    ("common_stock",      "자본금 (Common Stock)",            "indent"),
    ("apic",              "주식발행초과금 (APIC)",              "indent"),
    ("retained_earnings", "이익잉여금 (Retained Earnings)",   "indent"),
    ("aoci",              "기타포괄손익 (AOCI)",               "indent"),
    ("treasury_stock",    "자기주식 (Treasury Stock)",         "indent"),
    ("stockholders_equity","자본총계 (Total Equity)",         "total"),
]

CF_LAYOUT = [
    (None,                "━━ OPERATING ACTIVITIES / 영업 ━━", "section"),
    ("net_income",        "  당기순이익 (Net Income)",         "indent"),
    ("dda",               "  감가상각 (D&A)",                  "indent"),
    ("sbc",               "  주식보상비용 (SBC)",               "indent"),
    ("change_ar",         "  매출채권 변동 (Δ AR)",             "indent"),
    ("change_inventory",  "  재고자산 변동 (Δ Inventory)",      "indent"),
    ("change_ap",         "  매입채무 변동 (Δ AP)",             "indent"),
    ("change_deferred_rev","  선수수익 변동 (Δ Deferred Rev.)", "indent"),
    ("other_op_cf",       "  기타 영업활동 (Other)",            "indent"),
    ("operating_cashflow","영업활동현금흐름 (Operating CF)",     "total"),
    (None,                "",                                "blank"),
    (None,                "━━ INVESTING ACTIVITIES / 투자 ━━","section"),
    ("capex",             "  유형자산취득 (CapEx)",             "indent"),
    ("acquisitions",      "  사업인수 (Acquisitions)",          "indent"),
    ("purchases_investments","  투자자산취득 (Invest. Purch.)", "indent"),
    ("proceeds_investments","  투자자산처분 (Invest. Proc.)",   "indent"),
    ("other_investing",   "  기타 투자활동 (Other)",            "indent"),
    ("investing_cashflow","투자활동현금흐름 (Investing CF)",     "total"),
    (None,                "",                                "blank"),
    (None,                "━━ FINANCING ACTIVITIES / 재무 ━━","section"),
    ("debt_issuance",     "  차입금 조달 (Debt Issued)",       "indent"),
    ("debt_repayment",    "  차입금 상환 (Debt Repaid)",        "indent"),
    ("dividends_paid",    "  배당금 지급 (Dividends)",          "indent"),
    ("buybacks",          "  자사주 매입 (Buybacks)",           "indent"),
    ("other_financing",   "  기타 재무활동 (Other)",            "indent"),
    ("financing_cashflow","재무활동현금흐름 (Financing CF)",     "total"),
    (None,                "",                                "blank"),
    ("fx_effect",         "환율변동효과 (FX Effect)",           "data"),
    ("ending_cash",       "기말현금 (Ending Cash)",             "data"),
    (None,                "",                                "blank"),
    # FCF는 수식으로 계산
    ("__fcf__",           "잉여현금흐름 (Free Cash Flow)",      "total"),
]

# Metrics 레이아웃 (label, formula_desc, numerator_key, denominator_key, fmt, higher_better)
# fmt: 'pct'|'krw'|'day'|'ratio'
METRICS_LAYOUT = [
    # ─ Section: 손익 (P&L)
    (None, "──── P&L / 손익", None, None, None, None),
    ("매출 (Revenue)",      "매출액",               "revenue",         None,              "krw",  True),
    ("매출원가 (COGS)",      "매출원가",              "cogs",            None,              "krw",  False),
    ("매출총이익 (Gross Profit)", "매출 - 원가",      "gross_profit_calc",None,             "krw",  True),
    ("판관비 (SG&A)",        "판매비와관리비",         "sga",             None,              "krw",  False),
    ("영업이익 (Oper. Inc.)","영업이익",              "operating_income",None,              "krw",  True),
    ("당기순이익 (Net Inc.)", "당기순이익",            "net_income",      None,              "krw",  True),
    # ─ Section: 재무상태
    (None, "──── Balance Sheet / 재무상태", None, None, None, None),
    ("매출채권 (AR)",         "매출채권",             "accounts_receivable",None,           "krw",  None),
    ("매입채무 (AP)",         "매입채무",             "accounts_payable",None,              "krw",  None),
    ("재고자산 (Inventory)", "재고자산",              "inventory",       None,              "krw",  None),
    ("유형자산 (PP&E)",       "유형자산",             "ppe",             None,              "krw",  None),
    ("자산총계 (Total Assets)","자산총계",            "total_assets",    None,              "krw",  True),
    # ─ Section: 현금흐름
    (None, "──── Cash Flow / 현금흐름", None, None, None, None),
    ("영업현금흐름 (OCF)",    "영업활동현금흐름",       "operating_cashflow",None,           "krw",  True),
    ("투자활동현금흐름 (ICF)","투자활동현금흐름",       "investing_cashflow",None,           "krw",  True),
    ("재무활동현금흐름 (CFF)","재무활동현금흐름",       "financing_cashflow",None,           "krw",  True),
    ("설비투자 (CapEx)",      "유형자산취득 (절대값)",   "capex",           None,              "krw",  False),
    ("FCF",                  "OCF − |CapEx|",         "fcf_calc",        None,              "krw",  True),
    # ─ Section: 수익성 비율
    (None, "──── Profitability / 수익성", None, None, None, None),
    ("매출총이익률 (Gross Margin)","매출총이익 ÷ 매출",  "gross_profit_calc","revenue",       "pct",  True),
    ("영업이익률 (Oper. Margin)", "영업이익 ÷ 매출",    "operating_income","revenue",        "pct",  True),
    ("순이익률 (Net Margin)",    "당기순이익 ÷ 매출",   "net_income",      "revenue",         "pct",  True),
    ("FCF 전환율 (FCF/Rev.)",   "FCF ÷ 매출",          "fcf_calc",        "revenue",         "pct",  True),
    # ─ Section: 성장률
    (None, "──── Growth / 성장률", None, None, None, None),
    ("매출성장률 (Rev. Growth)","(매출t ÷ 매출t-1) − 1","rev_growth",     None,              "pct",  True),
    ("영업이익성장률 (EBIT Growth)","(영업이익t ÷ t-1) − 1","oi_growth",  None,              "pct",  True),
    # ─ Section: 운전자본 효율
    (None, "──── Working Capital / 운전자본", None, None, None, None),
    ("DIO (재고회전일수)",    "재고자산 ÷ 매출원가 × 365","dio_calc",    None,              "day",  False),
    ("DSO (매출채권회전일수)","매출채권 ÷ 매출 × 365",  "dso_calc",      None,              "day",  False),
    ("DPO (매입채무회전일수)","매입채무 ÷ 매출원가 × 365","dpo_calc",   None,              "day",  True),
    ("CCC (현금전환주기)",    "DIO + DSO − DPO",       "ccc_calc",       None,              "day",  False),
    # ─ Section: 자산 효율
    (None, "──── Asset Efficiency / 자산효율", None, None, None, None),
    ("ROA (%)",               "당기순이익 ÷ 자산총계",  "net_income",      "total_assets",   "pct",  True),
    ("원가비율 (COGS/Rev.)",   "매출원가 ÷ 매출",       "cogs",            "revenue",         "pct",  False),
    ("판관비율 (SGA/Rev.)",    "판관비 ÷ 매출",         "sga",             "revenue",         "pct",  False),
    ("유형자산/매출",          "유형자산 ÷ 매출",        "ppe",             "revenue",         "pct",  False),
]


# ─────────────────────────────────────────────────────────────────
# 공통: 헤더 블록 + 연도 헤더
# ─────────────────────────────────────────────────────────────────

def _no_gridlines(ws):
    ws.sheet_view.showGridLines = False


def _write_sheet_header(ws, title: str, company: str, currency: str,
                        years: list[int], has_formula_col: bool,
                        extracted_at: str, unit_label: str = "단위: 백만원",
                        orig_currency: str = "KRW"):
    _no_gridlines(ws)
    n_year_cols = len(years)
    data_start_col = FORMULA_COL + 1 if has_formula_col else LABEL_COL + 1
    total_cols = data_start_col + n_year_cols - 1

    _row_height(ws, 1, 26)
    _row_height(ws, 2, 15)
    _row_height(ws, 3, 18)

    _merge_fill(ws, 1, 1, total_cols,
                f"{title}  |  {company}",
                F_TITLE, FILL_NAVY, AL)

    # 이미 KRW면 화살표 표기 없음
    if orig_currency and orig_currency != "KRW":
        currency_label = f"통화: {orig_currency} → KRW"
    else:
        currency_label = "통화: KRW"

    _s(ws, 2, 1, f"{unit_label}  ·  {currency_label}",
       font=F_SMALL, fill=FILL_NAVY_MID, align=AL)
    _s(ws, 2, 2, f"추출: {extracted_at}",
       font=F_SMALL, fill=FILL_NAVY_MID, align=AL)
    for c in range(3, total_cols + 1):
        _s(ws, 2, c, fill=FILL_NAVY_MID)

    _s(ws, 3, LABEL_COL, "계정과목",
       font=F_HDR, fill=FILL_NAVY_MID, align=AL, border=B_SECT)
    if has_formula_col:
        _s(ws, 3, FORMULA_COL, "산식",
           font=F_HDR, fill=FILL_NAVY_MID, align=AC, border=B_SECT)
    for j, yr in enumerate(years):
        col = data_start_col + j
        _s(ws, 3, col, f"FY{yr}",
           font=F_HDR, fill=FILL_NAVY_MID, align=AR, border=B_SECT)


def _col_widths(ws, has_formula_col: bool, n_years: int):
    ws.column_dimensions["A"].width = 38
    if has_formula_col:
        ws.column_dimensions["B"].width = 26
        start_c = 3
    else:
        start_c = 2
    for j in range(n_years):
        ws.column_dimensions[get_column_letter(start_c + j)].width = 16


def _freeze_panes(ws, has_formula_col: bool):
    ws.freeze_panes = ws.cell(
        row=DATA_START, column=FORMULA_COL + 1 if has_formula_col else LABEL_COL + 1
    )


# ─────────────────────────────────────────────────────────────────
# IS / BS / CF 시트 작성
# ─────────────────────────────────────────────────────────────────

def _write_statement_sheet(
    ws,
    layout: list,
    year_data: dict[int, dict],       # {year: {key: value (원화)}}
    valid_years: list[int],
    title: str,
    company: str,
    currency: str,
    extracted_at: str,
    fcf_by_year: dict[int, Optional[float]] = None,
) -> dict[str, int]:
    """
    시트 작성. 반환: {key: excel_row} (Metrics 수식 참조용)
    """
    _write_sheet_header(ws, title, company, currency, valid_years,
                        has_formula_col=False, extracted_at=extracted_at)
    _col_widths(ws, False, len(valid_years))
    _freeze_panes(ws, False)

    data_col_start = LABEL_COL + 1
    key_to_row: dict[str, int] = {}
    r = DATA_START

    for (key, label, row_type) in layout:
        _row_height(ws, r, 14 if row_type != "blank" else 6)

        if row_type == "blank":
            r += 1
            continue

        if row_type == "section":
            _s(ws, r, LABEL_COL, label,
               font=F_SECT, fill=FILL_NAVY_MID, align=AL, border=B_SECT)
            for j in range(len(valid_years)):
                _s(ws, r, data_col_start + j,
                   fill=FILL_NAVY_MID, border=B_SECT)
            r += 1
            continue

        # 데이터 행
        if key:
            key_to_row[key] = r

        fill = FILL_TOTAL if row_type == "total" else \
               FILL_SUBTOTAL if row_type == "subtotal" else \
               (FILL_STRIPE if r % 2 == 0 else FILL_WHITE)
        label_font = F_TOTAL if row_type in ("total", "subtotal") else \
                     F_LABEL_IND if row_type == "indent" else F_LABEL
        border = B_TOTAL if row_type == "total" else \
                 B_SECT  if row_type == "subtotal" else B_ROW

        # 들여쓰기
        align = AL2 if row_type == "indent" else AL

        _s(ws, r, LABEL_COL, label,
           font=label_font, fill=fill, border=border, align=align)

        for j, yr in enumerate(valid_years):
            col = data_col_start + j
            val: Optional[float] = None

            if key == "__fcf__":
                val = (fcf_by_year or {}).get(yr)
            elif key == "gross_profit":
                # Use directly-reported gross profit if available; else compute
                raw = year_data.get(yr, {}).get("gross_profit")
                if raw is not None:
                    val = raw / UNIT_DIVISOR
                else:
                    rev_raw  = year_data.get(yr, {}).get("revenue")
                    cogs_raw = year_data.get(yr, {}).get("cogs")
                    if rev_raw is not None and cogs_raw is not None:
                        val = (rev_raw - cogs_raw) / UNIT_DIVISOR
            elif key:
                raw = year_data.get(yr, {}).get(key)
                if raw is not None:
                    # EPS는 이미 per-share 단위 — UNIT_DIVISOR 나누지 않음
                    val = raw if key in PER_SHARE_KEYS else raw / UNIT_DIVISOR

            num_font = F_TOTAL if row_type in ("total", "subtotal") else \
                       (F_NUM_NEG if (val is not None and val < 0) else F_NUM)

            if val is None:
                _s(ws, r, col, "–", font=F_SMALL, fill=fill,
                   border=border, align=AC)
            else:
                num_fmt = FMT_EPS if key in PER_SHARE_KEYS else FMT_KRW
                _s(ws, r, col, val, font=num_font, fill=fill,
                   border=border, align=AR, fmt=num_fmt)

        r += 1

    return key_to_row


# ─────────────────────────────────────────────────────────────────
# Generic period-table writer
# ─────────────────────────────────────────────────────────────────

_ROW_FMT = {"krw": FMT_KRW, "pct": FMT_PCT, "day": FMT_DAY,
            "ratio": FMT_RATIO, "eps": FMT_EPS}


def write_period_sheet(
    ws,
    title: str,
    company: str,
    period_labels: list[str],
    row_defs: list[tuple],
    values: dict[str, dict],
    extracted_at: str,
    unit_label: str = "단위: 백만원",
    snapshot_label: Optional[str] = None,
    snapshot_values: Optional[dict] = None,
) -> None:
    """Generic table writer: opaque period-label columns, minimal uniform style.

    Layout: row 1 = title, row 2 = period headers, row 3+ = data rows.
    row_defs: (key, label, row_type, fmt). row_type in
    {"data","total","subtotal","section","blank"}; blank rows are skipped
    (no key lookup). fmt selects the number format for that row's cells.
    """
    _no_gridlines(ws)
    has_snapshot = snapshot_label is not None
    n_cols = 1 + len(period_labels) + (1 if has_snapshot else 0)

    _row_height(ws, 1, 22)
    _merge_fill(ws, 1, 1, n_cols, f"{title}  |  {company}  |  {unit_label}",
                F_TITLE, FILL_NAVY, AL)

    _s(ws, 2, 1, "계정과목", font=F_HDR, fill=FILL_NAVY_MID, align=AL, border=B_SECT)
    for j, label in enumerate(period_labels):
        _s(ws, 2, 2 + j, label, font=F_HDR, fill=FILL_NAVY_MID, align=AR, border=B_SECT)
    if has_snapshot:
        snap_col = 2 + len(period_labels)
        _s(ws, 2, snap_col, snapshot_label, font=F_HDR, fill=FILL_NAVY_MID,
           align=AR, border=B_SECT)

    r = 3
    for (key, label, row_type, fmt) in row_defs:
        if row_type == "blank":
            _row_height(ws, r, 6)
            r += 1
            continue

        is_bold = row_type in ("total", "subtotal", "section")
        label_font = F_BOLD if is_bold else F_LABEL
        border = B_TOTAL if row_type == "total" else B_ROW

        _s(ws, r, 1, label, font=label_font, border=border, align=AL)

        if row_type == "section":
            r += 1
            continue

        for j, period_label in enumerate(period_labels):
            col = 2 + j
            val = values.get(period_label, {}).get(key) if key else None
            if val is None:
                _s(ws, r, col, "–", font=F_SMALL, border=border, align=AC)
            else:
                num_font = F_BOLD if is_bold else (F_NUM_NEG if val < 0 else F_NUM)
                _s(ws, r, col, val, font=num_font, border=border,
                   align=AR, fmt=_ROW_FMT.get(fmt, FMT_KRW))

        if has_snapshot:
            snap_val = (snapshot_values or {}).get(key) if key else None
            if snap_val is None:
                _s(ws, r, snap_col, "–", font=F_SMALL, border=border, align=AC)
            else:
                _s(ws, r, snap_col, snap_val, font=F_NUM, border=border,
                   align=AR, fmt=_ROW_FMT.get(fmt, FMT_KRW))
        r += 1

    ws.column_dimensions["A"].width = 36
    for j in range(len(period_labels)):
        ws.column_dimensions[get_column_letter(2 + j)].width = 16
    if has_snapshot:
        ws.column_dimensions[get_column_letter(snap_col)].width = 20
    ws.freeze_panes = ws.cell(row=3, column=2)


# ─────────────────────────────────────────────────────────────────
# DART: 한국어 계정명 → 표준 키 매핑 (Metrics 수식 참조용)
# ─────────────────────────────────────────────────────────────────

def _dart_map_std_keys(raw_key_row: dict[str, int]) -> dict[str, int | tuple]:
    """
    DART 원시 시트의 {계정명: 행번호}를 {표준키: 행번호}로 변환.
    후보 우선순위대로 순회하여 짧은 후보("수익" 2자)가 긴 이름에 잘못 매칭되지 않도록
    길이 3자 미만인 후보는 완전일치일 때만 사용.

    sga 특수 처리: '판매비와관리비' 단일 계정이 없고 '판매비' + '관리비'가 별도 존재하면
    result["sga"] = (판매비_행, 관리비_행) 튜플로 저장 → 수식에서 합산.
    """
    result: dict[str, int | tuple] = {}
    for std_key, candidates in DART_ACCOUNT_MAP.items():
        if std_key.startswith("_"):   # _sga_selling 등 내부 키 스킵
            continue
        for cand in candidates:
            c = cand.replace(" ", "")
            for acct_nm, row_n in raw_key_row.items():
                nm = acct_nm.strip().replace(" ", "").replace(" ", "")
                if c == nm or (len(c) >= 3 and c in nm):
                    result[std_key] = row_n
                    break
            if std_key in result:
                break

    # sga fallback: 단일 계정 매핑 실패 시 판매비 + 관리비 행 튜플로 저장
    if "sga" not in result:
        selling_row = admin_row = None
        for acct_nm, row_n in raw_key_row.items():
            nm = acct_nm.strip().replace(" ", "").replace(" ", "")
            if nm == "판매비":
                selling_row = row_n
            elif nm == "관리비":
                admin_row = row_n
        if selling_row or admin_row:
            result["sga"] = (selling_row, admin_row)

    return result


# ─────────────────────────────────────────────────────────────────
# DART 원시 시트 (전체 계정, API가 반환한 그대로)
# ─────────────────────────────────────────────────────────────────

_LOSS_SUFFIX_RE = re.compile(r'\(손실\)$|\(손익\)$|\(이익\)$')

def _norm_acct_name(nm: str) -> str:
    """연도별 명칭 변동 통합.

    1. '(손실)' 등 K-IFRS suffix 제거
    2. 내부 공백 정규화: '계속영업 당기순이익' == '계속영업당기순이익'
    3. NBSP(\\xa0) 제거
    """
    nm = nm.strip().replace("\xa0", " ")
    nm = _LOSS_SUFFIX_RE.sub('', nm).strip()
    # 공백 정규화: 연속 공백 → 단일 공백 (표시는 원본 유지, 비교용 키는 별도)
    return nm


def _check_attribution_balance(
    yr_map: dict,
    stmt_key: str,
    valid_years: list,
    company: str,
    log,
) -> None:
    """IS: 지배+비지배귀속 == 당기순이익; BS: 지배자본+비지배자본 == 자본총계."""
    if stmt_key not in ("IS", "BS") or log is None:
        return

    TOLERANCE = 1.0  # 백만원

    def _norm(s: str) -> str:
        return s.replace(" ", "").replace("\xa0", "")

    def _find(d: dict, raw_labels: set) -> Optional[float]:
        norm_labels = {_norm(l) for l in raw_labels}
        for k, v in d.items():
            if _norm(k) in norm_labels and v is not None:
                return v
        return None

    if stmt_key == "IS":
        # yr_map 키가 _norm_acct_name() 적용 후이므로 '(손실)' suffix 없이 검색
        total_labels  = {"당기순이익", "연결당기순이익"}
        parent_labels = {"지배기업소유주지분", "지배기업 소유주 귀속 당기순이익",
                         "지배기업의소유주귀속당기순이익"}
        nci_labels    = {"비지배지분"}
        check_name    = "당기순이익 귀속"
    else:  # BS
        total_labels  = {"자본총계", "자본 총계"}
        parent_labels = {"지배기업소유주지분", "지배기업 소유주 귀속 자본 합계",
                         "지배기업소유주지분의자본합계", "지배기업소유주에귀속되는자본"}
        nci_labels    = {"비지배지분"}
        check_name    = "자본 귀속"

    for yr in valid_years:
        d = yr_map.get(yr, {})
        parent = _find(d, parent_labels)
        nci    = _find(d, nci_labels)
        total  = _find(d, total_labels)
        if parent is None or nci is None or total is None:
            continue
        diff = abs((parent + nci) - total)
        if diff > TOLERANCE:
            log(f"    ⚠  [{company}] {yr}년 {check_name} 불일치: "
                f"지배({parent:,.0f}) + 비지배({nci:,.0f}) = {parent+nci:,.0f} "
                f"≠ 합계({total:,.0f})  (차이 {diff:,.0f}백만원)")


def _write_dart_raw_sheet(
    ws,
    raw_by_year: dict[int, dict[str, list]],
    stmt_key: str,        # "IS" | "BS" | "CF"
    title: str,
    company: str,
    valid_years: list[int],
    extracted_at: str,
    log=None,
) -> dict[str, int]:
    """DART 원시 데이터를 IB-style로 표시.

    연도별로 계정명이 바뀌는 경우(예: 영업활동으로인한현금흐름 → 영업활동현금흐름)
    DART_ACCOUNT_MAP의 alias 관계를 이용해 같은 행으로 병합한다.
    """
    # ── Step 1: 연도별 계정명→값 딕셔너리 ──────────────────────────
    # 계정명은 _norm_acct_name()으로 정규화 (손실 suffix 제거) 후 키로 사용.
    # 공백 제거 키(_ws)로 같은 연도 내 중복 감지: '계속영업 당기순이익' == '계속영업당기순이익'
    yr_map: dict[int, dict[str, Optional[float]]] = {}
    for yr in valid_years:
        d: dict[str, Optional[float]] = {}
        ws_seen: dict[str, str] = {}  # space-stripped → first full nm
        rows = raw_by_year.get(yr, {}).get(stmt_key, [])
        for row in rows:
            nm_raw = row.get("account_nm", "").strip()
            nm = _norm_acct_name(nm_raw)
            nm_ws = nm.replace(" ", "").replace("\xa0", "")
            raw_val = str(row.get("thstrm_amount", "") or "").replace(",", "").strip()
            if nm and raw_val and raw_val not in ("-", "—", ""):
                try:
                    # Use the first-seen display name for this ws-key
                    canonical = ws_seen.setdefault(nm_ws, nm)
                    if canonical not in d:
                        d[canonical] = float(raw_val) / 1_000_000
                except ValueError:
                    pass
        yr_map[yr] = d

    _check_attribution_balance(yr_map, stmt_key, valid_years, company, log)

    # ── Step 2: 전체 계정명 수집 (등장 순서 유지, 공백 정규화로 중복 제거) ──
    seen_order: dict[str, None] = {}   # canonical nm → None
    seen_ws: dict[str, str] = {}       # space-stripped → canonical nm
    for yr in valid_years:
        for row in raw_by_year.get(yr, {}).get(stmt_key, []):
            nm = _norm_acct_name(row.get("account_nm", "").strip())
            nm_ws = nm.replace(" ", "").replace("\xa0", "")
            if nm:
                canonical = seen_ws.setdefault(nm_ws, nm)
                seen_order[canonical] = None
    all_names = list(seen_order.keys())

    # ── Step 3: 계정명 그룹화 (연도간 rename 통합) ──────────────────
    #
    # 두 가지 rename 패턴을 모두 처리한다:
    #
    # [A] DART_ACCOUNT_MAP 매핑 계정: 같은 표준 키(std_key)에 속하는 이름들을
    #     하나의 행으로 병합. "coexist" 판정은 두 이름이 같은 연도에 모두 실제 값을
    #     가질 때만 True — 한쪽이 빈값이면 rename으로 간주해 병합한다.
    #     진짜 parent-child (재고자산/원재료 등)는 같은 연도에 둘 다 값이 있으므로
    #     여전히 별도 행으로 유지된다.
    #
    # [B] 비매핑 계정(DART_ACCOUNT_MAP에 없는 이름): 연도별로 각 이름이 등장하는
    #     연도 집합을 비교해 서로 겹치지 않으면서 이름이 충분히 유사하면 같은 행으로
    #     병합한다 (예: '리스부채의 원금 상환' → '리스부채의 상환').
    #
    # 결과: display_list = [(표시명, [모든 alias], [공존 fallback]), ...]

    _CASH_EXCLUDE = ("기말", "기초", "기말의", "기초의")

    # names that have actual values in yr_map (blank-amount rows are not stored)
    def _has_val_in_year(nm: str, yr_data: dict) -> bool:
        ws = nm.replace(" ", "").replace("\xa0", "")
        for k, v in yr_data.items():
            if k.replace(" ", "").replace("\xa0", "") == ws:
                return v is not None
        return False

    def _coexist_any_year(nm1: str, nm2: str) -> bool:
        """두 이름이 같은 연도에 모두 실제 값을 가지면 True (parent-child 관계)."""
        for yr_data in yr_map.values():
            if _has_val_in_year(nm1, yr_data) and _has_val_in_year(nm2, yr_data):
                return True
        return False

    def _active_years(nm: str) -> set:
        """이름이 실제 값을 가지는 연도 집합."""
        return {yr for yr, yr_data in yr_map.items() if _has_val_in_year(nm, yr_data)}

    def _name_similarity(a: str, b: str) -> float:
        """두 계정명의 문자 유사도 (공백 제거 후 공통 문자 비율)."""
        a_ws = a.replace(" ", "").replace("\xa0", "")
        b_ws = b.replace(" ", "").replace("\xa0", "")
        if not a_ws or not b_ws:
            return 0.0
        # Longest common substring length / max length
        la, lb = len(a_ws), len(b_ws)
        # Use simple overlap: chars in common / max length
        common = sum(1 for c in set(a_ws) if c in b_ws)
        # Also weight by shared prefix length
        prefix = 0
        for ca, cb in zip(a_ws, b_ws):
            if ca == cb:
                prefix += 1
            else:
                break
        return (common / max(la, lb)) * 0.5 + (prefix / max(la, lb)) * 0.5

    # [A] Map-based grouping
    nm_to_std: dict[str, str] = {}
    for nm in all_names:
        for std_key, candidates in DART_ACCOUNT_MAP.items():
            if std_key.startswith("_"):
                continue
            excl = _CASH_EXCLUDE if std_key == "cash" else ()
            if _dart_match(nm, candidates, exclude_prefixes=excl):
                nm_to_std[nm] = std_key
                break

    std_group: dict[str, tuple[str, list[str]]] = {}
    merged_nms: set[str] = set()
    coexist_siblings: dict[str, list[str]] = {}

    for nm in all_names:
        std_key = nm_to_std.get(nm)
        if not std_key:
            continue
        if std_key not in std_group:
            std_group[std_key] = (nm, [nm])
            merged_nms.add(nm)
        else:
            existing_aliases = std_group[std_key][1]
            if nm not in existing_aliases:
                if not any(_coexist_any_year(nm, ex) for ex in existing_aliases):
                    existing_aliases.append(nm)
                    merged_nms.add(nm)
                else:
                    # Genuine coexistence (parent-child) — keep as sibling fallback
                    # so years where only the sibling has a value are still filled
                    coexist_siblings.setdefault(std_key, []).append(nm)

    # [B] Similarity-based grouping for unmapped names
    # A name is a rename candidate for another if:
    #   1. Neither is in DART_ACCOUNT_MAP
    #   2. Their active-year sets don't overlap (they took turns)
    #   3. Name similarity >= 0.55 (catches '리스부채의 원금 상환' / '리스부채의 상환')
    #   4. Neither has values simultaneously with the other in any year
    unmapped = [nm for nm in all_names if nm not in nm_to_std]
    sim_group: dict[str, list[str]] = {}   # representative → [all aliases]
    sim_repr:  dict[str, str] = {}         # nm → representative

    SIMILARITY_THRESHOLD = 0.55

    for nm in unmapped:
        if nm in sim_repr:
            continue
        sim_group[nm] = [nm]
        sim_repr[nm] = nm

    for i, nm_a in enumerate(unmapped):
        if sim_repr.get(nm_a) != nm_a:
            continue  # already merged into another group
        yrs_a = _active_years(nm_a)
        for nm_b in unmapped[i + 1:]:
            if sim_repr.get(nm_b) != nm_b:
                continue
            if _coexist_any_year(nm_a, nm_b):
                continue  # genuine coexistence — keep separate
            yrs_b = _active_years(nm_b)
            if yrs_a & yrs_b:
                continue  # overlap in active years — not a simple rename
            sim = _name_similarity(nm_a, nm_b)
            if sim >= SIMILARITY_THRESHOLD:
                # Merge nm_b into nm_a's group
                sim_group[nm_a].append(nm_b)
                sim_repr[nm_b] = nm_a
                yrs_a = yrs_a | yrs_b  # extend active years for further matching

    # Build display_list preserving original appearance order
    display_list: list[tuple[str, list[str], list[str]]] = []
    used_stds: set[str] = set()
    used_sims: set[str] = set()  # sim-group representatives already emitted

    for nm in all_names:
        std_key = nm_to_std.get(nm)
        if std_key and nm in merged_nms:
            if std_key not in used_stds:
                used_stds.add(std_key)
                label, aliases = std_group[std_key]
                fallbacks = coexist_siblings.get(std_key, [])
                display_list.append((label, aliases, fallbacks))
            # else: already emitted for this std_key
        elif not std_key:
            repr_nm = sim_repr.get(nm, nm)
            if repr_nm not in used_sims:
                used_sims.add(repr_nm)
                aliases = sim_group.get(repr_nm, [nm])
                display_list.append((repr_nm, aliases, []))
            # else: already emitted as part of a sim group
        # else: std_key exists but nm not in merged_nms → already emitted

    # ── Step 4: 시트 작성 ───────────────────────────────────────────
    _write_sheet_header(ws, title, company, "KRW", valid_years,
                        has_formula_col=False, extracted_at=extracted_at)
    _col_widths(ws, False, len(valid_years))
    _freeze_panes(ws, False)

    TOTAL_KW = ["총계", "합계", "총액", "이익", "손실", "활동현금흐름", "기말현금", "기말의 현금"]

    key_to_row: dict[str, int] = {}
    r = DATA_START
    for display_nm, aliases, fallbacks in display_list:
        _row_height(ws, r, 14)

        is_total = any(kw in display_nm for kw in TOTAL_KW)
        fill       = FILL_TOTAL if is_total else (FILL_STRIPE if r % 2 == 0 else FILL_WHITE)
        font_label = F_TOTAL   if is_total else F_LABEL
        border     = B_TOTAL   if is_total else B_ROW

        _s(ws, r, LABEL_COL, display_nm,
           font=font_label, fill=fill, border=border, align=AL)
        key_to_row[display_nm] = r

        for j, yr in enumerate(valid_years):
            col = LABEL_COL + 1 + j
            # alias 중 어느 것이든 값이 있으면 사용 (공백 정규화 포함)
            val = None
            yr_data = yr_map[yr]
            # Try primary aliases first, then coexist fallbacks
            for alias in aliases + fallbacks:
                val = yr_data.get(alias)
                if val is not None:
                    break
                # yr_map은 canonical(공백 정규화된) 키로 저장 — alias 공백 제거 후 재탐색
                alias_ws = alias.replace(" ", "").replace("\xa0", "")
                for k, v in yr_data.items():
                    if k.replace(" ", "").replace("\xa0", "") == alias_ws:
                        val = v
                        break
                if val is not None:
                    break
            if val is None:
                _s(ws, r, col, "–", font=F_SMALL, fill=fill,
                   border=border, align=AC)
            else:
                fnt = F_TOTAL if is_total else (F_NUM_NEG if val < 0 else F_NUM)
                _s(ws, r, col, val, font=fnt, fill=fill,
                   border=border, align=AR, fmt=FMT_KRW)
        r += 1

    return key_to_row


# ─────────────────────────────────────────────────────────────────
# Metrics 시트 (수식 컬럼 + Excel 수식)
# ─────────────────────────────────────────────────────────────────

def _safe_div(a, b):
    if a is None or b is None or b == 0:
        return None
    return a / b


def _write_metrics_sheet(
    ws,
    year_data: dict[int, dict],
    valid_years: list[int],
    company: str,
    extracted_at: str,
    is_sheet_name: str,
    bs_sheet_name: str,
    cf_sheet_name: str,
    is_key_row: dict[str, int],
    bs_key_row: dict[str, int],
    cf_key_row: dict[str, int],
):
    _write_sheet_header(ws, "Financial Metrics", company, "KRW", valid_years,
                        has_formula_col=True, extracted_at=extracted_at,
                        unit_label="단위: 백만원  ·  비율은 % 표시")
    _col_widths(ws, True, len(valid_years))
    _freeze_panes(ws, True)

    DATA_COL_START = FORMULA_COL + 1   # = 3

    # Python fallback values (used for DART or when row refs are unavailable)
    calc: dict[int, dict[str, Optional[float]]] = {}
    for yr in valid_years:
        d = year_data.get(yr, {})
        g = lambda k: (d.get(k, 0) or 0) / UNIT_DIVISOR if d.get(k) else None

        rev      = g("revenue")
        cogs     = g("cogs")
        oi       = g("operating_income")
        ni       = g("net_income")
        ar       = g("accounts_receivable")
        ap       = g("accounts_payable")
        inv      = g("inventory")
        ta       = g("total_assets")
        ocf      = g("operating_cashflow")
        icf      = g("investing_cashflow")
        cff      = g("financing_cashflow")
        capex_raw = g("capex")
        capex    = abs(capex_raw) if capex_raw is not None else None
        gross    = (rev - cogs) if rev is not None and cogs is not None else None
        fcf      = (ocf - capex) if ocf is not None and capex is not None else ocf

        calc[yr] = {
            "revenue": rev, "cogs": cogs, "sga": g("sga"),
            "operating_income": oi, "net_income": ni,
            "accounts_receivable": ar, "accounts_payable": ap,
            "inventory": inv, "ppe": g("ppe"), "total_assets": ta,
            "operating_cashflow": ocf, "investing_cashflow": icf,
            "financing_cashflow": cff, "capex": capex_raw,
            "gross_profit_calc": gross, "fcf_calc": fcf,
            "dio_calc": _safe_div(inv, cogs) * 365 if inv and cogs else None,
            "dso_calc": _safe_div(ar,  rev)  * 365 if ar  and rev  else None,
            "dpo_calc": _safe_div(ap,  cogs) * 365 if ap  and cogs else None,
            "ccc_calc": None,
            "rev_growth": None,
            "oi_growth":  None,
        }
        dio = calc[yr]["dio_calc"]
        dso = calc[yr]["dso_calc"]
        dpo = calc[yr]["dpo_calc"]
        if dio is not None and dso is not None and dpo is not None:
            calc[yr]["ccc_calc"] = dio + dso - dpo

    for i, yr in enumerate(valid_years):
        if i == 0:
            continue
        prev = valid_years[i - 1]
        r_c = calc[yr].get("revenue")
        r_p = calc[prev].get("revenue")
        if r_c is not None and r_p and r_p != 0:
            calc[yr]["rev_growth"] = (r_c / r_p) - 1
        o_c = calc[yr].get("operating_income")
        o_p = calc[prev].get("operating_income")
        if o_c is not None and o_p and o_p != 0:
            calc[yr]["oi_growth"] = (o_c / o_p) - 1

    # standard_key → (sheet_name, key_to_row_dict)
    KEY_SHEET: dict[str, tuple] = {}
    for k in is_key_row:
        KEY_SHEET[k] = (is_sheet_name, is_key_row)
    for k in bs_key_row:
        KEY_SHEET[k] = (bs_sheet_name, bs_key_row)
    for k in cf_key_row:
        KEY_SHEET[k] = (cf_sheet_name, cf_key_row)

    # Column letter helpers
    # IS/BS/CF data starts at col 2 (LABEL_COL+1); Metrics data starts at col 3
    def stmt_col(j: int) -> str:
        return get_column_letter(2 + j)

    def met_col(j: int) -> str:
        return get_column_letter(DATA_COL_START + j)

    # Derived keys whose Metrics-sheet row numbers are needed for cross-row formulas
    DERIVED_KEYS = frozenset({
        "gross_profit_calc", "fcf_calc",
        "dio_calc", "dso_calc", "dpo_calc", "ccc_calc",
        "rev_growth", "oi_growth",
    })
    metric_row_map: dict[str, int] = {}   # derived_key → excel row in this sheet

    r = DATA_START
    for (metric_label, formula_desc, num_key, den_key, fmt, _) in METRICS_LAYOUT:

        if metric_label is None:
            # Section header row
            _row_height(ws, r, 16)
            _s(ws, r, LABEL_COL, formula_desc,
               font=F_SECT, fill=FILL_NAVY_MID, align=AL, border=B_SECT)
            _s(ws, r, FORMULA_COL, "", fill=FILL_NAVY_MID, border=B_SECT)
            for j in range(len(valid_years)):
                _s(ws, r, DATA_COL_START + j, fill=FILL_NAVY_MID, border=B_SECT)
            r += 1
            continue

        _row_height(ws, r, 15)
        fill = FILL_STRIPE if r % 2 == 0 else FILL_WHITE
        _s(ws, r, LABEL_COL, metric_label, font=F_LABEL, fill=fill,
           border=B_ROW, align=AL)
        _s(ws, r, FORMULA_COL, formula_desc, font=F_FORMULA, fill=FILL_FORMULA,
           border=B_ROW, align=AL)

        # Track first occurrence of each derived key for self-referencing
        if num_key in DERIVED_KEYS and num_key not in metric_row_map:
            metric_row_map[num_key] = r

        for j, yr in enumerate(valid_years):
            col = DATA_COL_START + j
            sc  = stmt_col(j)
            mc  = met_col(j)

            excel_formula = None

            # ── Excel formula dispatch ─────────────────────────────────────
            if num_key == "gross_profit_calc" and fmt == "krw":
                rev_r  = is_key_row.get("revenue")
                cogs_r = is_key_row.get("cogs")
                if rev_r and cogs_r:
                    excel_formula = (
                        f"=IFERROR('{is_sheet_name}'!{sc}{rev_r}"
                        f"-'{is_sheet_name}'!{sc}{cogs_r},\"–\")"
                    )

            elif num_key == "fcf_calc" and fmt == "krw":
                ocf_r   = cf_key_row.get("operating_cashflow")
                capex_r = cf_key_row.get("capex")
                if ocf_r and capex_r:
                    excel_formula = (
                        f"=IFERROR('{cf_sheet_name}'!{sc}{ocf_r}"
                        f"-ABS('{cf_sheet_name}'!{sc}{capex_r}),\"–\")"
                    )

            elif num_key == "dio_calc":
                inv_r  = bs_key_row.get("inventory")
                cogs_r = is_key_row.get("cogs")
                if inv_r and cogs_r:
                    excel_formula = (
                        f"=IFERROR('{bs_sheet_name}'!{sc}{inv_r}"
                        f"/'{is_sheet_name}'!{sc}{cogs_r}*365,\"–\")"
                    )

            elif num_key == "dso_calc":
                ar_r  = bs_key_row.get("accounts_receivable")
                rev_r = is_key_row.get("revenue")
                if ar_r and rev_r:
                    excel_formula = (
                        f"=IFERROR('{bs_sheet_name}'!{sc}{ar_r}"
                        f"/'{is_sheet_name}'!{sc}{rev_r}*365,\"–\")"
                    )

            elif num_key == "dpo_calc":
                ap_r   = bs_key_row.get("accounts_payable")
                cogs_r = is_key_row.get("cogs")
                if ap_r and cogs_r:
                    excel_formula = (
                        f"=IFERROR('{bs_sheet_name}'!{sc}{ap_r}"
                        f"/'{is_sheet_name}'!{sc}{cogs_r}*365,\"–\")"
                    )

            elif num_key == "ccc_calc":
                dio_r = metric_row_map.get("dio_calc")
                dso_r = metric_row_map.get("dso_calc")
                dpo_r = metric_row_map.get("dpo_calc")
                if dio_r and dso_r and dpo_r:
                    excel_formula = (
                        f"=IFERROR({mc}{dio_r}+{mc}{dso_r}-{mc}{dpo_r},\"–\")"
                    )

            elif num_key == "rev_growth":
                rev_r = is_key_row.get("revenue")
                if rev_r and j > 0:
                    prev_sc = stmt_col(j - 1)
                    excel_formula = (
                        f"=IFERROR('{is_sheet_name}'!{sc}{rev_r}"
                        f"/'{is_sheet_name}'!{prev_sc}{rev_r}-1,\"–\")"
                    )

            elif num_key == "oi_growth":
                oi_r = is_key_row.get("operating_income")
                if oi_r and j > 0:
                    prev_sc = stmt_col(j - 1)
                    excel_formula = (
                        f"=IFERROR('{is_sheet_name}'!{sc}{oi_r}"
                        f"/'{is_sheet_name}'!{prev_sc}{oi_r}-1,\"–\")"
                    )

            elif fmt == "pct" and num_key and den_key and num_key != "sga":
                if num_key in metric_row_map:
                    # Numerator is a derived Metrics-sheet value
                    d_info = KEY_SHEET.get(den_key)
                    if d_info:
                        d_sheet, d_rows = d_info
                        d_row = d_rows.get(den_key)
                        if d_row and isinstance(d_row, int):
                            excel_formula = (
                                f"=IFERROR({mc}{metric_row_map[num_key]}"
                                f"/'{d_sheet}'!{sc}{d_row},\"–\")"
                            )
                else:
                    n_info = KEY_SHEET.get(num_key)
                    d_info = KEY_SHEET.get(den_key)
                    if n_info and d_info:
                        n_sheet, n_rows = n_info
                        d_sheet, d_rows = d_info
                        n_row = n_rows.get(num_key)
                        d_row = d_rows.get(den_key)
                        if n_row and d_row and isinstance(n_row, int) and isinstance(d_row, int):
                            excel_formula = (
                                f"=IFERROR('{n_sheet}'!{sc}{n_row}"
                                f"/'{d_sheet}'!{sc}{d_row},\"–\")"
                            )

            elif num_key == "capex" and fmt == "krw":
                capex_r = cf_key_row.get("capex")
                if capex_r:
                    excel_formula = f"=ABS('{cf_sheet_name}'!{sc}{capex_r})"

            elif fmt == "krw" and num_key == "sga":
                sga_ref = is_key_row.get("sga")
                if isinstance(sga_ref, tuple):
                    # 판매비 + 관리비 분리 공시 기업 (예: LG이노텍)
                    selling_r, admin_r = sga_ref
                    if selling_r and admin_r:
                        excel_formula = (
                            f"=IFERROR('{is_sheet_name}'!{sc}{selling_r}"
                            f"+'{is_sheet_name}'!{sc}{admin_r},\"–\")"
                        )
                    elif selling_r:
                        excel_formula = f"='{is_sheet_name}'!{sc}{selling_r}"
                    elif admin_r:
                        excel_formula = f"='{is_sheet_name}'!{sc}{admin_r}"
                elif sga_ref:
                    excel_formula = f"='{is_sheet_name}'!{sc}{sga_ref}"

            elif fmt == "pct" and num_key == "sga" and den_key == "revenue":
                sga_ref = is_key_row.get("sga")
                rev_r   = is_key_row.get("revenue")
                if rev_r:
                    if isinstance(sga_ref, tuple):
                        selling_r, admin_r = sga_ref
                        if selling_r and admin_r:
                            excel_formula = (
                                f"=IFERROR(('{is_sheet_name}'!{sc}{selling_r}"
                                f"+'{is_sheet_name}'!{sc}{admin_r})"
                                f"/'{is_sheet_name}'!{sc}{rev_r},\"–\")"
                            )
                        elif selling_r or admin_r:
                            row_r = selling_r or admin_r
                            excel_formula = (
                                f"=IFERROR('{is_sheet_name}'!{sc}{row_r}"
                                f"/'{is_sheet_name}'!{sc}{rev_r},\"–\")"
                            )
                    elif sga_ref:
                        excel_formula = (
                            f"=IFERROR('{is_sheet_name}'!{sc}{sga_ref}"
                            f"/'{is_sheet_name}'!{sc}{rev_r},\"–\")"
                        )

            elif fmt == "krw" and num_key and num_key in KEY_SHEET:
                sheet_nm, row_dict = KEY_SHEET[num_key]
                row_n = row_dict.get(num_key)
                if row_n:
                    excel_formula = f"='{sheet_nm}'!{sc}{row_n}"

            # ── Write cell ─────────────────────────────────────────────────
            num_fmt = (FMT_PCT if fmt == "pct" else
                       FMT_DAY if fmt == "day" else FMT_KRW)

            if excel_formula:
                _s(ws, r, col, excel_formula,
                   font=F_NUM, fill=fill, border=B_ROW, align=AR, fmt=num_fmt)
            else:
                # Python fallback (DART raw sheets or missing row refs)
                val: Optional[float] = None
                if fmt == "pct" and num_key and den_key:
                    n_val = calc[yr].get(num_key)
                    d_val = calc[yr].get(den_key)
                    if n_val is not None and d_val and d_val != 0:
                        val = n_val / d_val
                elif fmt == "pct" and num_key in ("rev_growth", "oi_growth"):
                    val = calc[yr].get(num_key)
                elif num_key:
                    val = calc[yr].get(num_key)

                if val is None:
                    _s(ws, r, col, "–", font=F_SMALL, fill=fill,
                       border=B_ROW, align=AC)
                else:
                    fnt = F_NUM_NEG if isinstance(val, float) and val < 0 else F_NUM
                    _s(ws, r, col, val, font=fnt, fill=fill,
                       border=B_ROW, align=AR, fmt=num_fmt)

        r += 1

    # 음수 셀 조건부 서식: 데이터 범위 전체에 빨간 폰트 적용
    last_data_row = r - 1
    last_data_col = get_column_letter(DATA_COL_START + len(valid_years) - 1)
    data_range = f"{get_column_letter(DATA_COL_START)}{DATA_START}:{last_data_col}{last_data_row}"
    ws.conditional_formatting.add(
        data_range,
        CellIsRule(operator="lessThan", formula=["0"],
                   font=Font(name="Calibri", size=10, color=C_RED))
    )


# ─────────────────────────────────────────────────────────────────
# SAP Knowledge Base 로더
# 제품명·어프로치·로드맵은 sap_kb.yaml 에서 관리합니다.
# 분기 업데이트 시 YAML 파일만 수정하면 코드 변경 없이 반영됩니다.
# ─────────────────────────────────────────────────────────────────

if getattr(sys, 'frozen', False):
    _KB_PATH = Path(sys._MEIPASS) / "modules" / "sap_kb.yaml"
else:
    _KB_PATH = Path(__file__).parent / "sap_kb.yaml"
_SAP_KB: dict = {}

def _load_sap_kb() -> dict:
    """sap_kb.yaml 로드. 파일 없거나 파싱 실패 시 빈 dict 반환 (graceful fallback)."""
    global _SAP_KB
    if _SAP_KB:
        return _SAP_KB
    try:
        with open(_KB_PATH, "r", encoding="utf-8") as f:
            _SAP_KB = yaml.safe_load(f) or {}
    except Exception:
        _SAP_KB = {}
    return _SAP_KB


def _kb_pain(p_type: str) -> dict:
    """pain_solutions[p_type] 반환. 없으면 efficiency fallback."""
    kb = _load_sap_kb()
    ps = kb.get("pain_solutions", {})
    return ps.get(p_type) or ps.get("efficiency") or {}


def _kb_approach(p_type: str) -> str:
    """해당 pain type의 [SAP Approach] 단락 텍스트."""
    text = _kb_pain(p_type).get("approach_text", "")
    # YAML block scalar에서 생기는 개행 정리
    return " ".join(text.split()) if text else ""


def _kb_sol_str(p_type: str) -> str:
    """pain type의 primary + secondary를 '  →  ' 구분자로 반환 (top solutions 표시용)."""
    pain = _kb_pain(p_type)
    parts = [s for s in [pain.get("primary"), pain.get("secondary")] if s]
    return "  →  ".join(parts) if parts else ""


# ─────────────────────────────────────────────────────────────────
# SAP Value Proposition — 분석 엔진
# ─────────────────────────────────────────────────────────────────

C_SAP_BLUE       = "0070F2"   # SAP 브랜드 블루
C_SAP_GOLD       = "E8A000"   # Governing Message 강조
C_SAP_GOLD_DARK  = "B07800"   # Gold 텍스트 (가독성)
C_SAP_GREEN      = "2D8653"   # 기대효과
C_SAP_RED        = "C0392B"   # High Priority
C_SAP_ORANGE     = "E67E22"   # Medium Priority

FILL_SAP_BLUE       = _fill(C_SAP_BLUE)
FILL_SAP_GOLD       = _fill(C_SAP_GOLD)
FILL_SAP_GOLD_LIGHT = _fill("FFF8E6")
FILL_SAP_GREEN      = _fill("EAF4ED")
FILL_SAP_NAVY_DEEP  = _fill("05183B")   # 로드맵 헤더
FILL_SAP_PHASE1     = _fill("EBF5FF")   # 로드맵 Phase 1
FILL_SAP_PHASE2     = _fill("FFF8E6")   # 로드맵 Phase 2
FILL_SAP_PHASE3     = _fill("EAF4ED")   # 로드맵 Phase 3

F_SAP_TITLE    = _F(14, True,  C_WHITE)
F_SAP_GOVMSG   = _F(11, True,  "05183B")   # Governing Message 본문
F_SAP_GOVLABEL = _F(9,  True,  C_SAP_GOLD_DARK)
F_SAP_SECT     = _F(10, True,  C_WHITE)
F_SAP_HDR      = _F(9,  True,  C_WHITE)
F_SAP_KEY      = _F(10, True,  C_SAP_BLUE)
F_SAP_IMPL     = _F(10, True,  C_NAVY)
F_SAP_BODY     = _F(9,  False, C_BLACK)
F_SAP_SOL      = _F(9,  True,  C_SAP_BLUE)
F_SAP_BEN      = _F(9,  False, C_SAP_GREEN)
F_SAP_IDX      = _F(11, True,  C_SAP_GOLD)
F_SAP_PHASE    = _F(9,  True,  C_NAVY_MID)


def _generate_sap_analysis(
    year_data: dict[int, dict],
    valid_years: list[int],
    company: str,
) -> dict:
    """
    재무 데이터를 SAP 영업/프리세일즈 관점에서 분석.
    Governing Message + 시사점 + SAP 솔루션 아키텍처 + 로드맵 생성.
    """
    def g(yr, key):
        v = year_data.get(yr, {}).get(key)
        return v / UNIT_DIVISOR if v is not None else None

    # ── 연도별 파생 지표 계산 ──────────────────────────────────────
    mx: dict[int, dict] = {}
    for yr in valid_years:
        rev     = g(yr, "revenue");         cogs = g(yr, "cogs")
        oi      = g(yr, "operating_income"); ni   = g(yr, "net_income")
        ar      = g(yr, "accounts_receivable"); ap = g(yr, "accounts_payable")
        inv     = g(yr, "inventory");       ta   = g(yr, "total_assets")
        ocf     = g(yr, "operating_cashflow"); sga = g(yr, "sga")
        rd      = g(yr, "rd_expense")
        capex_r = g(yr, "capex")
        capex   = abs(capex_r) if capex_r is not None else None
        gross   = (rev - cogs) if rev and cogs else None
        fcf     = (ocf - capex) if ocf is not None and capex is not None else ocf
        debt    = g(yr, "long_term_debt")
        cash    = g(yr, "cash")
        ebit    = oi  # proxy
        interest = g(yr, "interest_expense")

        mx[yr] = {
            "rev": rev, "cogs": cogs, "oi": oi, "ni": ni,
            "ar": ar, "ap": ap, "inv": inv, "ta": ta,
            "ocf": ocf, "capex": capex, "sga": sga, "rd": rd,
            "gross": gross, "fcf": fcf, "debt": debt, "cash": cash,
            "oi_m":  oi   / rev  if oi  is not None and rev   else None,
            "net_m": ni   / rev  if ni  is not None and rev   else None,
            "sga_r": sga  / rev  if sga is not None and rev   else None,
            "gm":    gross/ rev  if gross and rev              else None,
            "rd_r":  rd   / rev  if rd  is not None and rev   else None,
            "dio": inv / cogs * 365 if inv and cogs            else None,
            "dso": ar  / rev  * 365 if ar  and rev             else None,
            "dpo": ap  / cogs * 365 if ap  and cogs            else None,
            "roa": ni  / ta        if ni is not None and ta    else None,
            "cap_r": capex / rev   if capex and rev            else None,
            "net_debt": (debt - cash) if debt is not None and cash is not None else None,
            "icr": ebit / interest if ebit and interest and interest != 0 else None,
        }
        d = mx[yr]
        d["ccc"] = (d["dio"] + d["dso"] - d["dpo"]
                    if all(x is not None for x in [d["dio"], d["dso"], d["dpo"]])
                    else None)

    L  = mx[valid_years[-1]]   # 최근 연도
    F0 = mx[valid_years[0]]    # 최초 연도
    ny = len(valid_years)

    # ── CAGR ─────────────────────────────────────────────────────
    rev_cagr = None
    if L["rev"] and F0["rev"] and ny > 1:
        try:
            rev_cagr = (L["rev"] / F0["rev"]) ** (1 / (ny - 1)) - 1
        except Exception:
            pass

    oi_cagr = None
    if L["oi"] and F0["oi"] and F0["oi"] > 0 and ny > 1:
        try:
            oi_cagr = (L["oi"] / F0["oi"]) ** (1 / (ny - 1)) - 1
        except Exception:
            pass

    # ── 추세 분석 ─────────────────────────────────────────────────
    def _trend(key: str) -> str:
        vals = [mx[yr][key] for yr in valid_years if mx[yr].get(key) is not None]
        if len(vals) < 2:
            return "stable"
        half = max(1, len(vals) // 2)
        avg_r = sum(vals[-half:]) / half
        avg_e = sum(vals[:half])  / half
        if not avg_e:
            return "stable"
        chg = (avg_r - avg_e) / abs(avg_e)
        return "improving" if chg > 0.04 else "declining" if chg < -0.04 else "stable"

    # ── 포매터 ───────────────────────────────────────────────────
    def _fmt_krw(v):
        # v 단위: 백만원  (1조 = 1,000,000 백만원)
        if v is None:
            return "N/A"
        sign = "-" if v < 0 else ""
        av = abs(v)
        if av >= 1_000_000:
            return f"{sign}₩{av/1_000_000:,.1f}조"
        if av >= 100_000:
            return f"{sign}₩{av/100_000:,.1f}천억"
        if av >= 100:
            return f"{sign}₩{av/100:,.0f}억"
        return f"{sign}₩{av:,.0f}백만"

    def _fmt_pct(v):
        return f"{v*100:.1f}%" if v is not None else "N/A"

    # ── Pain Point 스코어링 ───────────────────────────────────────
    # (type, score, short_desc, SAP primary solution, KPI impacted)
    pain_points: list[tuple] = []

    # --- Revenue ---
    rev_tr  = _trend("rev")
    cagr_s  = f" (CAGR {rev_cagr*100:+.1f}%)" if rev_cagr is not None else ""
    if rev_tr == "declining":
        pain_points.append((
            "revenue", 9,
            f"매출 역성장{cagr_s}",
            "SAP CX / IBP", "Revenue Growth"
        ))
    elif rev_cagr is not None and rev_cagr > 0.20:
        pain_points.append((
            "hypergrowth", 7,
            f"고성장(CAGR {rev_cagr*100:+.1f}%) 대비 운영 인프라 부족",
            "SAP S/4HANA ERP", "Scalability"
        ))

    # --- Profitability ---
    oi_tr = _trend("oi_m")
    if L["oi_m"] is not None:
        if L["oi_m"] < 0:
            pain_points.append((
                "profitability", 10,
                f"영업손실 ({_fmt_pct(L['oi_m'])})",
                "SAP S/4HANA Finance + SAC", "OI Margin"
            ))
        elif L["oi_m"] < 0.05:
            pain_points.append((
                "profitability", 8,
                f"영업이익률 {_fmt_pct(L['oi_m'])}: 원가 구조 개선 시급",
                "SAP S/4HANA Finance + SAC", "OI Margin"
            ))
        elif oi_tr == "declining":
            pain_points.append((
                "profitability", 6,
                f"영업이익률 하락 추세 ({_fmt_pct(L['oi_m'])})",
                "SAP S/4HANA Finance + SAC", "OI Margin"
            ))

    # --- FCF ---
    fcf_tr = _trend("fcf")
    if L["fcf"] is not None:
        if L["fcf"] < 0:
            pain_points.append((
                "fcf", 9,
                f"FCF 적자 ({_fmt_krw(L['fcf'])})",
                "SAP Treasury & Risk Mgmt", "FCF"
            ))
        elif fcf_tr == "declining":
            pain_points.append((
                "fcf", 5,
                "FCF 감소 추세: 현금 창출력 약화",
                "SAP Treasury & Risk Mgmt", "FCF"
            ))

    # --- Working Capital ---
    ccc_tr = _trend("ccc")
    if L["ccc"] is not None:
        if L["ccc"] > 100:
            pain_points.append((
                "wc", 9,
                f"CCC {L['ccc']:.0f}일: 과도한 운전자본 잠식",
                "SAP IBP + Ariba", "CCC / Cash"
            ))
        elif L["ccc"] > 60 or ccc_tr == "declining":
            pain_points.append((
                "wc", 6,
                f"CCC {L['ccc']:.0f}일: 운전자본 효율화 여지",
                "SAP IBP + Ariba", "CCC / Cash"
            ))
    elif L["dso"] is not None and L["dso"] > 60:
        pain_points.append((
            "ar", 5,
            f"매출채권 회수 지연 (DSO {L['dso']:.0f}일)",
            "SAP Collections Mgmt", "DSO"
        ))

    # --- CapEx intensity ---
    if L["cap_r"] is not None and L["cap_r"] > 0.15:
        pain_points.append((
            "capex", 7,
            f"대규모 CapEx (매출 대비 {_fmt_pct(L['cap_r'])}): 투자 ROI 추적 체계 부재",
            "SAP Asset Management + IBP", "CapEx ROI / ROA"
        ))
    elif L["cap_r"] is not None and L["cap_r"] > 0.07:
        pain_points.append((
            "capex", 4,
            f"CapEx 비중 {_fmt_pct(L['cap_r'])}: 자산 효율화 기회",
            "SAP Asset Management", "ROA"
        ))

    # --- SG&A bloat ---
    if L["sga_r"] is not None and L["sga_r"] > 0.20:
        pain_points.append((
            "sga", 5,
            f"SG&A 비율 {_fmt_pct(L['sga_r'])}: 간접비 구조 개선 필요",
            "SAP Ariba + SuccessFactors", "SG&A Ratio"
        ))

    # Default (데이터 부족 또는 양호한 기업)
    if not pain_points:
        pain_points.append((
            "efficiency", 4,
            "안정적 재무 구조 위 디지털 전환 가속화 기회",
            "SAP S/4HANA + SAC + BTP", "All KPIs"
        ))

    # 점수 내림차순 정렬
    pain_points.sort(key=lambda x: -x[1])
    primary = pain_points[0]

    # ── Governing Message 도출 ────────────────────────────────────
    yr_range  = f"FY{valid_years[0]}–{valid_years[-1]}"
    rev_str   = _fmt_krw(L["rev"])
    p_type    = primary[0]
    _dso_str  = f"{L['dso']:.0f}" if L.get("dso") else "N/A"
    _dpo_str  = f"{L['dpo']:.0f}" if L.get("dpo") else "N/A"
    _ccc_str  = f"{L['ccc']:.0f}" if L.get("ccc") else "N/A"

    # 템플릿을 lambda로 정의 — 선택된 키만 평가됨 (None 참조 충돌 방지)
    _cagr_pct = f"{rev_cagr*100:+.1f}%" if rev_cagr is not None else "N/A"
    _templates = {
        "revenue": lambda: (
            f"[현황] {company}은(는) {yr_range} 매출 {rev_str}{cagr_s}의 역성장 압박 속에서 "
            f"수익 구조 재편과 고객 접점 디지털화가 최우선 과제로 부상하고 있습니다.\n"
            f"[핵심 과제] 영업 파이프라인 가시성 부재, 고객 데이터 분절, 수요·공급 계획 연계 미흡이 "
            f"매출 회복력(Revenue Resilience)을 저해하는 근본 원인입니다.\n"
            f"[SAP Approach] {_kb_approach('revenue')}"
        ),
        "hypergrowth": lambda: (
            f"[현황] {company}은(는) {yr_range} CAGR {_cagr_pct}의 고성장을 달성했으나, "
            f"현행 레거시 ERP·분산 데이터 환경은 이 속도를 뒷받침하기 어려운 한계에 직면해 있습니다.\n"
            f"[핵심 과제] 스케일업 과정에서의 재무 내부통제 취약화, 공급망 병목, "
            f"글로벌 컴플라이언스 리스크가 지속 성장을 위협하는 주요 요인입니다.\n"
            f"[SAP Approach] {_kb_approach('hypergrowth')}"
        ),
        "profitability": lambda: (
            f"[현황] {company}은(는) {yr_range} 영업이익률 {_fmt_pct(L['oi_m'])}로, "
            f"원가 구조 비효율과 간접비 팽창이 수익성을 구조적으로 압박하고 있습니다.\n"
            f"[핵심 과제] 원가 배부 자동화 부재, 제품·고객별 수익성 분析 불가, "
            f"수작업 결산으로 인한 의사결정 지연이 이익률 개선의 근본적 장벽입니다.\n"
            f"[SAP Approach] {_kb_approach('profitability')}"
        ),
        "fcf": lambda: (
            f"[현황] {company}은(는) FCF {_fmt_krw(L['fcf'])}으로, "
            f"투자 대비 영업현금 창출이 부족하여 재무 지속가능성에 대한 경영진 우려가 고조되고 있습니다.\n"
            f"[핵심 과제] 현금 시나리오 계획의 정확도 부족, 유동성 위기 조기 경보 체계 미비, "
            f"CapEx 투자 ROI 추적 체계 부재가 현금 관리 리스크를 가중시킵니다.\n"
            f"[SAP Approach] {_kb_approach('fcf')}"
        ),
        "wc": lambda: (
            f"[현황] {company}은(는) CCC {_ccc_str}일"
            f"({_fmt_krw(L.get('inv'))} 재고 / DSO {_dso_str}일 / DPO {_dpo_str}일)로, "
            f"운전자본 잠식이 현금 유동성에 지속적인 압박을 가하고 있습니다.\n"
            f"[핵심 과제] 수요 예측 오류에 따른 재고 비효율, 채권 회수 체계 미흡, "
            f"구매 협상력 부족이 복합 작용하여 현금 순환 주기를 장기화시킵니다.\n"
            f"[SAP Approach] {_kb_approach('wc')}"
        ),
        "capex": lambda: (
            f"[현황] {company}은(는) 매출 대비 CapEx {_fmt_pct(L['cap_r'])}({_fmt_krw(L['capex'])})의 "
            f"대규모 투자를 집행하고 있으나, 투자 ROI 추적과 자산 효율화 체계가 미흡한 상황입니다.\n"
            f"[핵심 과제] 자산 생애주기 가시성 부족, 예방정비 체계 부재, "
            f"CapEx 계획과 재무·공급망 계획 간 연계 단절이 투자 효율을 저해합니다.\n"
            f"[SAP Approach] {_kb_approach('capex')}"
        ),
        "ar": lambda: (
            f"[현황] {company}은(는) DSO {_dso_str}일의 채권 회수 지연으로 "
            f"영업현금흐름이 지속 잠식되고 있으며, 유동성 리스크 관리가 시급합니다.\n"
            f"[핵심 과제] 고객 신용 모니터링 체계 부재, 청구·수금 프로세스 수작업화, "
            f"채권 연령 분析 자동화 미흡이 회수 지연의 근본 원인입니다.\n"
            f"[SAP Approach] {_kb_approach('ar')}"
        ),
        "sga": lambda: (
            f"[현황] {company}은(는) SG&A 비율 {_fmt_pct(L['sga_r'])}로 "
            f"간접비 구조의 효율화 없이는 수익성 목표 달성이 어려운 상황입니다.\n"
            f"[핵심 과제] 비정형 지출(Tail Spend) 관리 부재, 인력 효율성 측정 체계 미흡, "
            f"간접 구매 컴플라이언스 취약이 판관비 팽창의 주된 원인입니다.\n"
            f"[SAP Approach] {_kb_approach('sga')}"
        ),
        "efficiency": lambda: (
            f"[현황] {company}은(는) {yr_range} 매출 {rev_str}의 안정적 성장 기반을 바탕으로, "
            f"운영 효율화·디지털 전환을 통한 경쟁력 강화 기회를 보유하고 있습니다.\n"
            f"[핵심 과제] 분산 시스템으로 인한 데이터 사일로, 수작업 프로세스, "
            f"실시간 경영 가시성 부재가 의사결정 속도와 정확도를 제약합니다.\n"
            f"[SAP Approach] {_kb_approach('efficiency')}"
        ),
    }

    governing_message = _templates.get(p_type, _templates["efficiency"])()
    # Top 3 solution areas — KB에서 primary 솔루션명 참조
    top_solutions = [
        _kb_pain(pp[0]).get("primary", pp[3])   # KB primary 우선, fallback은 pain_points 원본
        for pp in pain_points[:3]
    ]

    # ── 시사점 생성 ───────────────────────────────────────────────
    implications = []

    # 1. Revenue / Growth
    if rev_tr == "declining":
        implications.append({
            "title": f"매출 역성장{cagr_s}: 성장 전략 재정립 시급",
            "detail": (f"최근 연도 매출 {rev_str}. 매출 감소 국면에서 고객 접점 디지털화, "
                       "영업 파이프라인 가시성 확보, 수요-공급 연계 S&OP 체계 구축이 최우선 과제."),
            "priority": "H", "kpi": "Revenue / Rev. Growth",
        })
    elif rev_cagr is not None and rev_cagr > 0.20:
        implications.append({
            "title": f"고성장(CAGR {rev_cagr*100:+.1f}%): 스케일 대비 시스템 확장성 확보 필요",
            "detail": (f"급격한 외형 성장 대비 ERP·공급망·재무 시스템의 확장성 부재는 "
                       "병목·내부통제 리스크로 직결. 표준화된 글로벌 플랫폼 전환이 시급."),
            "priority": "M", "kpi": "Revenue / Scalability",
        })
    else:
        implications.append({
            "title": f"안정 성장({cagr_s.strip(' ()')}): 수익성·효율화 과제 부상",
            "detail": (f"최근 연도 매출 {rev_str}. 외형 성장보다 원가 구조 개선·간접비 최적화를 통한 "
                       "이익률 제고가 핵심 경영 아젠다로 부상."),
            "priority": "M", "kpi": "OI Margin / Net Margin",
        })

    # 2. Profitability
    if L["oi_m"] is not None:
        if L["oi_m"] < 0:
            implications.append({
                "title": f"영업손실 ({_fmt_pct(L['oi_m'])}): 원가 구조 긴급 개선 필요",
                "detail": ("영업손실은 원가 가시성 부재와 고정비 레버리지 실패의 결과. "
                            "실시간 원가 배부 자동화, 제품·채널별 수익성 분석 없이는 구조적 개선이 불가능."),
                "priority": "H", "kpi": "OI Margin",
            })
        elif L["oi_m"] < 0.05:
            implications.append({
                "title": f"영업이익률 {_fmt_pct(L['oi_m'])}: 원가 구조 근본 개선 필요",
                "detail": ("저조한 영업이익률은 원가 가시성 부재, 간접비 관리 미흡, 수작업 결산 지연에서 기인. "
                            "실시간 P&L 분석·시나리오 계획 없이는 지속적인 수익성 개선이 어려운 상황."),
                "priority": "H", "kpi": "OI Margin",
            })
        elif oi_tr == "declining":
            implications.append({
                "title": f"영업이익률 {_fmt_pct(L['oi_m'])}: 수익성 하락 추세 지속",
                "detail": ("원재료·인건비 상승 및 고정비 레버리지 저하로 이익률 압박 심화. "
                            "시나리오 기반 원가 계획·실시간 수익성 분석 도구 부재가 대응 속도를 제약."),
                "priority": "H", "kpi": "OI Margin Trend",
            })

    # 3. Working Capital
    if L["ccc"] is not None:
        if L["ccc"] > 80 or ccc_tr == "declining":
            implications.append({
                "title": f"현금전환주기(CCC) {L['ccc']:.0f}일: 운전자본 잠식",
                "detail": (f"DIO {L['dio']:.0f}일 · DSO {L['dso']:.0f}일 · DPO {L['dpo']:.0f}일. "
                            "재고 과잉·채권 회수 지연·구매 협상력 미흡이 복합 작용하여 현금 유동성 악화. "
                            "운전자본 개선 1일당 연간 현금 유입 효과 발생."),
                "priority": "H", "kpi": "CCC / Cash",
            })
        else:
            implications.append({
                "title": f"CCC {L['ccc']:.0f}일: 운전자본 추가 최적화 여지",
                "detail": (f"DIO {L['dio']:.0f}일 · DSO {L['dso']:.0f}일 · DPO {L['dpo']:.0f}일. "
                            "공급망 계획 정밀화와 구매 협상력 강화를 통해 CCC 단축 및 현금 가용성 제고 가능."),
                "priority": "M", "kpi": "CCC / Working Capital",
            })
    elif L["dso"] is not None and L["dso"] > 55:
        implications.append({
            "title": f"매출채권 회수 지연 (DSO {L['dso']:.0f}일): 유동성 리스크",
            "detail": "채권 회수 지연이 영업현금흐름을 잠식. 고객 신용 모니터링·청구·수금 자동화 체계 부재가 근본 원인.",
            "priority": "M", "kpi": "DSO / OCF",
        })

    # 4. FCF
    if L["fcf"] is not None:
        if L["fcf"] < 0:
            implications.append({
                "title": f"FCF 적자 ({_fmt_krw(L['fcf'])}): 재무 지속가능성 위협",
                "detail": ("투자 대비 영업현금 창출이 부족하여 외부 자금 조달 의존도 증가. "
                            "현금 시나리오 계획의 정확도 제고와 CapEx 투자 우선순위 결정 체계 구축이 시급."),
                "priority": "H", "kpi": "FCF",
            })
        elif fcf_tr == "declining":
            implications.append({
                "title": "FCF 감소 추세: 현금 창출력 관리 강화 필요",
                "detail": ("OCF 대비 CapEx 비중 증가로 자유현금 여력 축소. "
                            "자금 계획 고도화와 투자 ROI 추적 체계 구축이 필요."),
                "priority": "M", "kpi": "FCF / CapEx Ratio",
            })

    # 5. CapEx
    if L["cap_r"] is not None and L["cap_r"] > 0.12:
        implications.append({
            "title": f"CapEx 집중도 높음 ({_fmt_pct(L['cap_r'])}/매출, {_fmt_krw(L['capex'])}): 자산 ROI 추적 강화",
            "detail": ("대규모 투자 대비 자산 생애주기 관리·예방정비 체계 부재로 가동률 손실 및 유지보수 비용 증가. "
                       "투자 계획과 재무·운영 계획 간 실시간 연계가 필요."),
            "priority": "M", "kpi": "CapEx ROI / ROA",
        })

    # 6. Digital Transformation (항상 포함)
    implications.append({
        "title": "실시간 통합 경영 가시성: 인텔리전트 엔터프라이즈 전환 필요",
        "detail": (f"{yr_range} 다년도 재무 추세 분석 결과, 분산된 레거시 환경에서의 데이터 사일로·수작업 프로세스가 "
                   "의사결정 속도와 정확도를 제약. 통합 플랫폼 기반 실시간 경영 가시성 확보가 필수적."),
        "priority": "M", "kpi": "All KPIs",
    })

    # ── SAP 솔루션 아키텍처 & 개선과제 (KB 참조) ─────────────────────
    improvements = []
    _no = [1]
    def _add(**kw):
        kw["no"] = _no[0]; _no[0] += 1
        improvements.append(kw)

    def _sol(area_id: str) -> str:
        """KB에서 해당 개선과제의 solutions 리스트를 줄바꿈 문자열로 반환."""
        kb = _load_sap_kb()
        for area in kb.get("improvement_areas", []):
            if area.get("id") == area_id:
                return "\n".join(area.get("solutions", []))
        return ""

    def _ben(area_id: str) -> str:
        """KB에서 benefit 텍스트 반환."""
        kb = _load_sap_kb()
        for area in kb.get("improvement_areas", []):
            if area.get("id") == area_id:
                return area.get("benefit", "")
        return ""

    # 1. 재무 마감 & 경영 보고 (항상 포함)
    _add(
        area="재무 마감 및 경영 보고 고도화",
        kpi=f"OI Margin {_fmt_pct(L['oi_m'])} / Net Margin {_fmt_pct(L['net_m'])}",
        problem="수작업·분산 데이터 환경 → 결산 지연·오류·경영진 보고 적시성 저하·드릴다운 분석 불가",
        sap_solution=_sol("finance_close"),
        benefit=_ben("finance_close"),
        phase="Phase 1",
        priority="즉시 실행",
    )

    # 2. 운전자본 최적화
    if L["ccc"] is not None or L["dso"] is not None:
        parts = []
        if L["ccc"]:  parts.append(f"CCC {L['ccc']:.0f}일")
        if L["dso"]:  parts.append(f"DSO {L['dso']:.0f}일")
        if L["dpo"]:  parts.append(f"DPO {L['dpo']:.0f}일")
        _add(
            area="운전자본 최적화 (Working Capital)",
            kpi=" / ".join(parts) if parts else "운전자본 현황 분석 필요",
            problem="재고 과잉·채권 회수 지연·구매 협상력 미흡 → 현금 잠식·유동성 리스크 상시화",
            sap_solution=_sol("working_capital"),
            benefit=_ben("working_capital"),
            phase="Phase 1",
            priority="즉시 실행",
        )

    # 3. 공급망 가시성
    if L["inv"] is not None or L["dio"] is not None:
        _add(
            area="공급망 가시성 및 재고 최적화",
            kpi=f"DIO {L['dio']:.0f}일 / 재고 {_fmt_krw(L['inv'])}" if L["dio"] else f"재고 {_fmt_krw(L['inv'])}",
            problem="수요 예측 부정확·리드타임 불확실성·다단계 공급망 가시성 부재 → 재고 과잉·결품 반복",
            sap_solution=_sol("supply_chain"),
            benefit=_ben("supply_chain"),
            phase="Phase 1",
            priority="즉시 실행",
        )

    # 4. 구매·간접비 관리
    sga_str = (f"SG&A {_fmt_krw(L['sga'])} ({_fmt_pct(L['sga_r'])}/매출)"
               if L["sga"] else "간접비 현황 분석 필요")
    _add(
        area="구매·간접비 관리 (Procurement & Spend)",
        kpi=sga_str,
        problem="비정형 지출(Tail Spend) 가시성 부족·공급업체 리스크 모니터링 미흡·구매 컴플라이언스 취약",
        sap_solution=_sol("procurement"),
        benefit=_ben("procurement"),
        phase="Phase 2",
        priority="단기",
    )

    # 5. CapEx / 자산 관리
    if L["cap_r"] is not None and L["cap_r"] > 0.05:
        _add(
            area="자산·설비 관리 및 CapEx ROI",
            kpi=f"CapEx {_fmt_krw(L['capex'])} ({_fmt_pct(L['cap_r'])}/매출) / ROA {_fmt_pct(L['roa'])}",
            problem="자산 수명 주기 가시성 부족·예방정비 미흡 → 비계획 가동 중단·유지보수 비용 증가·ROA 저하",
            sap_solution=_sol("asset_mgmt"),
            benefit=_ben("asset_mgmt"),
            phase="Phase 2",
            priority="단기",
        )

    # 6. Analytics & AI
    _add(
        area="경영 분석·AI 기반 의사결정 고도화",
        kpi="실시간 KPI 모니터링 / 예측 분析 / 시나리오 계획",
        problem="분산 데이터·수작업 보고로 의사결정 지연·시나리오 계획 불가·이상 조기 탐지 불가",
        sap_solution=_sol("analytics_ai"),
        benefit=_ben("analytics_ai"),
        phase="Phase 3",
        priority="중기",
    )

    # 7. HR / 인재
    _add(
        area="인재 관리 및 인건비 최적화",
        kpi="인력 효율성 / HR 행정 자동화 / 핵심 인재 유지",
        problem="인력 배치 최적화 부재·성과 연계 보상 체계 미흡·HR 행정 수작업 비효율",
        sap_solution=_sol("hr"),
        benefit=_ben("hr"),
        phase="Phase 3",
        priority="중기",
    )

    # ── 로드맵 (KB 참조) ──────────────────────────────────────────────
    _ccc_display = f"{L['ccc']:.0f}" if L["ccc"] is not None else "N/A"
    kb_roadmap = _load_sap_kb().get("roadmap", [])
    roadmap = []
    for item in kb_roadmap:
        kpi_t = item.get("kpi_target", "").replace("{ccc}", _ccc_display)
        roadmap.append({
            "phase":      item.get("phase", ""),
            "theme":      item.get("theme", ""),
            "actions":    item.get("actions", []),
            "kpi_target": kpi_t,
        })

    return {
        "company":           company,
        "period":            f"FY{valid_years[0]} – FY{valid_years[-1]}",
        "latest_yr":         valid_years[-1],
        "governing_message": governing_message,
        "top_solutions":     top_solutions,
        "primary_pain":      primary[2],  # short desc of #1 pain point
        "summary": {
            "revenue":    L["rev"],    "oi_margin":  L["oi_m"],
            "net_margin": L["net_m"],  "ocf":        L["ocf"],
            "fcf":        L["fcf"],    "ccc":        L["ccc"],
            "rev_cagr":   rev_cagr,    "roa":        L["roa"],
            "capex":      L["capex"],  "cap_r":      L["cap_r"],
        },
        "implications":  implications,
        "improvements":  improvements,
        "roadmap":       roadmap,
    }


def _write_sap_sheet(ws, analysis: dict, extracted_at: str):
    """SAP Value Proposition / Governing Message 시트 작성"""
    _no_gridlines(ws)

    company = analysis["company"]
    period  = analysis["period"]
    summ    = analysis["summary"]
    impls   = analysis["implications"]
    imps    = analysis["improvements"]
    roadmap = analysis.get("roadmap", [])
    gov_msg = analysis.get("governing_message", "")
    top_sol = analysis.get("top_solutions", [])
    pain_1  = analysis.get("primary_pain", "")

    NCOLS = 7   # A–G
    AW6   = Alignment(horizontal="left", vertical="top", wrap_text=True)
    AW6C  = Alignment(horizontal="center", vertical="top", wrap_text=True)

    def _mr(r, c1, c2, val, font, fill, align=None):
        ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        _s(ws, r, c1, val, font=font, fill=fill, align=align or AL)
        for c in range(c1 + 1, c2 + 1):
            _s(ws, r, c, fill=fill)

    def _mr2(r1, r2, c1, c2, val, font, fill, align=None):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
        cell = ws.cell(row=r1, column=c1, value=val)
        cell.font = font; cell.fill = fill
        cell.alignment = align or AW6; cell.border = B_ROW
        for rr in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                if not (rr == r1 and cc == c1):
                    _s(ws, rr, cc, fill=fill, border=B_ROW)

    def _fmt_krw(v):
        # v 단위: 백만원  (1조 = 1,000,000 백만원)
        if v is None: return "N/A"
        sign = "-" if v < 0 else ""
        av = abs(v)
        if av >= 1_000_000: return f"{sign}₩{av/1_000_000:,.1f}조"
        if av >= 100_000:   return f"{sign}₩{av/100_000:,.1f}천억"
        if av >= 100:       return f"{sign}₩{av/100:,.0f}억"
        return f"{sign}₩{av:,.0f}백만"

    def _fmt_pct(v):
        return f"{v*100:.1f}%" if v is not None else "N/A"

    # ── 열 너비 ──────────────────────────────────────────────────
    # A(No/Phase) B(영역/주제) C(KPI근거) D(문제/현황) E(SAP솔루션) F(기대효과) G(로드맵/KPI목표)
    widths = [15, 24, 19, 32, 26, 29, 15]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    r = 1

    # ════════════════════════════════════════════════════════════
    # ① TITLE BAR
    # ════════════════════════════════════════════════════════════
    _row_height(ws, r, 32)
    _mr(r, 1, NCOLS, f"SAP Value Proposition  |  {company}", F_SAP_TITLE, FILL_SAP_BLUE, AL)
    r += 1

    _row_height(ws, r, 14)
    _mr(r, 1, NCOLS,
        f"Intelligent Enterprise  ·  분석 기간: {period}  ·  추출: {extracted_at}",
        F_SMALL, FILL_SAP_NAVY_DEEP, AL)
    r += 1

    # ════════════════════════════════════════════════════════════
    # ② GOVERNING MESSAGE  ★ 핵심 섹션
    # ════════════════════════════════════════════════════════════
    _row_height(ws, r, 12)
    _mr(r, 1, NCOLS, "", F_SMALL, FILL_WHITE)
    r += 1

    _row_height(ws, r, 20)
    _mr(r, 1, NCOLS, "★  Governing Message:  핵심 영업 포지셔닝", F_SAP_SECT, FILL_SAP_GOLD, AL)
    r += 1

    # Pain label row
    _row_height(ws, r, 14)
    _s(ws, r, 1, "핵심 과제", font=F_SAP_GOVLABEL, fill=FILL_SAP_GOLD_LIGHT, border=B_ROW, align=AC)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    _s(ws, r, 2, fill=FILL_SAP_GOLD_LIGHT, border=B_ROW)
    cell = ws.cell(row=r, column=3, value=pain_1)
    cell.font = _F(10, True, C_SAP_RED); cell.fill = FILL_SAP_GOLD_LIGHT
    cell.alignment = AL; cell.border = B_ROW
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=NCOLS)
    for c in range(4, NCOLS + 1):
        _s(ws, r, c, fill=FILL_SAP_GOLD_LIGHT, border=B_ROW)
    r += 1

    # Message body (multi-line, gold background)
    msg_lines = gov_msg.split("\n")
    msg_height = max(70, 18 * len(msg_lines))
    _row_height(ws, r, msg_height)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=NCOLS)
    cell = ws.cell(row=r, column=1, value=gov_msg)
    cell.font = F_SAP_GOVMSG; cell.fill = FILL_SAP_GOLD_LIGHT
    cell.alignment = AW6; cell.border = B_ROW
    for c in range(2, NCOLS + 1):
        _s(ws, r, c, fill=FILL_SAP_GOLD_LIGHT, border=B_ROW)
    r += 1

    # Top solutions strip
    if top_sol:
        _row_height(ws, r, 16)
        _s(ws, r, 1, "핵심 솔루션", font=F_SAP_GOVLABEL, fill=FILL_SAP_GOLD, border=B_ROW, align=AC)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        _s(ws, r, 2, fill=FILL_SAP_GOLD, border=B_ROW)
        sol_text = "  →  ".join(top_sol)
        cell = ws.cell(row=r, column=3, value=sol_text)
        cell.font = _F(9, True, C_WHITE); cell.fill = FILL_SAP_GOLD
        cell.alignment = AL; cell.border = B_ROW
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=NCOLS)
        for c in range(4, NCOLS + 1):
            _s(ws, r, c, fill=FILL_SAP_GOLD, border=B_ROW)
        r += 1

    # ════════════════════════════════════════════════════════════
    # ③ KEY FINANCIALS SNAPSHOT
    # ════════════════════════════════════════════════════════════
    _row_height(ws, r, 12)
    _mr(r, 1, NCOLS, "", F_SMALL, FILL_WHITE)
    r += 1

    _row_height(ws, r, 18)
    _mr(r, 1, NCOLS, "■  재무 현황 요약 (Key Financials Snapshot)",
        F_SAP_SECT, FILL_NAVY, AL)
    r += 1

    kf_rows = [
        ("매출 (Revenue)",        _fmt_krw(summ["revenue"]),
         f"CAGR {summ['rev_cagr']*100:+.1f}%" if summ["rev_cagr"] else ""),
        ("영업이익률 (OI Margin)", _fmt_pct(summ["oi_margin"]),  "목표: 업종 평균 이상"),
        ("순이익률 (Net Margin)",  _fmt_pct(summ["net_margin"]), ""),
        ("영업현금흐름 (OCF)",     _fmt_krw(summ["ocf"]),        ""),
        ("잉여현금흐름 (FCF)",     _fmt_krw(summ["fcf"]),        "FCF > 0 유지 목표"),
        ("현금전환주기 (CCC)",
         f"{summ['ccc']:.0f}일" if summ["ccc"] is not None else "N/A",
         "낮을수록 우수 / 업종 벤치마크 비교 필요"),
        ("ROA",                   _fmt_pct(summ["roa"]),         ""),
        ("CapEx / 매출",
         _fmt_pct(summ["cap_r"]) if summ.get("cap_r") else "N/A",
         _fmt_krw(summ.get("capex"))),
    ]

    _row_height(ws, r, 14)
    hdr_kf = ["", "지표", "", f"FY{analysis['latest_yr']} 수치", "", "비고", ""]
    hdr_fills_kf = [FILL_NAVY_MID] * NCOLS
    for ci in range(1, NCOLS + 1):
        _s(ws, r, ci, hdr_kf[ci - 1], font=F_SAP_HDR, fill=FILL_NAVY_MID,
           border=B_SECT, align=AC)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
    _s(ws, r, 2, "지표", font=F_SAP_HDR, fill=FILL_NAVY_MID, border=B_SECT, align=AL)
    _s(ws, r, 5, "비고", font=F_SAP_HDR, fill=FILL_NAVY_MID, border=B_SECT, align=AL)
    r += 1

    for label, val, note in kf_rows:
        _row_height(ws, r, 14)
        fill = FILL_STRIPE if r % 2 == 0 else FILL_WHITE
        _s(ws, r, 1, "", fill=fill, border=B_ROW)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        _s(ws, r, 2, label, font=F_LABEL, fill=fill, border=B_ROW, align=AL)
        for c in (3, 4):
            _s(ws, r, c, fill=fill, border=B_ROW)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=5)
        _s(ws, r, 5, val,  font=F_BOLD,  fill=fill, border=B_ROW, align=AR)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        _s(ws, r, 6, note, font=F_SMALL, fill=fill, border=B_ROW, align=AL)
        _s(ws, r, 7, fill=fill, border=B_ROW)
        r += 1

    # ════════════════════════════════════════════════════════════
    # ④ 시사점 (Key Implications)
    # ════════════════════════════════════════════════════════════
    _row_height(ws, r, 12)
    _mr(r, 1, NCOLS, "", F_SMALL, FILL_WHITE)
    r += 1

    _row_height(ws, r, 18)
    _mr(r, 1, NCOLS, "■  시사점 (Key Implications)", F_SAP_SECT, FILL_NAVY, AL)
    r += 1

    _row_height(ws, r, 14)
    for ci, (h, hf) in enumerate(
        zip(["#", "시사점 제목", "", "", "관련 KPI", "우선순위", ""],
            [FILL_NAVY_MID] * NCOLS), 1
    ):
        _s(ws, r, ci, h, font=F_SAP_HDR, fill=FILL_NAVY_MID, border=B_SECT, align=AC)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=5)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    r += 1

    prio_fill  = {"H": _fill("FFF0F0"), "M": FILL_STRIPE}
    prio_label = {"H": "⚠ High", "M": "● Medium"}
    prio_font  = {"H": _F(9, True, C_SAP_RED), "M": _F(9, True, C_NAVY_MID)}

    for i, impl in enumerate(impls, 1):
        prio = impl.get("priority", "M")
        fill = prio_fill.get(prio, FILL_STRIPE)
        kpi  = impl.get("kpi", "")

        _row_height(ws, r, 15)
        _s(ws, r, 1, f"{i:02d}", font=F_SAP_IDX, fill=fill, border=B_ROW, align=AC)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        _s(ws, r, 2, impl["title"], font=F_SAP_IMPL, fill=fill, border=B_ROW, align=AL)
        for c in (3, 4): _s(ws, r, c, fill=fill, border=B_ROW)
        _s(ws, r, 5, kpi, font=F_SMALL, fill=fill, border=B_ROW, align=AL)
        ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
        _s(ws, r, 6, prio_label.get(prio, ""), font=prio_font.get(prio, F_SMALL),
           fill=fill, border=B_ROW, align=AC)
        _s(ws, r, 7, fill=fill, border=B_ROW)
        r += 1

        detail_rows = max(2, len(impl["detail"]) // 100 + 1)
        _row_height(ws, r, 14 * detail_rows)
        _s(ws, r, 1, "", fill=FILL_WHITE, border=B_ROW)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=NCOLS)
        cell = ws.cell(row=r, column=2, value=impl["detail"])
        cell.font = F_SAP_BODY; cell.fill = FILL_WHITE
        cell.alignment = AW6; cell.border = B_ROW
        for c in range(3, NCOLS + 1):
            _s(ws, r, c, fill=FILL_WHITE, border=B_ROW)
        r += 1

    # ════════════════════════════════════════════════════════════
    # ⑤ SAP 솔루션 아키텍처 & 주요/개선과제
    # ════════════════════════════════════════════════════════════
    _row_height(ws, r, 12)
    _mr(r, 1, NCOLS, "", F_SMALL, FILL_WHITE)
    r += 1

    _row_height(ws, r, 18)
    _mr(r, 1, NCOLS,
        "■  SAP 솔루션 아키텍처 & 주요/개선과제 (Key Improvement Areas)",
        F_SAP_SECT, FILL_NAVY, AL)
    r += 1

    _row_height(ws, r, 16)
    imp_hdrs = ["#", "과제 영역", "현황 / KPI 근거", "문제점 / 기회",
                "SAP 솔루션", "기대 효과 (Business Value)", "로드맵"]
    imp_fills = [FILL_NAVY_MID, FILL_NAVY_MID, FILL_NAVY_MID,
                 FILL_NAVY_MID, FILL_SAP_BLUE, _fill(C_SAP_GREEN), FILL_NAVY_MID]
    for ci, (h, hf) in enumerate(zip(imp_hdrs, imp_fills), 1):
        _s(ws, r, ci, h, font=F_SAP_HDR, fill=hf, border=B_SECT, align=AC)
    r += 1

    phase_fills = {
        "Phase 1": FILL_SAP_PHASE1,
        "Phase 2": FILL_SAP_PHASE2,
        "Phase 3": FILL_SAP_PHASE3,
    }

    for imp in imps:
        detail_lines = max(3, max(
            len(imp.get("problem", "")) // 30,
            len(imp.get("sap_solution", "")) // 22,
            len(imp.get("benefit", "")) // 26,
        ) + 1)
        row_h = max(56, 17 * detail_lines)
        _row_height(ws, r, row_h)
        fill     = FILL_STRIPE if imp["no"] % 2 == 0 else FILL_WHITE
        ph_str   = imp.get("phase", "Phase 1")
        ph_fill  = phase_fills.get(ph_str, FILL_SAP_PHASE1)
        prio_str = imp.get("priority", "")

        def _tc(col, val, fnt, bg=None, aln=None):
            cell = ws.cell(row=r, column=col, value=val)
            cell.font = fnt; cell.fill = bg or fill
            cell.alignment = aln or AW6; cell.border = B_ROW

        _tc(1, imp["no"],              F_SAP_IDX,  fill, AW6C)
        _tc(2, imp["area"],            F_SAP_IMPL)
        _tc(3, imp.get("kpi",""),      F_LABEL)
        _tc(4, imp.get("problem",""),  F_SAP_BODY)
        _tc(5, imp.get("sap_solution",""), F_SAP_SOL, FILL_WHITE)
        _tc(6, imp.get("benefit",""),  F_SAP_BEN,  FILL_SAP_GREEN)
        cell7 = ws.cell(row=r, column=7, value=f"{ph_str}\n{prio_str}")
        cell7.font = F_SAP_PHASE; cell7.fill = ph_fill
        cell7.alignment = AW6C; cell7.border = B_ROW
        r += 1

    # ════════════════════════════════════════════════════════════
    # ⑥ 구현 로드맵
    # ════════════════════════════════════════════════════════════
    _row_height(ws, r, 12)
    _mr(r, 1, NCOLS, "", F_SMALL, FILL_WHITE)
    r += 1

    _row_height(ws, r, 18)
    _mr(r, 1, NCOLS, "■  구현 로드맵 (Implementation Roadmap)", F_SAP_SECT, FILL_NAVY, AL)
    r += 1

    _row_height(ws, r, 16)
    rm_hdrs = ["단계", "주제", "", "핵심 실행 과제", "", "", "KPI 목표"]
    rm_fills = [FILL_SAP_NAVY_DEEP] * NCOLS
    for ci, h in enumerate(rm_hdrs, 1):
        _s(ws, r, ci, h, font=F_SAP_HDR, fill=FILL_SAP_NAVY_DEEP, border=B_SECT, align=AC)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
    r += 1

    ph_bg_map = {"Phase 1": FILL_SAP_PHASE1, "Phase 2": FILL_SAP_PHASE2, "Phase 3": FILL_SAP_PHASE3}
    ph_ft_map = {"Phase 1": _F(9, True, "1A5276"), "Phase 2": _F(9, True, "7D6608"), "Phase 3": _F(9, True, "1E8449")}

    for rd_item in roadmap:
        ph    = rd_item["phase"]
        theme = rd_item["theme"]
        acts  = rd_item["actions"]
        kpi_t = rd_item.get("kpi_target", "")
        bg    = ph_bg_map.get(ph.split()[0] + " " + ph.split()[1], FILL_STRIPE)
        ft    = ph_ft_map.get(ph.split()[0] + " " + ph.split()[1], F_SAP_PHASE)
        n_act = len(acts)
        row_h = max(72, 18 * (n_act + 1))
        _row_height(ws, r, row_h)

        acts_text = "\n".join(f"• {a}" for a in acts)

        cell_ph = ws.cell(row=r, column=1, value=ph)
        cell_ph.font = ft; cell_ph.fill = bg
        cell_ph.alignment = AW6C; cell_ph.border = B_ROW

        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        cell_th = ws.cell(row=r, column=2, value=theme)
        cell_th.font = _F(9, True, C_NAVY); cell_th.fill = bg
        cell_th.alignment = AW6; cell_th.border = B_ROW
        _s(ws, r, 3, fill=bg, border=B_ROW)

        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=6)
        cell_ac = ws.cell(row=r, column=4, value=acts_text)
        cell_ac.font = F_SAP_BODY; cell_ac.fill = bg
        cell_ac.alignment = AW6; cell_ac.border = B_ROW
        for c in (5, 6): _s(ws, r, c, fill=bg, border=B_ROW)

        cell_kp = ws.cell(row=r, column=7, value=kpi_t)
        cell_kp.font = ft; cell_kp.fill = bg
        cell_kp.alignment = AW6; cell_kp.border = B_ROW
        r += 1

    # ════════════════════════════════════════════════════════════
    # ⑦ Footer
    # ════════════════════════════════════════════════════════════
    _row_height(ws, r, 12)
    _mr(r, 1, NCOLS, "", F_SMALL, FILL_WHITE)
    r += 1

    _row_height(ws, r, 13)
    footer = ("※ 본 분석은 공개 재무 데이터 기반 SAP 영업/프리세일즈 참고용 자료입니다. "
              "실제 고객 제안 시 현장 Discovery 인터뷰 및 정성 분석과 반드시 병행하여 활용하시기 바랍니다.  "
              "| © SAP SE  Confidential: Internal Use Only")
    _mr(r, 1, NCOLS, footer, F_SMALL, FILL_STRIPE, AL)


# ─────────────────────────────────────────────────────────────────
# 커버 시트
# ─────────────────────────────────────────────────────────────────

def _write_cover(ws, company: str, region: str, currency_original: str,
                 krw_rate: float, valid_years: list[int], extracted_at: str):
    _no_gridlines(ws)
    _row_height(ws, 1, 34)
    _merge_fill(ws, 1, 1, 4, "Financial Data Extractor",
                _F(16, True, C_WHITE), FILL_NAVY, AL)
    _row_height(ws, 2, 18)
    _merge_fill(ws, 2, 1, 4, "Financial Analysis Report",
                _F(11, False, C_WHITE), FILL_NAVY_MID, AL)

    src_label = {"K": "국내 (DART)", "U": "미국 (SEC EDGAR)", "F": "기타 (Yahoo Finance)"}.get(region, region)
    rows = [
        ("기업명",          company),
        ("지역/소스",        src_label),
        ("원본 통화",        currency_original),
        ("KRW 환율 적용",    f"1 {currency_original} = ₩{krw_rate:,.0f}"),
        ("분석 기간",        f"FY{min(valid_years)} – FY{max(valid_years)}"),
        ("표시 단위",        "백만원 (KRW Millions) / EPS: 원본통화 주당"),
        ("추출 일시",        extracted_at),
        ("데이터 출처",      "DART OpenAPI / SEC EDGAR XBRL / Yahoo Finance"),
        ("",              ""),
        ("시트 구성",        ""),
        ("  Income Statement",   "손익계산서: 전체 계정"),
        ("  Balance Sheet",      "재무상태표: 전체 계정"),
        ("  Cash Flow",          "현금흐름표: 전체 계정"),
        ("  Financial Metrics",  "23개 재무지표 (수식 포함)"),
    ]
    # Yahoo Finance 특이사항 주석
    if region == "F":
        rows.insert(8, ("⚠ Yahoo 데이터 유의",
                        "영업이익은 Yahoo normalized 값 (IFRS와 상이할 수 있음). "
                        "EPS는 원본통화 주당 기준. 최근 4개 회계연도만 제공."))

    for i, (k, v) in enumerate(rows, 4):
        is_blank   = (k == "")
        is_warn    = k.startswith("⚠")
        is_section = k == "시트 구성"
        is_header  = k.startswith("  ") or is_section

        # 행 높이: 빈 구분행 → 6, 경고행 → 34(2줄), 섹션 헤더 → 20, 일반 → 17
        h = 6 if is_blank else 34 if is_warn else 20 if is_section else 17
        _row_height(ws, i, h)

        fill = FILL_STRIPE if i % 2 == 0 else FILL_WHITE
        val_align = AW if is_warn else AL   # 경고행만 wrap_text

        _s(ws, i, 1, k, font=F_BOLD if is_header else F_LABEL,
           fill=fill, border=B_ROW, align=AL)
        _s(ws, i, 2, v, font=F_LABEL, fill=fill, border=B_ROW, align=val_align)
        for c in range(3, 5):
            _s(ws, i, c, fill=fill, border=B_ROW)

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 52   # 경고 텍스트가 충분히 표시되도록


# ─────────────────────────────────────────────────────────────────
# Main entry point
# ─────────────────────────────────────────────────────────────────

def build_excel(
    output_path: str,
    company: str,
    region: str,
    currency_original: str,
    year_data: dict[int, dict],        # {year: {key: KRW value}}
    valid_years: list[int],
    raw_by_year_dart: Optional[dict],  # DART 전용 {year: {IS/BS/CF: rows}}
    krw_rate: float,
    log=None,
    include_sap_analysis: bool = False,
) -> str:
    if log is None:
        log = print

    wb = Workbook()
    wb.remove(wb.active)
    extracted_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    safe = company[:20].replace("/", "-").replace("\\", "-")

    # FCF 계산
    fcf_by_year: dict[int, Optional[float]] = {}
    for yr in valid_years:
        d = year_data.get(yr, {})
        ocf = d.get("operating_cashflow")
        capex = d.get("capex")
        if ocf is not None:
            capex_abs = abs(capex) if capex else 0
            fcf_by_year[yr] = (ocf - capex_abs) / UNIT_DIVISOR
        else:
            fcf_by_year[yr] = None

    # ── Cover ──
    log("  Excel: Cover 시트...")
    ws_cover = wb.create_sheet("Cover")
    _write_cover(ws_cover, company, region, currency_original,
                 krw_rate, valid_years, extracted_at)

    # ── IS / BS / CF ──
    if raw_by_year_dart:
        # DART: 원시 전체 계정 표시
        log("  Excel: 손익계산서 (DART 전체 계정)...")
        ws_is = wb.create_sheet("Income Statement")
        is_key_row = _write_dart_raw_sheet(
            ws_is, raw_by_year_dart, "IS",
            "손익계산서 (Income Statement)",
            company, valid_years, extracted_at, log=log)

        log("  Excel: 재무상태표 (DART 전체 계정)...")
        ws_bs = wb.create_sheet("Balance Sheet")
        bs_key_row = _write_dart_raw_sheet(
            ws_bs, raw_by_year_dart, "BS",
            "재무상태표 (Balance Sheet)",
            company, valid_years, extracted_at, log=log)

        log("  Excel: 현금흐름표 (DART 전체 계정)...")
        ws_cf = wb.create_sheet("Cash Flow")
        cf_key_row = _write_dart_raw_sheet(
            ws_cf, raw_by_year_dart, "CF",
            "현금흐름표 (Cash Flow)",
            company, valid_years, extracted_at, log=log)

        # DART: 한국어 계정명 키 → 표준 키로 변환 (Metrics 수식 참조용)
        is_key_row = _dart_map_std_keys(is_key_row)
        bs_key_row = _dart_map_std_keys(bs_key_row)
        cf_key_row = _dart_map_std_keys(cf_key_row)
    else:
        # EDGAR / Yahoo: 표준 레이아웃
        log("  Excel: 손익계산서 (표준 레이아웃)...")
        ws_is = wb.create_sheet("Income Statement")
        is_key_row = _write_statement_sheet(
            ws_is, IS_LAYOUT, year_data, valid_years,
            "손익계산서 (Income Statement)", company, "KRW", extracted_at)

        log("  Excel: 재무상태표 (표준 레이아웃)...")
        ws_bs = wb.create_sheet("Balance Sheet")
        bs_key_row = _write_statement_sheet(
            ws_bs, BS_LAYOUT, year_data, valid_years,
            "재무상태표 (Balance Sheet)", company, "KRW", extracted_at)

        log("  Excel: 현금흐름표 (표준 레이아웃)...")
        ws_cf = wb.create_sheet("Cash Flow")
        cf_key_row = _write_statement_sheet(
            ws_cf, CF_LAYOUT, year_data, valid_years,
            "현금흐름표 (Cash Flow)", company, "KRW", extracted_at,
            fcf_by_year=fcf_by_year)

    # ── Financial Metrics ──
    log("  Excel: Financial Metrics (수식 포함)...")
    ws_m = wb.create_sheet("Financial Metrics")

    _write_metrics_sheet(
        ws_m, year_data, valid_years, company, extracted_at,
        is_sheet_name="Income Statement",
        bs_sheet_name="Balance Sheet",
        cf_sheet_name="Cash Flow",
        is_key_row=is_key_row,
        bs_key_row=bs_key_row,
        cf_key_row=cf_key_row,
    )

    # ── SAP Value Proposition (선택) ──
    if include_sap_analysis:
        log("  Excel: SAP Value Proposition 분석 중...")
        sap_data = _generate_sap_analysis(year_data, valid_years, company)
        ws_sap = wb.create_sheet("SAP Value Proposition")
        _write_sap_sheet(ws_sap, sap_data, extracted_at)
        log("  Excel: SAP Value Proposition 시트 완료")

    log(f"  Excel: 저장 중 → {output_path}")
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    wb.save(output_path)
    log(f"  ✅ 완료: {output_path}")
    return output_path
