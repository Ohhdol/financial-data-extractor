"""
IB-Style Excel Builder
 - KRW 단위 (백만원) 표기
 - 전체 계정 목록 (full line items)
 - Metrics 시트: 계산이 끝난 숫자 값을 기록 (ADR 0025 — Excel 수식이 아님)
"""
from __future__ import annotations

import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
import yaml
from openpyxl import Workbook
from modules.financial_metrics import calc_metrics, calc_ttm_ebitda
from modules import price_lookup
from modules import sector as sector_rules
# EXPENSE_MAGNITUDE_KEYS is normalized to abs() at the source in
# extract_dart() for DART annual data — this import matters only for
# EDGAR/quarterly data, which don't go through that normalization.
from modules.dart_client import EXPENSE_MAGNITUDE_KEYS as _EXPENSE_MAGNITUDE_KEYS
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
AL2 = Alignment(horizontal="left",  vertical="center", indent=2)  # 들여쓰기
# Title bars are a single merged row of fixed width regardless of how long
# the title text ends up (company name length, unit-label suffix, etc.) —
# merged cells clip instead of overflowing into neighboring cells, unlike a
# plain cell. shrink_to_fit guarantees the whole title stays on one line and
# visible, whatever the combination of title/company/unit-label lengths.
AL_TITLE = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)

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
# ADR 0027: negative values render as parentheses (Excel format's second,
# semicolon-separated branch) in addition to the existing red font — the
# red font is still applied separately based on `val < 0` in
# write_period_sheet, so this is additive, not a replacement.
FMT_KRW   = '#,##0;(#,##0)'    # ₩ 표기는 헤더에, 셀 값은 숫자로
# calc_metrics()'s _pct() already multiplies by 100 (returns e.g. 61.02 for
# "61.02%"), so this must NOT be Excel's native '%' format code (which
# multiplies by 100 again on display, turning 61.02 into "6102.0%"). This is
# a literal quoted suffix — displays the stored value as-is with "%" appended.
FMT_PCT   = '0.00"%";(0.00"%")'
FMT_PCT1  = '0.00%;(0.00%)'
FMT_DAY   = '0.0"일";(0.0"일")'
FMT_RATIO = '0.0"x";(0.0"x")'
FMT_EPS   = '#,##0.00;(#,##0.00)'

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


def _apply_print_defaults(ws, last_row: int, last_col: int) -> None:
    """Minimal print-safety baseline (ADR 0027 Phase 3): landscape, fit-to-
    width, explicit print area. Deliberately does not set headers/footers or
    repeat rows — out of scope this round."""
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:{get_column_letter(last_col)}{last_row}"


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
    (None,                "ASSETS / 자산",                    "section"),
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
    (None,                "LIABILITIES / 부채",               "section"),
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
    (None,                "EQUITY / 자본",                    "section"),
    ("common_stock",      "자본금 (Common Stock)",            "indent"),
    ("apic",              "주식발행초과금 (APIC)",              "indent"),
    ("retained_earnings", "이익잉여금 (Retained Earnings)",   "indent"),
    ("aoci",              "기타포괄손익 (AOCI)",               "indent"),
    ("treasury_stock",    "자기주식 (Treasury Stock)",         "indent"),
    ("stockholders_equity","자본총계 (Total Equity)",         "total"),
]

CF_LAYOUT = [
    (None,                "OPERATING ACTIVITIES / 영업",       "section"),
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
    (None,                "INVESTING ACTIVITIES / 투자",       "section"),
    ("capex",             "  유형자산취득 (CapEx)",             "indent"),
    ("acquisitions",      "  사업인수 (Acquisitions)",          "indent"),
    ("purchases_investments","  투자자산취득 (Invest. Purch.)", "indent"),
    ("proceeds_investments","  투자자산처분 (Invest. Proc.)",   "indent"),
    ("other_investing",   "  기타 투자활동 (Other)",            "indent"),
    ("investing_cashflow","투자활동현금흐름 (Investing CF)",     "total"),
    (None,                "",                                "blank"),
    (None,                "FINANCING ACTIVITIES / 재무",       "section"),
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


# ─────────────────────────────────────────────────────────────────
# 공통: 헤더 블록 + 연도 헤더
# ─────────────────────────────────────────────────────────────────

def _no_gridlines(ws):
    ws.sheet_view.showGridLines = False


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
    na_keys: frozenset = frozenset(),
) -> None:
    """Generic table writer: opaque period-label columns, minimal uniform style.

    Layout: row 1 = title, row 2 = period headers, row 3+ = data rows.
    row_defs: (key, label, row_type, fmt). row_type in
    {"data","total","subtotal","section","blank"}; blank rows are skipped
    (no key lookup). fmt selects the number format for that row's cells.
    na_keys: row keys whose empty cells render "N/A" (not applicable to the
    filer's industry, ADR 0029) instead of "–" (applicable but no data).
    """
    _no_gridlines(ws)
    has_snapshot = snapshot_label is not None
    n_cols = 1 + len(period_labels) + (1 if has_snapshot else 0)

    _row_height(ws, 1, 22)
    _merge_fill(ws, 1, 1, n_cols, f"{title}  |  {company}  |  {unit_label}",
                F_TITLE, FILL_NAVY, AL_TITLE)

    _s(ws, 2, 1, "계정과목", font=F_HDR, fill=FILL_NAVY_MID, align=AL, border=B_SECT)
    for j, label in enumerate(period_labels):
        _s(ws, 2, 2 + j, label, font=F_HDR, fill=FILL_NAVY_MID, align=AR, border=B_SECT)
    if has_snapshot:
        snap_col = 2 + len(period_labels)
        _s(ws, 2, snap_col, snapshot_label, font=F_HDR, fill=FILL_NAVY_MID,
           align=AR, border=B_SECT)

    # ADR 0027 (Phase 1 palette audit): FILL_STRIPE/FILL_SUBTOTAL/FILL_TOTAL/
    # FILL_NAVY_LT and F_SECT/F_TOTAL/F_LABEL_IND were defined at module load
    # but never applied here — this row loop previously rendered every
    # total/subtotal/section row identically (bold black text + border only,
    # no shading), and plain data rows had no zebra striping at all. Wiring
    # up the existing constants (no new colors) restores the visual
    # hierarchy the palette was designed for.
    _ROW_BG = {"total": FILL_TOTAL, "subtotal": FILL_SUBTOTAL}
    _ROW_LABEL_FONT = {"total": F_TOTAL, "subtotal": F_BOLD, "indent": F_LABEL_IND}

    r = 3
    for (key, label, row_type, fmt) in row_defs:
        if row_type == "blank":
            _row_height(ws, r, 6)
            r += 1
            continue

        is_bold = row_type in ("total", "subtotal", "section")
        border = B_TOTAL if row_type == "total" else B_SECT if row_type == "section" else B_ROW

        if row_type == "section":
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n_cols)
            _s(ws, r, 1, label, font=F_SECT, fill=FILL_NAVY_LT, border=border, align=AL)
            for c in range(2, n_cols + 1):
                _s(ws, r, c, fill=FILL_NAVY_LT, border=border)
            r += 1
            continue

        # Zebra stripe for plain data/indent rows; total/subtotal rows get
        # their own shading instead (no striping under a total bar).
        fill = _ROW_BG.get(row_type) or (FILL_STRIPE if r % 2 == 0 else FILL_WHITE)
        label_font = _ROW_LABEL_FONT.get(row_type, F_LABEL)

        _s(ws, r, 1, label, font=label_font, fill=fill, border=border, align=AL)

        for j, period_label in enumerate(period_labels):
            col = 2 + j
            val = values.get(period_label, {}).get(key) if key else None
            if val is None:
                _s(ws, r, col, "N/A" if key in na_keys else "–",
                   font=F_SMALL, fill=fill, border=border, align=AC)
            else:
                num_font = F_TOTAL if row_type == "total" else \
                    F_BOLD if row_type == "subtotal" else \
                    (F_NUM_NEG if val < 0 else F_NUM)
                _s(ws, r, col, val, font=num_font, fill=fill, border=border,
                   align=AR, fmt=_ROW_FMT.get(fmt, FMT_KRW))

        if has_snapshot:
            snap_val = (snapshot_values or {}).get(key) if key else None
            if snap_val is None:
                _s(ws, r, snap_col, "–", font=F_SMALL, fill=fill, border=border, align=AC)
            else:
                snap_font = F_TOTAL if row_type == "total" else \
                    F_BOLD if row_type == "subtotal" else F_NUM
                _s(ws, r, snap_col, snap_val, font=snap_font, fill=fill, border=border,
                   align=AR, fmt=_ROW_FMT.get(fmt, FMT_KRW))
        r += 1

    ws.column_dimensions["A"].width = 36
    for j in range(len(period_labels)):
        ws.column_dimensions[get_column_letter(2 + j)].width = 16
    if has_snapshot:
        ws.column_dimensions[get_column_letter(snap_col)].width = 20
    # String coordinate, not ws.cell(...) — a section row (e.g. BS_LAYOUT's
    # "ASSETS" banner) can land on row 3 and merges across column B, turning
    # ws.cell(row=3, column=2) into a MergedCell that freeze_panes can't read.
    ws.freeze_panes = "B3"
    _apply_print_defaults(ws, last_row=r - 1, last_col=n_cols)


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
# IS/BS/CF 원본 시트 — DART가 공시한 계정을 캐노니컬 레이아웃 매핑 없이,
# 연도별로 있는 그대로 나열한다 ("복사 붙이기" 방식). 계정명을 연도 간에
# 정렬/매칭하려는 시도를 하지 않으므로, 업종별 계정 불일치(증권사 등)나
# 공시 포맷 변경으로 데이터가 빠지는 일이 없다. 서식은 최소한으로 —
# 완전성이 우선이라는 명시적 요청에 따른 것.
# ─────────────────────────────────────────────────────────────────

def _parse_dart_amount(raw) -> Optional[float]:
    cleaned = str(raw or "").replace(",", "").replace(" ", "").strip()
    if not cleaned or cleaned in ("-", "—"):
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def _write_raw_statement_sheet(ws, statement_key: str, title: str, company: str,
                                raw_by_year: dict, extracted_at: str):
    """ADR 0027 (Phase 2, revised after visual review): pivoted to the same
    accounts-as-rows / years-as-columns shape as canonical sheets, built by
    delegating straight to write_period_sheet — same title bar, header,
    zebra stripe, print defaults, and negative-number convention, with no
    styling code duplicated. Every row is row_type "data": raw dump has no
    semantic knowledge of which account is a total, and inventing that from
    account_nm would reintroduce the misclassification risk this mode exists
    to avoid (ADR 0027 §8). An account keeps the same row across years only
    when DART discloses it under the exact same label; a label that changes
    year to year lands as two separate rows — expected, since aligning those
    would require the semantic mapping this mode deliberately doesn't have."""

    def _ord_key(row):
        try:
            return int(row.get("ord") or 0)
        except (TypeError, ValueError):
            return 0

    period_labels = [f"FY{year}" for year in sorted(raw_by_year.keys())]
    row_defs: list[tuple] = []
    seen_accounts: set[str] = set()
    values: dict[str, dict] = {label: {} for label in period_labels}

    for year in sorted(raw_by_year.keys()):
        period_label = f"FY{year}"
        entries = (raw_by_year[year] or {}).get(statement_key) or []
        for row in sorted(entries, key=_ord_key):
            account_nm = (row.get("account_nm") or "").strip()
            if not account_nm:
                continue
            # "주당" (per-share, e.g. 기본주당이익/희석주당이익/주당배당금) is a
            # units fact about the label, not a totals/semantics judgment call
            # — unlike ADR 0027 §8's rejected "합계"/"총계" keyword matching,
            # there's no plausible false positive here. Skipping the 백만원
            # scale for these keeps the value correct instead of turning
            # e.g. ₩15,200/주 into 0.0152.
            is_per_share = "주당" in account_nm
            if account_nm not in seen_accounts:
                seen_accounts.add(account_nm)
                row_defs.append((account_nm, account_nm, "data",
                                  "eps" if is_per_share else "krw"))
            amount = _parse_dart_amount(row.get("thstrm_amount"))
            if amount is not None:
                values[period_label][account_nm] = amount if is_per_share else amount / UNIT_DIVISOR

    # No "(미가공)" suffix here — Cover already explains "DART 공시 원본
    # (미가공, 매핑 없음)" once, and repeating it on every statement sheet's
    # title bar read as visual clutter. Falls through to write_period_sheet's
    # default unit_label ("단위: 백만원"), same as canonical sheets.
    write_period_sheet(ws, title, company, period_labels, row_defs, values,
                        extracted_at)


# ─────────────────────────────────────────────────────────────────
# 커버 시트
# ─────────────────────────────────────────────────────────────────

def _write_cover(ws, company: str, region: str, currency_original: str,
                 krw_rate: float, valid_years: list[int], extracted_at: str,
                 missing_years: Optional[list[int]] = None,
                 raw_statements: bool = False,
                 sector: Optional[str] = None,
                 sap_omitted: bool = False,
                 failed_years: Optional[list[int]] = None,
                 fs_basis_by_year: Optional[dict[int, str]] = None):
    _no_gridlines(ws)
    _row_height(ws, 1, 34)
    _merge_fill(ws, 1, 1, 4, "Financial Data Extractor",
                _F(16, True, C_WHITE), FILL_NAVY, AL)
    _row_height(ws, 2, 18)
    _merge_fill(ws, 2, 1, 4, "Financial Analysis Report",
                _F(11, False, C_WHITE), FILL_NAVY_MID, AL)

    src_label = {"K": "국내 (DART)", "U": "미국 (SEC EDGAR)"}.get(region, region)
    rows = [
        ("기업명",          company),
        ("지역/소스",        src_label),
        ("원본 통화",        currency_original),
        ("KRW 환율 적용",    f"1 {currency_original} = ₩{krw_rate:,.0f}"),
        ("분석 기간",        f"FY{min(valid_years)} – FY{max(valid_years)}"),
        ("표시 단위",        "백만원 (KRW Millions) / EPS: 원본통화 주당"),
        ("추출 일시",        extracted_at),
        ("데이터 출처",      "DART OpenAPI / SEC EDGAR XBRL"),
    ]
    if missing_years:
        years_str = ", ".join(f"FY{y}" for y in sorted(missing_years))
        rows.append(("⚠ 데이터 없음", f"{years_str} — 공시된 재무제표 없음 (요청 기간 중 일부)"))
    wrap_keys: set[str] = set()
    if failed_years:
        # ADR 0029 §7: a lookup that failed is not the same as "no disclosure" —
        # the user should retry rather than conclude the company has no filing.
        years_str = ", ".join(f"FY{y}" for y in sorted(failed_years))
        rows.append(("⚠ 조회 실패", f"{years_str} — DART 일시 오류로 조회하지 못함 "
                                   "(미공시 아님, 재실행 필요)"))
        wrap_keys.add("⚠ 조회 실패")
    if fs_basis_by_year:
        _basis_name = {"CFS": "연결(CFS)", "OFS": "별도(OFS)"}
        used = sorted(set(fs_basis_by_year.values()))
        if len(used) == 1:
            basis = _basis_name.get(used[0], used[0])
        else:
            basis = ("⚠ 기준 혼재 — " + ", ".join(
                f"FY{y}: {_basis_name.get(b, b)}" for y, b in sorted(fs_basis_by_year.items())))
        rows.append(("재무제표 기준", basis))
        wrap_keys.add("재무제표 기준")
    if sector == sector_rules.FINANCIAL:
        # ADR 0029: say why cells are N/A instead of leaving unexplained blanks.
        rows.append(("업종 분류", "금융업 filer (KSIC 대분류 64–66)"))
        reason_groups: dict[str, list[str]] = {}
        for metric, reason in sector_rules.not_applicable_metrics(sector).items():
            reason_groups.setdefault(reason, []).append(metric)
        for n, (reason, metrics) in enumerate(reason_groups.items(), 1):
            key = f"N/A 사유 {n}"
            rows.append((key, f"{', '.join(metrics)}: {reason}"))
            wrap_keys.add(key)
        rows.append(("※ 부채비율", "금융업은 구조적으로 600~800%대가 정상 수준이므로 "
                                   "제조업 기준으로 해석하지 마세요"))
        wrap_keys.add("※ 부채비율")
    stmt_desc = "DART 공시 원본 계정 (미가공, 매핑 없음)" if raw_statements else "전체 계정"
    rows += [
        ("",              ""),
        ("시트 구성",        ""),
        ("  Income Statement",   f"손익계산서: {stmt_desc}"),
        ("  Balance Sheet",      f"재무상태표: {stmt_desc}"),
        ("  Cash Flow",          f"현금흐름표: {stmt_desc}"),
        # Deliberately no hardcoded metric count (it drifts — ADR 0021 added
        # ten) and no "수식 포함" claim: ADR 0025 writes literal computed
        # values, not live Excel formulas.
        ("  Financial Metrics",  "재무지표 (계산된 값, 카테고리별 정리)"),
    ]
    if sap_omitted:
        rows.append(("  SAP Value Proposition",
                     "미제공 — 금융업 filer는 제조업 기준 진단이라 오해 소지"))
        wrap_keys.add("  SAP Value Proposition")

    for i, (k, v) in enumerate(rows, 4):
        is_blank   = (k == "")
        is_section = k == "시트 구성"
        is_header  = k.startswith("  ") or is_section

        # 행 높이: 빈 구분행 → 6, 섹션 헤더 → 20, 일반 → 17
        wrap = k in wrap_keys
        h = 6 if is_blank else 20 if is_section else \
            max(17, 16 * -(-len(str(v)) // 26)) if wrap else 17
        _row_height(ws, i, h)

        _s(ws, i, 1, k, font=F_BOLD if is_header else F_LABEL,
           border=B_ROW, align=AL)
        _s(ws, i, 2, v, font=F_LABEL, border=B_ROW,
           align=Alignment(horizontal="left", vertical="top", wrap_text=True) if wrap else AL)
        for c in range(3, 5):
            _s(ws, i, c, border=B_ROW)

    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 52
    _apply_print_defaults(ws, last_row=3 + len(rows), last_col=4)


def _write_canonical_statement(ws, layout, period_data, period_labels, title,
                                company, extracted_at, fcf_by_year_by_label=None):
    """period_data: {period_label: {key: raw_krw_value}}. period_labels already
    opaque, pre-formatted strings — this function does not know or care whether
    a label is annual (FY2020) or quarterly (FY2024Q1). See ADR 0018.

    ADR 0018: "The generic table-writer takes column headers as pre-formatted,
    opaque display strings — it does not know or care whether a given period
    is annual or quarterly. Period-label formatting (FY2020 vs. FY2024Q1)
    happens upstream, in whichever layer builds the DataFrame passed to the
    writer."
    """
    row_defs = []
    values: dict[str, dict] = {label: {} for label in period_labels}

    for (key, label, row_type) in layout:
        row_defs.append((key, label, row_type, "eps" if key in PER_SHARE_KEYS else "krw"))
        if not key or row_type in ("section", "blank"):
            continue
        for period_label in period_labels:
            if key == "__fcf__":
                raw = (fcf_by_year_by_label or {}).get(period_label)
                values[period_label][key] = raw
                continue
            period_vals = period_data.get(period_label, {})
            if key == "gross_profit":
                raw = period_vals.get("gross_profit")
                if raw is None:
                    rev = period_vals.get("revenue")
                    cogs = period_vals.get("cogs")
                    if cogs is not None:
                        cogs = abs(cogs)
                    raw = (rev - cogs) if (rev is not None and cogs is not None) else None
                    if raw is not None:
                        values[period_label][key] = raw / UNIT_DIVISOR
                    continue
                else:
                    values[period_label][key] = raw / UNIT_DIVISOR
                    continue
            else:
                raw = period_vals.get(key)
                if raw is not None and key in _EXPENSE_MAGNITUDE_KEYS:
                    raw = abs(raw)
            if raw is not None:
                values[period_label][key] = raw if key in PER_SHARE_KEYS else raw / UNIT_DIVISOR

    write_period_sheet(ws, title, company, period_labels, row_defs, values, extracted_at)


# ─────────────────────────────────────────────────────────────────
# Financial Metrics — industry-standard categorization (equity research /
# credit analysis convention: Scale → Profitability → Growth → Working
# Capital/Efficiency → Leverage & Liquidity → Cash Flow → Valuation).
# Every metric calc_metrics() can produce must appear in exactly one
# category here; any future metric added there without a matching entry
# still renders (see "기타" fallback in build_excel) rather than vanishing.
# ─────────────────────────────────────────────────────────────────

METRIC_CATEGORIES: list[tuple[str, list[str]]] = [
    ("손익 규모 (Scale)", [
        "매출", "매출원가", "판관비", "영업이익", "EBITDA", "당기순이익",
    ]),
    ("수익성 (Profitability)", [
        "매출총이익률(%)", "원가비율(%)", "판관비율(%)", "영업이익률(%)",
        "EBITDA마진(%)", "순이익률(%)", "ROE(%)", "ROA(%)",
    ]),
    ("성장성 (Growth)", [
        "매출성장률(%)",
    ]),
    ("운전자본 및 효율성 (Working Capital & Efficiency)", [
        "매출채권", "매입채무", "재고자산", "유형자산",
        "DSO(일)", "DPO(일)", "DIO(일)", "CCC(일)", "유형자산활용율(%)",
    ]),
    ("재무안정성 (Leverage & Liquidity)", [
        "자산총계", "순차입금", "부채비율(%)", "유동비율(%)", "이자보상배율(x)",
    ]),
    ("현금흐름 및 투자 (Cash Flow & Investment)", [
        "FCF", "FCF비율(%)", "CapEx집약도(%)", "R&D집약도(%)",
    ]),
]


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
    quarterly_data: Optional[dict[tuple[int, int], dict]] = None,
    quarterly_periods: Optional[list[tuple[int, int]]] = None,
    price_lookup_identifier: Optional[str] = None,
    requested_years: Optional[list[int]] = None,  # full originally-requested
                                                    # range, for the Cover
                                                    # "missing years" warning
    sector: Optional[str] = None,  # modules.sector classification (ADR 0029);
                                    # None = unclassified, old behavior
    failed_years: Optional[list[int]] = None,   # DART lookups that errored (not
                                                 # undisclosed) — ADR 0029 §7
    fs_basis_by_year: Optional[dict[int, str]] = None,  # {year: "CFS"|"OFS"}
) -> str:
    if log is None:
        log = print

    wb = Workbook()
    wb.remove(wb.active)
    extracted_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    safe = company[:20].replace("/", "-").replace("\\", "-")

    # ── ADR 0018: period-label formatting happens here, upstream of the
    # generic table-writer, so write_period_sheet / _write_canonical_statement
    # never need to know whether a period is annual or quarterly. ──
    is_quarterly = quarterly_data is not None and quarterly_periods is not None

    if is_quarterly:
        from modules.dart_client import format_quarter_label
        period_labels = [format_quarter_label(y, q) for (y, q) in quarterly_periods]
        period_data = {
            format_quarter_label(y, q): quarterly_data.get((y, q), {})
            for (y, q) in quarterly_periods
        }
    else:
        period_labels = [f"FY{yr}" for yr in valid_years]
        period_data = {f"FY{yr}": year_data.get(yr, {}) for yr in valid_years}

    # FCF 계산 (label-keyed)
    fcf_by_year_by_label: dict[str, Optional[float]] = {}
    for period_label in period_labels:
        d = period_data.get(period_label, {})
        ocf = d.get("operating_cashflow")
        capex = d.get("capex")
        if ocf is not None:
            capex_abs = abs(capex) if capex else 0
            fcf_by_year_by_label[period_label] = (ocf - capex_abs) / UNIT_DIVISOR
        else:
            fcf_by_year_by_label[period_label] = None

    # ── Cover ──
    log("  Excel: Cover 시트...")
    ws_cover = wb.create_sheet("Cover")
    ws_cover.sheet_properties.tabColor = C_NAVY
    # _write_cover still expects a list[int] of years for its "분석 기간" range
    # display; for quarterly mode, derive the covered years from
    # quarterly_periods rather than crashing on an empty valid_years=[].
    cover_years = sorted({y for (y, _q) in quarterly_periods}) if is_quarterly else valid_years
    # Annual mode only: a requested year with no disclosed statements is a
    # real DART/EDGAR data gap (e.g. company not yet listed), not a bug —
    # surface it on Cover instead of leaving silent blank rows downstream.
    missing_years = (sorted(set(requested_years) - set(valid_years) - set(failed_years or []))
                      if requested_years and not is_quarterly else None)
    # DART annual mode: write IS/BS/CF as raw, unmapped account dumps instead
    # of the canonical layout, so no account is ever dropped for not matching
    # a fixed row — the case that matters for industries (e.g. securities
    # firms) whose accounts don't fit the canonical layout, and for years
    # whose disclosure format changed (e.g. no single aggregate revenue
    # line). extract_dart_quarterly doesn't produce raw_by_year, and EDGAR
    # has no equivalent raw-account structure, so both keep the canonical
    # layout — it's the only data available for them.
    use_raw_statements = bool(raw_by_year_dart) and not is_quarterly
    # ADR 0029: the SAP sheet's pain-point engine and fixed roadmap text are
    # industrial (inventory, procurement, CCC, FCF); for a Financial-sector
    # filer it would put false claims in front of a customer, so it isn't built.
    sap_omitted = include_sap_analysis and sector == sector_rules.FINANCIAL

    _write_cover(ws_cover, company, region, currency_original,
                 krw_rate, cover_years, extracted_at,
                 missing_years=missing_years,
                 raw_statements=use_raw_statements,
                 sector=sector, sap_omitted=sap_omitted,
                 failed_years=failed_years, fs_basis_by_year=fs_basis_by_year)

    log("  Excel: 손익계산서...")
    ws_is = wb.create_sheet("Income Statement")
    ws_is.sheet_properties.tabColor = C_NAVY_MID
    if use_raw_statements:
        _write_raw_statement_sheet(ws_is, "IS", "손익계산서 (Income Statement)",
                                    company, raw_by_year_dart, extracted_at)
    else:
        _write_canonical_statement(
            ws_is, IS_LAYOUT, period_data, period_labels,
            "손익계산서 (Income Statement)", company, extracted_at)

    log("  Excel: 재무상태표...")
    ws_bs = wb.create_sheet("Balance Sheet")
    ws_bs.sheet_properties.tabColor = C_NAVY_MID
    if use_raw_statements:
        _write_raw_statement_sheet(ws_bs, "BS", "재무상태표 (Balance Sheet)",
                                    company, raw_by_year_dart, extracted_at)
    else:
        _write_canonical_statement(
            ws_bs, BS_LAYOUT, period_data, period_labels,
            "재무상태표 (Balance Sheet)", company, extracted_at)

    log("  Excel: 현금흐름표...")
    ws_cf = wb.create_sheet("Cash Flow")
    ws_cf.sheet_properties.tabColor = C_NAVY_MID
    if use_raw_statements:
        _write_raw_statement_sheet(ws_cf, "CF", "현금흐름표 (Cash Flow)",
                                    company, raw_by_year_dart, extracted_at)
    else:
        _write_canonical_statement(
            ws_cf, CF_LAYOUT, period_data, period_labels,
            "현금흐름표 (Cash Flow)", company, extracted_at,
            fcf_by_year_by_label=fcf_by_year_by_label)

    # ── Financial Metrics ──
    log("  Excel: Financial Metrics...")
    ws_m = wb.create_sheet("Financial Metrics")
    ws_m.sheet_properties.tabColor = C_NAVY_LIGHT
    # calc_metrics() only recognizes an int/float-typed index (per-year rows);
    # its quarterly-awareness is a later plan's job (see brief). For annual
    # mode we therefore still build metrics_raw from year_data/valid_years
    # (unchanged from before) so existing metrics output is untouched; for
    # quarterly mode we build it from period_data so at least construction
    # doesn't crash, even though calc_metrics won't recognize string labels
    # as periods yet and will yield an empty Financial Metrics sheet.
    if is_quarterly:
        metrics_raw = pd.DataFrame(period_data).T
        metrics_index_keys = period_labels
    else:
        metrics_raw = pd.DataFrame(year_data).T
        metrics_index_keys = valid_years
    metrics_raw.index.name = "year"
    metrics_df = calc_metrics(metrics_raw)  # index=지표(한글), columns=year(int) for annual
    # ADR 0029: metrics that are meaningless (or computable but misleading) for
    # this filer's industry are blanked here, at the data layer, so every
    # consumer below (sheet rows, EV/EBITDA snapshot) sees None rather than a
    # plausible-looking wrong number.
    na_reasons = sector_rules.not_applicable_metrics(sector)
    for _m in na_reasons:
        if _m in metrics_df.index:
            metrics_df.loc[_m] = float("nan")

    def _metric_fmt(metric_name: str) -> str:
        if "(%)" in metric_name:
            return "pct"
        if "(일)" in metric_name:
            return "day"
        if "(x)" in metric_name:
            return "ratio"
        return "krw"

    def _add_metric_row(metrics_row_defs, metrics_values, metric_name):
        fmt = _metric_fmt(metric_name)
        metrics_row_defs.append((metric_name, metric_name, "data", fmt))
        for key, period_label in zip(metrics_index_keys, period_labels):
            val = metrics_df.loc[metric_name].get(key)
            if val is not None and not pd.isna(val):
                val = float(val)
                if fmt == "krw":
                    val = val / UNIT_DIVISOR
                metrics_values[period_label][metric_name] = val

    metrics_values: dict[str, dict] = {label: {} for label in period_labels}
    metrics_row_defs = []
    available = set(metrics_df.index)
    categorized: set[str] = set()
    first_section = True
    for category_label, metric_names in METRIC_CATEGORIES:
        present = [m for m in metric_names if m in available]
        if not present:
            continue
        if not first_section:
            metrics_row_defs.append((None, "", "blank", "krw"))
        first_section = False
        metrics_row_defs.append((None, category_label, "section", "krw"))
        for metric_name in present:
            categorized.add(metric_name)
            _add_metric_row(metrics_row_defs, metrics_values, metric_name)

    # Defensive fallback: a metric calc_metrics() produces but that isn't
    # listed in METRIC_CATEGORIES still renders here rather than silently
    # vanishing from the sheet.
    leftover = [m for m in metrics_df.index if m not in categorized]
    if leftover:
        if not first_section:
            metrics_row_defs.append((None, "", "blank", "krw"))
        metrics_row_defs.append((None, "기타 (Other)", "section", "krw"))
        for metric_name in leftover:
            _add_metric_row(metrics_row_defs, metrics_values, metric_name)

    snapshot_label = None
    snapshot_values = None
    # EV/EBITDA needs net debt and EBITDA; when either is N/A for this sector
    # the multiple can't exist, so skip the network price lookup too.
    ev_ebitda_applicable = "순차입금" not in na_reasons and "EBITDA" not in na_reasons
    if price_lookup_identifier is not None and ev_ebitda_applicable:
        market_cap_data = price_lookup.get_market_cap(region, price_lookup_identifier)
        if market_cap_data is not None:
            # Use the same period key type metrics_raw/metrics_df are actually
            # indexed by (int year for annual, or the period_data key for
            # quarterly) — metrics_index_keys already tracks this per-mode
            # (see its construction above), so its last element is the
            # latest period's index key.
            latest_index_key = metrics_index_keys[-1] if metrics_index_keys else None
            ttm_ebitda = calc_ttm_ebitda(metrics_raw, latest_index_key)
            # price_lookup.get_market_cap never converts currency — it returns
            # the quote in the listing's own currency (USD for an EDGAR ticker,
            # KRW for a DART stock code). net_debt/ttm_ebitda, by contrast, come
            # from year_data, which callers have already converted to KRW. So
            # market_cap must be converted here with the same krw_rate; without
            # it, `ev` added USD to KRW and could flip sign outright for large
            # US companies, rendering a plausible-looking but wrong multiple.
            # krw_rate is 1.0 for KRW-native data, so this is a no-op for DART.
            market_cap = market_cap_data["price"] * market_cap_data["shares_outstanding"]
            market_cap_krw = market_cap * krw_rate
            net_debt_row = metrics_df.loc["순차입금"] if "순차입금" in metrics_df.index else None
            net_debt = float(net_debt_row.get(latest_index_key)) \
                if net_debt_row is not None and net_debt_row.get(latest_index_key) is not None \
                and not pd.isna(net_debt_row.get(latest_index_key)) else None
            if ttm_ebitda and net_debt is not None:
                # all three terms (market_cap_krw, net_debt, ttm_ebitda) are now
                # raw KRW — the ratio is scale-invariant, so no further unit
                # normalization (e.g. UNIT_DIVISOR) is needed
                ev = market_cap_krw + net_debt
                ev_ebitda = ev / ttm_ebitda if ttm_ebitda else None
                # Gate label and values on the exact same condition (ADR 0024): a
                # genuine ev_ebitda == 0.0 must still render the snapshot column
                # (truthy `if ev_ebitda` would wrongly treat 0.0 as "missing" and
                # produce a label with no values — an all-"–" trailing column,
                # which ADR 0024 requires be omitted entirely, not left blank).
                if ev_ebitda is not None:
                    snapshot_label = f"시가총액 산정일: {extracted_at[:10]}"
                    snapshot_values = {"ev_ebitda_snapshot": round(ev_ebitda, 2)}

    if snapshot_values:
        metrics_row_defs.append((None, "", "blank", "krw"))
        metrics_row_defs.append((None, "밸류에이션 (Valuation)", "section", "krw"))
        metrics_row_defs.append(("ev_ebitda_snapshot", "EV/EBITDA", "data", "ratio"))

    write_period_sheet(ws_m, "Financial Metrics", company, period_labels,
                        metrics_row_defs, metrics_values, extracted_at,
                        snapshot_label=snapshot_label, snapshot_values=snapshot_values,
                        na_keys=frozenset(na_reasons))

    # ── SAP Value Proposition (선택) ──
    # _generate_sap_analysis is annual-only: it indexes year_data by valid_years
    # and reads mx[valid_years[-1]], so an empty valid_years (quarterly mode,
    # which passes year_data={} / valid_years=[]) would raise IndexError. Skip
    # the sheet loudly rather than crashing the whole run after the API calls
    # have already been spent.
    if sap_omitted:
        log("  ⚠ SAP Value Proposition 시트 생략 — 금융업 filer는 제조업 기준 진단이라 "
            "잘못된 주장이 나갈 수 있습니다 (ADR 0029)")
    elif include_sap_analysis and valid_years:
        log("  Excel: SAP Value Proposition 분석 중...")
        sap_data = _generate_sap_analysis(year_data, valid_years, company)
        ws_sap = wb.create_sheet("SAP Value Proposition")
        _write_sap_sheet(ws_sap, sap_data, extracted_at)
        log("  Excel: SAP Value Proposition 시트 완료")
    elif include_sap_analysis:
        log("  ⚠ SAP Value Proposition 시트 생략 — 연간 데이터가 없습니다 "
            "(분기 조회 모드에서는 지원되지 않음)")

    log(f"  Excel: 저장 중 → {output_path}")
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    wb.save(output_path)
    log(f"  ✅ 완료: {output_path}")
    return output_path
