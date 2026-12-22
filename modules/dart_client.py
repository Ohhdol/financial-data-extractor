"""
DART OpenAPI client — 국내기업 재무제표 전체 계정 추출
"""
from __future__ import annotations

import io
import random
import time
import zipfile
import xml.etree.ElementTree as ET
from typing import Callable, Optional

import pandas as pd
import requests

BASE = "https://opendart.fss.or.kr/api"
FS_DIV_ORDER = ["CFS", "OFS"]
REPRT_CODE = "11011"  # 사업보고서

QUARTER_REPRT_CODE = {1: "11013", 2: "11012", 3: "11014", 4: "11011"}

STATEMENT_TYPE_FOR_KEY: dict[str, str] = {
    "revenue": "IS", "cogs": "IS", "gross_profit": "IS", "sga": "IS",
    "operating_income": "IS", "net_income": "IS", "interest_income": "IS",
    "pretax_income": "IS", "rd_expense": "IS", "interest_expense": "IS",
    "income_tax": "IS", "eps_basic": "IS", "eps_diluted": "IS",
    "accounts_receivable": "BS", "accounts_payable": "BS", "inventory": "BS",
    "ppe": "BS", "total_assets": "BS", "total_liabilities": "BS",
    "total_equity_and_liabilities": "BS", "stockholders_equity": "BS",
    "current_assets": "BS", "current_liabilities": "BS",
    "short_term_investments": "BS", "accrued_liabilities": "BS",
    "long_term_debt": "BS", "short_term_debt": "BS", "cash": "BS",
    "retained_earnings": "BS", "goodwill": "BS", "intangible_assets": "BS",
    "operating_cashflow": "CF", "investing_cashflow": "CF",
    "financing_cashflow": "CF", "ending_cash": "CF", "beginning_cash": "CF",
    "fx_effect": "CF", "net_change_in_cash": "CF", "capex": "CF",
    "dda": "CF", "sbc": "CF", "dividends_paid": "CF",
}


def needs_quarterly_subtraction(key: str) -> bool:
    """Flow accounts (IS/CF) need cumulative-to-standalone subtraction (ADR 0004);
    snapshot accounts (BS) never do."""
    return STATEMENT_TYPE_FOR_KEY.get(key, "IS") != "BS"


def generate_quarter_range(start_year: int, start_q: int,
                            end_year: int, end_q: int) -> list[tuple[int, int]]:
    periods = []
    y, q = start_year, start_q
    while (y, q) <= (end_year, end_q):
        periods.append((y, q))
        q += 1
        if q > 4:
            q = 1
            y += 1
    return periods


def cumulative_reprt_code(quarter: int) -> str:
    return QUARTER_REPRT_CODE[quarter]


def prior_cumulative_quarter(year: int, quarter: int) -> Optional[tuple[int, int]]:
    if quarter == 1:
        return None
    return (year, quarter - 1)


def standalone_value(current: Optional[float], prior: Optional[float],
                      needs_subtraction: bool) -> Optional[float]:
    if not needs_subtraction:
        return current
    if current is None or prior is None:
        return None
    return current - prior


def format_quarter_label(year: int, quarter: int) -> str:
    return f"FY{year}Q{quarter}"


# 표준 지표 계산용 계정명 매핑
# ── Additions below marked "financial-sector 2026-09-09" came from
# discover_accounts.py (ADR 0015) run against 13 non-standard-chart-of-
# accounts filers (securities firms, bank holding cos, insurers, REITs) —
# see proposed_account_map_changes_financial_sector.md for the full 184-item
# proposal set this was reviewed out of. ADR 0029 phase-B review candidates:
# every addition below EXCEPT the aliases-only `sga` list (already pruned) is
# an analog/component fallback that only feeds Financial Metrics rows that are
# N/A for Financial-sector filers — safe there, hazardous as standalone values
# (e.g. an unclassified filer whose industry lookup failed still gets them).
# Manually reviewed (no golden dataset
# to auto-verify against yet — it's empty, see ADR 0028's Context): every
# addition here is appended AFTER existing candidates in its list, so it only
# ever fires as a fallback when no higher-priority candidate matched — it
# can't override an already-correct match. Four proposals were rejected
# rather than accepted: 사용권자산→ppe (LLM's own "low confidence" — the
# canonical BS_LAYOUT already has a dedicated ROU-asset row this would
# wrongly fold into PP&E instead), 사채의 감소→long_term_debt (inconsistent
# with a separate financing_cashflow proposal for the same normalized label —
# almost certainly a CF-statement line, not a BS balance), and 배당수익 /
# 배당수익에 대한 조정→interest_income (dividend income is not interest
# income; no honest fallback justification, unlike the insurance/CF ones
# below which all have a defensible cost-of-service or CF-bucket analogy).
DART_ACCOUNT_MAP = {
    "revenue": [
        "매출액", "영업수익", "수익(매출액)", "매출", "순매출액",
        "영업수익(매출액)", "매출(영업수익)", "수익",
        # financial-sector 2026-09-09 — insurance/financial-services revenue analogs
        "기타의영업수익", "보험수익", "보험영업수익", "보험료수익_IFRS4",
        "재보험수익_IFRS4", "출재보험서비스수익", "투자서비스수익", "리스수익",
        "임대료수익", "재보험영업수익", "보험계약수익", "재보험계약수익",
    ],
    "cogs": [
        "매출원가", "영업비용", "매출원가(영업비용)", "판매된 상품의 원가",
        # financial-sector 2026-09-09 — insurance cost-of-service analogs
        "지급보험금_IFRS4", "일반보험서비스비용", "재보험영업비용",
        "보험계약비용", "재보험계약비용",
    ],
    "gross_profit": [
        "매출총이익", "매출총손익", "매출이익",
    ],
    # ADR 0029 §6: aliases only. The 2026-09-09 financial-sector additions of
    # component/analog lines (인건비, 종업원급여비용, 대손상각비, 기타의영업비용,
    # 재산관리비, 기타사업비용, 사업비_IFRS4, 기타보험사업비용, 기타일반관리비,
    # 리스비용) were removed: a component isn't SG&A, and because they sat
    # ahead of "판매와관리비" in this list, a filer with both rows had 인건비
    # reported as 판관비. Absent a true alias the row is now missing ("–").
    "sga": [
        "판매비와관리비", "판매비및관리비", "판관비", "판매비와 관리비",
        # financial-sector 2026-09-09 — true aliases only
        "판매관리비", "판매와관리비", "일반관리비", "판매 및 일반관리비",
    ],
    # 판관비를 판매비 + 관리비로 별도 공시하는 기업(예: LG이노텍) 대응
    "_sga_selling": ["판매비"],
    "_sga_admin":   ["관리비"],
    "operating_income": [
        "영업이익", "영업이익(손실)", "영업손익",
    ],
    "net_income": [
        "당기순이익", "당기순이익(손실)", "연결당기순이익",
        "지배기업 소유주 귀속 당기순이익", "반기순이익", "분기순이익",
        "계속영업당기순이익", "계속영업 당기순이익",
        # financial-sector 2026-09-09 — parent-only/continuing-ops fallbacks,
        # same pattern as the existing "지배기업 소유주 귀속 당기순이익" entry
        "지배기업주주지분순이익", "지배기업의 소유주에게 귀속되는 당기순이익(손실)",
        "지배주주지분순이익", "계속영업이익(손실)",
    ],
    "interest_income": [
        "이자수익", "금융수익",
        # financial-sector 2026-09-09
        "당기손익-공정가치측정금융자산 관련 이자수익",
        "상각후원가측정 및 기타포괄손익-공정가치측정금융자산 관련 이자수익",
        "이자수취", "상각후원가측정금융자산관련이자수익",
        "당기손익-공정가치측정금융자산관련이자수익",
        "기타포괄손익-공정가치측정금융자산관련이자수익", "순이자손익",
        "유효이자율적용이자수익", "이자수취액", "보험금융이자수익",
        "당기손익-공정가치측정 금융상품 이자수익",
        "기타포괄손익-공정가치측정 및 상각후원가측정 금융상품 이자수익",
        "이자의 수취", "순이자이익", "보험 및 재보험계약 이자수익",
        "기타포괄손익-공정가치측정 및 상각후원가 측정 금융상품 이자수익",
        "당기손익-공정가치측정금융자산 이자수익", "유효이자율법 적용 이자수익",
        "상각후원가측정 금융자산이자", "당기손익-공정가치로 측정 금융자산 이자",
    ],
    "pretax_income": [
        "법인세비용차감전순이익", "법인세비용차감전이익",
        "법인세차감전순이익", "세전이익", "법인세비용차감전계속영업이익",
    ],
    "accounts_receivable": [
        "매출채권", "매출채권 및 기타채권", "매출채권및기타채권", "단기매출채권",
        "매출채권및기타유동채권",
        # financial-sector 2026-09-09
        "미수금의 감소(증가)", "기타채권",
    ],
    "accounts_payable": [
        "매입채무", "매입채무 및 기타채무", "매입채무및기타채무", "단기매입채무",
        "매입채무및기타유동채무",
        # financial-sector 2026-09-09
        "기타지급채무", "미지급금의 증가(감소)", "단기기타채무",
    ],
    "inventory": ["재고자산"],
    "ppe": ["유형자산", "유형자산(순액)"],
    "total_assets": ["자산총계", "자산 총계"],
    "total_liabilities": ["부채총계", "부채 총계"],
    "total_equity_and_liabilities": [
        "자본과부채총계", "부채와자본총계", "부채와 자본총계",
        "자본및부채총계", "부채및자본총계",
    ],
    "stockholders_equity": [
        "자본총계", "자본 총계", "지배기업 소유주 귀속 자본 합계",
        "지배기업의 소유주지분", "지배기업의 소유주에게 귀속되는 자본",
        "지배기업소유주지분",
        # financial-sector 2026-09-09 — parent-only fallbacks, same pattern
        # as the existing "지배기업의 소유주지분" entry above
        "지배기업주주지분", "지배주주지분",
    ],
    "current_assets": ["유동자산"],
    "current_liabilities": [
        "유동부채",
        "기타 유동부채",  # financial-sector 2026-09-09
    ],
    "short_term_investments": [
        "단기금융상품", "단기금융자산", "단기투자자산",
        "당기손익-공정가치측정금융자산 증가",  # financial-sector 2026-09-09
    ],
    "accrued_liabilities": ["미지급비용", "미지급 비용"],
    "long_term_debt": [
        "장기차입금", "장기부채", "비유동차입금", "장기금융부채",
        "비유동성 차입금", "장기성차입금", "사채및장기차입금",
        # financial-sector 2026-09-09
        "발행사채", "사채", "리스부채",
    ],
    "short_term_debt": [
        "단기차입금", "단기금융부채", "유동성장기부채",
        "유동성장기차입금", "단기사채",
        "유동성사채",  # financial-sector 2026-09-09
    ],
    # ending/beginning cash must appear BEFORE 'cash' so that '기말의현금및현금성자산'
    # matches ending_cash (via substring '기말의현금') rather than cash (via '현금및현금성자산')
    "ending_cash": [
        "기말의현금및현금성자산", "기말현금및현금성자산",
        "기말의 현금및현금성자산", "기말현금 및 현금성자산",
        "기말의현금", "기말의 현금",
        "기말재무상태표상현금", "기말 재무상태표상 현금",
        "현금및현금성자산기말잔액", "기말의현금및현금성자산잔액",
    ],
    "beginning_cash": [
        "기초의현금및현금성자산", "기초의 현금및현금성자산",
        "기초현금및현금성자산", "기초의현금",
        "기초재무상태표상현금", "기초 재무상태표상 현금",
    ],
    "cash": [
        "현금및현금성자산", "현금 및 현금성자산", "현금및단기금융상품",
        # financial-sector 2026-09-09 — bank/securities-firm cash equivalents
        "현금및예치금", "현금 및 상각후원가측정예치금", "현금 및 예치금",
    ],
    "operating_cashflow": [
        "영업활동현금흐름", "영업활동으로인한현금흐름",
        "영업활동으로부터의현금흐름", "영업활동현금",
        "영업에서창출된현금흐름", "영업으로인한현금흐름",
        # financial-sector 2026-09-09
        "선급금의 증감", "영업활동으로 인한 자산부채의 증감", "손익조정사항",
        "자산ㆍ부채의 변동", "영업활동순현금흐름", "자산부채증감",
    ],
    "investing_cashflow": [
        "투자활동현금흐름", "투자활동으로인한현금흐름",
        "투자활동현금", "투자활동으로부터의현금흐름",
        # financial-sector 2026-09-09
        "보증금의 증감", "상각후원가측정금융자산의 처분",
        "기타포괄손익-공정가치측정금융자산의 처분", "상각후원가측정금융자산의 취득",
        "기타포괄손익-공정가치측정금융자산의 취득",
        "종속기업 처분으로 인한 순현금흐름", "종속기업 취득으로 인한 순현금흐름",
        "관계기업투자의 처분", "관계기업투자의 취득", "배당금수취",
        "보증금의 감소", "보증금의 증가",
        "기타포괄손익-공정가치측정금융자산의처분",
        "기타포괄손익-공정가치측정금융자산의취득",
        "연결범위 변동으로 인한 순현금 유입", "배당금수취액", "매각예정자산의 처분",
        "관계기업투자자산의 처분", "관계기업투자자산의 취득",
        "사업결합에 따른 순현금흐름", "투자활동 순현금흐름", "투자활동순현금흐름",
        "당기손익-공정가치측정금융자산의 처분",
        "상각후원가측정금융자산의처분 - 투자활동",
        "상각후원가측정금융자산의취득 - 투자활동",
        "매도가능금융자산의 처분", "매도가능금융자산의 취득",
        "만기보유금융자산의 취득", "만기보유금융자산의 상환",
        "위험회피목적파생상품의 정산",
        "매각예정으로 분류된 비유동자산 또는 처분자산집단 및 중단영업의 처분",
        "배당금 수입", "상각후원가측정금융자산의처분", "관계기업투자주식의 처분",
        "관계기업투자자산등의 처분", "관계기업투자자산등의 취득",
        "장기금융상품의 취득",
    ],
    "financing_cashflow": [
        "재무활동현금흐름", "재무활동으로인한현금흐름",
        "재무활동현금", "재무활동으로부터의현금흐름",
        # financial-sector 2026-09-09
        "차입부채의 증감", "비지배주주지분(부채)의 증감", "리스부채의 지급",
        "비지배주주지분(자본)의 증감", "사채의 발행", "유상증자", "사채의 상환",
        "차입부채의 순증감", "리스부채의감소", "사채의증가", "사채의감소",
        "신종자본증권의 발행", "리스부채의 원금상환", "사채의 증가",
        "자기주식 취득", "비지배지분의 증감", "재무활동 순현금흐름",
        "리스부채의 상환", "신종자본증권의 상환", "주식발행비의 지급",
        "재무활동순현금흐름", "임대보증금의 증감", "차입금의 차입",
        "담보·무담보부사채, 어음의 발행", "차입금의 상환", "리스부채 상환",
        "환매조건부채권매도의 감소", "환매조건부채권매도의 증가",
        "리스부채의 리스료지급", "차입부채의 차입", "자기주식의 처분",
        "차입부채의 상환", "사채발행비 지급", "주식발행분담금 환급",
    ],
    "fx_effect": [
        "현금및현금성자산의환율변동효과", "현금및현금성자산의 환율변동효과",
        "환율변동효과", "환율변동으로인한현금변동",
        "외화환산으로인한현금및현금성자산변동",
        # 삼성전자 등 일부 기업은 "현금및현금성자산" 대신 "현금"으로만 표기
        "외화환산으로인한현금의변동", "외화환산으로 인한 현금의 변동",
        # financial-sector 2026-09-09
        "외화표시 현금및현금성자산의 환율변동효과", "외화환산손익",
        "외화표시 현금및현금성자산에 대한 환율변동효과", "해외사업장환산외환차이",
        "외화표시현금및현금성자산의환율변동효과",
        "외화표시 현금 및 현금성자산에 대한 환율변동효과",
    ],
    "net_change_in_cash": [
        "현금및현금성자산의증가", "현금및현금성자산의감소",
        "현금및현금성자산의증가(감소)", "현금의증감",
        "현금의 증감", "현금증감",
    ],
    "capex": [
        "유형자산의취득", "유형자산취득", "유형자산 취득",
        "유형자산의 취득", "유형자산 및 투자부동산 취득",
        "유형자산및무형자산의취득", "유형자산및무형자산취득",
        "유형자산취득으로인한현금유출", "유형자산의취득및처분",
        "설비자산의취득", "유형자산및투자부동산의취득",
        "건설중인자산의 증가",  # financial-sector 2026-09-09
    ],
    "dda": [
        "감가상각비", "유무형자산상각비", "감가상각및상각비",
        "유형자산상각비", "감가상각비및무형자산상각비",
        "신계약비상각비_IFRS4",  # financial-sector 2026-09-09
    ],
    "sbc": [
        "주식보상비용", "주식기준보상비용",
        "주식기준보상",  # financial-sector 2026-09-09
    ],
    "rd_expense": [
        "연구개발비", "경상연구개발비", "연구비",
    ],
    "interest_expense": [
        "이자비용", "금융비용",
        # financial-sector 2026-09-09
        "이자지급", "이자지급액", "보험금융이자비용", "이자지급(영업)",
        "이자의 지급", "금융상품 이자비용", "보험 및 재보험계약 이자비용",
    ],
    "income_tax": [
        "법인세비용", "법인세비용(이익)", "법인세",
    ],
    "retained_earnings": [
        "이익잉여금", "이익잉여금(결손금)",
    ],
    "goodwill": ["영업권"],
    "intangible_assets": ["무형자산"],
    "dividends_paid": [
        "배당금의지급", "배당금 지급", "배당금지급",
        # financial-sector 2026-09-09
        "신종자본증권의 배당", "보통주 배당 지급", "신종자본증권 배당",
        "종속기업의 비지배지분 배당금지급", "신종자본증권 분배금",
    ],
    "eps_basic": [
        "기본주당이익", "기본주당순이익", "주당기본이익",
        "계속영업기본주당이익", "계속영업 기본주당이익",
        # financial-sector 2026-09-09
        "기본우선주당순이익", "기본보통주당순이익", "기본 및 희석 주당이익",
        "보통주기본주당이익(손실)", "기본 및 희석 주당이익(손실)",
    ],
    "eps_diluted": [
        "희석주당이익", "희석주당순이익", "주당희석이익",
        "계속영업희석주당이익", "계속영업 희석주당이익",
        # financial-sector 2026-09-09
        "희석보통주당순이익", "보통주희석주당이익(손실)",
    ],
}


# DART `status` classification (ADR 0029 §7). "000" is success and "013"
# (조회된 데이타가 없습니다) is a genuine no-data answer. Everything else is a
# failure and must never be reported as "no disclosed statements":
_AUTH_STATUSES = frozenset({"010", "011", "012", "901"})   # key/IP problems: abort
_TRANSIENT_STATUSES = frozenset({"020", "800", "900"})     # rate limit / maintenance: retry
NO_DATA_STATUS = "013"


class DartAuthError(Exception):
    """DART rejected the API key or caller (010/011/012/901). Retrying can't help
    and continuing would just emit an empty workbook. Carries only DART's own
    status and message — never the request URL, which embeds the API key."""

    def __init__(self, status: str, message: str):
        super().__init__(f"DART status {status}: {message}")
        self.status = status
        self.message = message


def _get(url: str, params: dict, retries: int = 3) -> dict:
    for attempt in range(retries):
        try:
            r = requests.get(url, params=params, timeout=30)
            r.raise_for_status()
            data = r.json()
        except Exception:
            if attempt == retries - 1:
                raise
            time.sleep(2 ** attempt)
            continue
        status = data.get("status")
        if status in _AUTH_STATUSES:
            raise DartAuthError(status, data.get("message", ""))
        if status in _TRANSIENT_STATUSES and attempt < retries - 1:
            time.sleep(2 ** attempt)
            continue
        return data


def fetch_corp_list(api_key: str, log: Callable[[str], None]) -> dict[str, str]:
    log("DART 기업 코드 목록 다운로드 중...")
    r = requests.get(f"{BASE}/corpCode.xml",
                     params={"crtfc_key": api_key}, timeout=60)
    r.raise_for_status()
    with zipfile.ZipFile(io.BytesIO(r.content)) as z:
        xml_data = z.read("CORPCODE.xml")
    root = ET.fromstring(xml_data)
    corp_map: dict[str, str] = {}
    for item in root.findall("list"):
        name = (item.findtext("corp_name") or "").strip()
        code = (item.findtext("corp_code") or "").strip()
        if name and code:
            corp_map[name] = code
    log(f"  → {len(corp_map):,}개 기업 로드 완료")
    return corp_map


def fetch_industry_code(api_key: str, corp_code: str) -> Optional[str]:
    """DART company.json 의 induty_code (KSIC). 어떤 실패든 None(미분류)으로 낮춰서
    반환하며 예외를 던지지 않는다 — 업종 조회 실패가 추출을 막아서는 안 된다 (ADR 0029)."""
    try:
        r = requests.get(f"{BASE}/company.json",
                         params={"crtfc_key": api_key, "corp_code": corp_code},
                         timeout=30)
        r.raise_for_status()
        data = r.json()
    except Exception:
        return None
    if data.get("status") != "000":
        return None
    return (data.get("induty_code") or "").strip() or None


def fetch_stock_codes(api_key: str, corp_codes: set[str],
                       log: Callable[[str], None]) -> dict[str, str]:
    """Resolves KRX stock_code for a specific set of corp_codes — separate from
    fetch_corp_list to avoid changing its existing dict[name, code] shape that
    main.py/search_company already depend on."""
    log("DART 상장종목코드 조회 중...")
    r = requests.get(f"{BASE}/corpCode.xml", params={"crtfc_key": api_key}, timeout=60)
    r.raise_for_status()
    with zipfile.ZipFile(io.BytesIO(r.content)) as z:
        xml_data = z.read("CORPCODE.xml")
    root = ET.fromstring(xml_data)
    result: dict[str, str] = {}
    for item in root.findall("list"):
        code = (item.findtext("corp_code") or "").strip()
        stock = (item.findtext("stock_code") or "").strip()
        if code in corp_codes and stock:
            result[code] = stock
    return result


def fetch_listed_corp_codes(api_key: str, log: Callable[[str], None]) -> list[tuple[str, str, str]]:
    """Returns (name, corp_code, stock_code) for every DART entity with a
    non-empty stock_code — i.e. actually listed on KOSPI/KOSDAQ, ~2,500 of
    DART's 90,000+ total registered entities (ADR 0015). Note: common/preferred
    share classes of the same company appear as separate entries here (e.g.
    삼성전자 / 삼성전자우) — a known, accepted minor inefficiency, not a
    correctness issue (ADR 0015)."""
    log("DART 상장기업 목록 조회 중...")
    r = requests.get(f"{BASE}/corpCode.xml", params={"crtfc_key": api_key}, timeout=60)
    r.raise_for_status()
    with zipfile.ZipFile(io.BytesIO(r.content)) as z:
        xml_data = z.read("CORPCODE.xml")
    root = ET.fromstring(xml_data)
    result = []
    for item in root.findall("list"):
        name = (item.findtext("corp_name") or "").strip()
        code = (item.findtext("corp_code") or "").strip()
        stock = (item.findtext("stock_code") or "").strip()
        if name and code and stock:
            result.append((name, code, stock))
    log(f"  → 상장기업 {len(result):,}개")
    return result


def sample_listed_companies(listed: list[tuple[str, str, str]], n: int = 50,
                             seed: Optional[int] = None) -> list[tuple[str, str, str]]:
    rng = random.Random(seed)
    if len(listed) <= n:
        return list(listed)
    return rng.sample(listed, n)


def search_company(corp_map: dict[str, str], keyword: str) -> list[tuple[str, str]]:
    kw = keyword.strip().casefold()
    exact = [(n, c) for n, c in corp_map.items() if n.casefold() == kw]
    if exact:
        return exact
    return [(n, c) for n, c in corp_map.items() if kw in n.casefold()][:20]


def _match(account_nm: str, candidates: list[str],
           exclude_prefixes: tuple = ()) -> bool:
    nm = account_nm.strip().replace(" ", "").replace(" ", "")
    if exclude_prefixes:
        for pfx in exclude_prefixes:
            if nm.startswith(pfx.replace(" ", "").replace(" ", "")):
                return False
    for c in candidates:
        c_norm = c.replace(" ", "")
        if c_norm == nm:
            return True
        if len(c_norm) >= 3 and c_norm in nm:
            return True
    return False


def _val(raw: str) -> Optional[float]:
    cleaned = str(raw or "").replace(",", "").replace(" ", "").strip()
    if not cleaned or cleaned in ("-", "—", ""):
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


# Some DART filers disclose these as negative in certain years/reports even
# though they are always cost/expense magnitudes — verified against real
# data: 한국투자증권's FY2025 report shows 판매비와관리비 as -1,374,251,321,182
# while the SAME company's FY2023/FY2024 reports show the SAME line item
# positive (956,018,108,030 / 1,179,828,562,406). Not a real sign change,
# just a presentation inconsistency — normalized to a magnitude at the
# extraction layer so every consumer of year_data (Financial Metrics'
# calc_metrics, and any canonical-layout display for EDGAR/quarterly) sees a
# consistent sign. income_tax is deliberately excluded: a negative income
# tax figure is a real, legitimate tax benefit (e.g. Samsung Electronics
# FY2022/2023), not a presentation inconsistency. This does NOT affect the
# raw IS/BS/CF sheets in excel_builder.py, which read raw_by_year directly
# and show DART's disclosed value exactly as filed, sign included.
EXPENSE_MAGNITUDE_KEYS = frozenset({
    "cogs", "sga", "rd_expense", "restructuring", "impairment",
    "other_op_expense", "interest_expense",
})


def extract_dart(
    api_key: str,
    corp_code: str,
    corp_name: str,
    start_year: int,
    end_year: int,
    log: Callable[[str], None],
) -> dict:
    """
    반환:
    {
        "year_data":   {year: {key: value}},
        "raw_by_year": {year: {"IS": rows, "BS": rows, "CF": rows}},
        "Metrics Raw": DataFrame,
    }
    """
    year_data: dict[int, dict[str, Optional[float]]] = {}
    raw_by_year: dict[int, dict[str, list]] = {}
    fs_used_by_year: dict[int, str] = {}
    failed_years: dict[int, str] = {}

    for year in range(start_year, end_year + 1):
        log(f"  [{corp_name}] {year}년 재무제표 조회 중...")
        rows_all: list[dict] = []
        fs_used = None
        failure_status: Optional[str] = None

        for fs_div in FS_DIV_ORDER:
            data = _get(f"{BASE}/fnlttSinglAcntAll.json", {
                "crtfc_key": api_key,
                "corp_code": corp_code,
                "bsns_year": str(year),
                "reprt_code": REPRT_CODE,
                "fs_div": fs_div,
            })
            status = data.get("status")
            if status == "000" and data.get("list"):
                rows_all = data["list"]
                fs_used = fs_div
                break
            if status not in ("000", NO_DATA_STATUS):
                # A failed CFS lookup must not fall through to OFS: that would
                # silently mix standalone figures into a consolidated series.
                failure_status = status
                break

        if not rows_all:
            if failure_status:
                failed_years[year] = failure_status
                log(f"    → {year}년 조회 실패 (DART status {failure_status}) — 미공시 아님")
            else:
                log(f"    → {year}년 데이터 없음")
            continue

        fs_used_by_year[year] = fs_used
        log(f"    → {year}년 {fs_used}, {len(rows_all)}개 항목")

        # statement별 행 분리 — BS/IS/CF 교차 오염 방지
        # 예: CF의 "유형자산처분" 항목이 BS "유형자산"보다 먼저 매칭되는 문제 차단
        is_rows = [r for r in rows_all if r.get("sj_div") in ("IS", "CIS")]
        bs_rows = [r for r in rows_all if r.get("sj_div") == "BS"]
        cf_rows = [r for r in rows_all if r.get("sj_div") == "CF"]

        STMT_FOR: dict[str, list] = {
            "revenue":             is_rows,
            "cogs":                is_rows,
            "gross_profit":        is_rows,
            "sga":                 is_rows,
            "_sga_selling":        is_rows,
            "_sga_admin":          is_rows,
            "operating_income":    is_rows,
            "net_income":          is_rows,
            "interest_income":     is_rows,
            "pretax_income":       is_rows,
            "rd_expense":          is_rows,
            "interest_expense":    is_rows,
            "income_tax":          is_rows,
            "eps_basic":           is_rows,
            "eps_diluted":         is_rows,
            "accounts_receivable": bs_rows,
            "accounts_payable":    bs_rows,
            "inventory":           bs_rows,
            "ppe":                 bs_rows,
            "total_assets":        bs_rows,
            "total_liabilities":   bs_rows,
            "total_equity_and_liabilities": bs_rows,
            "stockholders_equity": bs_rows,
            "current_assets":      bs_rows,
            "current_liabilities": bs_rows,
            "short_term_investments": bs_rows,
            "accrued_liabilities": bs_rows,
            "long_term_debt":      bs_rows,
            "short_term_debt":     bs_rows,
            "cash":                bs_rows,
            "retained_earnings":   bs_rows,
            "goodwill":            bs_rows,
            "intangible_assets":   bs_rows,
            "operating_cashflow":  cf_rows,
            "investing_cashflow":  cf_rows,
            "financing_cashflow":  cf_rows,
            "ending_cash":         cf_rows,
            "beginning_cash":      cf_rows,
            "fx_effect":           cf_rows,
            "net_change_in_cash":  cf_rows,
            "capex":               cf_rows,
            "dda":                 cf_rows,
            "sbc":                 cf_rows,
            "dividends_paid":      cf_rows,
        }

        # 표준 지표 추출 (3-pass)
        # Pass 1: 후보 우선순위대로 완전일치(exact) + 값 존재 확인
        # Pass 2: substring fallback (첫 번째 일치 행에 값이 있어야 채택)
        # Pass 3: 계정명 변경(rename) 대응 — Pass 1/2 모두 값 없을 때,
        #         후보 우선순위대로 매칭되는 모든 행을 재스캔하여 값이 있는 첫 행 채택.
        #         예: '계속영업 당기순이익'(빈값)과 '당기순이익'(값 있음)이 같은 연도에
        #         공존할 때, Pass 1/2는 우선순위 높은 '계속영업 당기순이익'의 빈값에서
        #         멈추지만 Pass 3는 계속 스캔하여 '당기순이익'의 값을 채택한다.
        metrics: dict[str, Optional[float]] = {}
        for key, candidates in DART_ACCOUNT_MAP.items():
            search_rows = STMT_FOR.get(key, rows_all)
            found = False
            # Pass 1: exact match in candidate priority order
            for cand in candidates:
                c_norm = cand.replace(" ", "")
                for row in search_rows:
                    nm = (row.get("account_nm", "") or "").strip().replace(" ", "").replace("\xa0", "")
                    if c_norm == nm:
                        v = _val(row.get("thstrm_amount", ""))
                        if v is not None:
                            metrics[key] = v
                            found = True
                            break
                if found:
                    break
            # Pass 2: substring fallback
            if not found:
                _excl = ("기말", "기초") if key == "cash" else ()
                for row in search_rows:
                    if _match(row.get("account_nm", ""), candidates, exclude_prefixes=_excl):
                        v = _val(row.get("thstrm_amount", ""))
                        if v is not None:
                            metrics[key] = v
                            found = True
                            break
            # Pass 3: rename/alias fallback — rescan all candidates regardless of
            # which name matched, accepting the first row that has a non-None value.
            # This handles years where DART renamed an account: the old name may
            # still appear with a blank amount while the new name carries the value.
            if not found:
                _excl = ("기말", "기초") if key == "cash" else ()
                for cand in candidates:
                    c_norm = cand.replace(" ", "")
                    for row in search_rows:
                        nm = (row.get("account_nm", "") or "").strip().replace(" ", "").replace("\xa0", "")
                        # exact or substring match (same rules as Pass 1/2)
                        if c_norm == nm or (len(c_norm) >= 3 and c_norm in nm):
                            if not _excl or not any(nm.startswith(p.replace(" ", "")) for p in _excl):
                                v = _val(row.get("thstrm_amount", ""))
                                if v is not None:
                                    metrics[key] = v
                                    found = True
                                    break
                    if found:
                        break
        # sga fallback: 판관비 단일 계정 없을 때 판매비 + 관리비 합산
        if metrics.get("sga") is None:
            selling = metrics.pop("_sga_selling", None)
            admin   = metrics.pop("_sga_admin",   None)
            if selling is not None or admin is not None:
                metrics["sga"] = (selling or 0) + (admin or 0)
        else:
            metrics.pop("_sga_selling", None)
            metrics.pop("_sga_admin",   None)

        for key in EXPENSE_MAGNITUDE_KEYS:
            if metrics.get(key) is not None:
                metrics[key] = abs(metrics[key])

        year_data[year] = metrics

        # 원시 데이터 (구분별 전체 계정)
        # CIS = 포괄손익계산서 — 삼성전자 등 대기업이 IS 대신 사용
        raw_by_year[year] = {
            "IS": [r for r in rows_all if r.get("sj_div") in ("IS", "CIS")],
            "BS": [r for r in rows_all if r.get("sj_div") == "BS"],
            "CF": [r for r in rows_all if r.get("sj_div") == "CF"],
        }
        time.sleep(0.3)

    valid_years = sorted(year_data.keys())

    if not valid_years:
        empty = {k: pd.DataFrame() for k in
                 ["year_data", "raw_by_year", "Metrics Raw"]}
        empty.update({"valid_years": [], "fs_used_by_year": {},
                      "failed_years": failed_years})
        return empty

    metrics_df = pd.DataFrame(year_data).T
    metrics_df.index.name = "year"

    return {
        "year_data":   year_data,
        "raw_by_year": raw_by_year,
        "valid_years": valid_years,
        "Metrics Raw": metrics_df,
        "fs_used_by_year": fs_used_by_year,
        "failed_years": failed_years,
        "_currency":   "KRW",
    }


def _fetch_cumulative_report(api_key: str, corp_code: str, year: int,
                              quarter: int) -> dict[str, Optional[float]]:
    """Fetches one cumulative-period DART report and extracts standard keys
    (same 3-pass matching as extract_dart, reused for a single period)."""
    reprt_code = cumulative_reprt_code(quarter)
    data = _get(f"{BASE}/fnlttSinglAcntAll.json", {
        "crtfc_key": api_key, "corp_code": corp_code,
        "bsns_year": str(year), "reprt_code": reprt_code, "fs_div": "CFS",
    })
    if data.get("status") != "000" or not data.get("list"):
        return {}

    rows_all = data["list"]
    is_rows = [r for r in rows_all if r.get("sj_div") in ("IS", "CIS")]
    bs_rows = [r for r in rows_all if r.get("sj_div") == "BS"]
    cf_rows = [r for r in rows_all if r.get("sj_div") == "CF"]
    stmt_rows = {"IS": is_rows, "BS": bs_rows, "CF": cf_rows}

    metrics: dict[str, Optional[float]] = {}
    for key, candidates in DART_ACCOUNT_MAP.items():
        if key.startswith("_"):
            continue
        search_rows = stmt_rows.get(STATEMENT_TYPE_FOR_KEY.get(key, "IS"), rows_all)
        for cand in candidates:
            c_norm = cand.replace(" ", "")
            found = False
            for row in search_rows:
                nm = (row.get("account_nm", "") or "").strip().replace(" ", "")
                if c_norm == nm or (len(c_norm) >= 3 and c_norm in nm):
                    v = _val(row.get("thstrm_amount", ""))
                    if v is not None:
                        metrics[key] = v
                        found = True
                        break
            if found:
                break
    for key in EXPENSE_MAGNITUDE_KEYS:
        if metrics.get(key) is not None:
            metrics[key] = abs(metrics[key])
    return metrics


def extract_dart_quarterly(
    api_key: str, corp_code: str, corp_name: str,
    start_year: int, start_q: int, end_year: int, end_q: int,
    log: Callable[[str], None],
) -> dict:
    periods = generate_quarter_range(start_year, start_q, end_year, end_q)
    quarterly_data: dict[tuple[int, int], dict[str, Optional[float]]] = {}
    _report_cache: dict[tuple[int, int], dict] = {}

    def _cached_report(year: int, quarter: int) -> dict:
        if (year, quarter) not in _report_cache:
            log(f"  [{corp_name}] {year}년 Q{quarter} 누적 보고서 조회 중...")
            _report_cache[(year, quarter)] = _fetch_cumulative_report(
                api_key, corp_code, year, quarter)
            time.sleep(0.3)
        return _report_cache[(year, quarter)]

    for (year, quarter) in periods:
        current = _cached_report(year, quarter)
        prior_period = prior_cumulative_quarter(year, quarter)
        prior = _cached_report(*prior_period) if prior_period else {}

        result: dict[str, Optional[float]] = {}
        all_keys = set(current.keys()) | set(prior.keys())
        for key in all_keys:
            # Q1 has no prior cumulative period — Q1 cumulative IS the standalone
            # value already, so subtraction never applies regardless of key type.
            needs_sub = needs_quarterly_subtraction(key) and prior_period is not None
            result[key] = standalone_value(
                current.get(key), prior.get(key), needs_subtraction=needs_sub)
        quarterly_data[(year, quarter)] = result

    return {
        "quarterly_data": quarterly_data,
        "valid_periods": [
            p for p in periods
            if quarterly_data.get(p) and any(v is not None for v in quarterly_data[p].values())
        ],
        "_currency": "KRW",
    }
