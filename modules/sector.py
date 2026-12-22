"""
업종 분류 및 지표 적용 여부 규칙표 (ADR 0029).

금융업 filer(KSIC 대분류 64~66)는 제조업 계정체계(매출/매출원가/재고/유동자산)를
쓰지 않으므로, 산업재 기준으로 계산한 일부 지표는 공란이거나 계산은 되지만 오해를
부른다. 이 모듈이 "어떤 업종에서 어떤 지표를 N/A로 할지"의 유일한 출처다.
지표 값 자체는 calc_metrics()가 계속 숫자/None으로 만들고, 여기서는 이유만 관리한다.
"""
from __future__ import annotations

from typing import Optional

FINANCIAL = "financial"

_FINANCIAL_KSIC_DIVISIONS = frozenset({"64", "65", "66"})


def classify_sector(induty_code: Optional[str]) -> Optional[str]:
    """DART company.json 의 induty_code → 업종 분류. 금융업이면 FINANCIAL, 그 외
    또는 판별 불가(None/빈 값/숫자 아님)이면 None(미분류). KSIC 대분류는 앞 두 자리."""
    code = (induty_code or "").strip()
    if len(code) < 2 or not code.isdigit():
        return None
    return FINANCIAL if code[:2] in _FINANCIAL_KSIC_DIVISIONS else None


# 금융업 filer에서 그대로 보여주는 지표 (calc_metrics 행 이름).
FINANCIAL_KEPT_METRICS = (
    "영업이익", "당기순이익", "판관비", "유형자산", "자산총계",
    "ROE(%)", "ROA(%)", "부채비율(%)",
)

_NO_CHART = "금융업은 매출원가·재고·유동/비유동 구분이 없는 계정체계를 사용"
_NO_REVENUE = ("금융업은 단일 '매출' 총계 행이 없어 라벨 매칭으로 정확성을 보장할 수 없음 "
               "(영업수익 정의는 후속 단계에서 확정)")

_FINANCIAL_NA: dict[str, str] = {
    # ── 업종 비해당 ──
    "매출원가": _NO_CHART,
    "원가비율(%)": _NO_CHART,
    "매출총이익률(%)": _NO_CHART,
    "매출채권": _NO_CHART,
    "매입채무": _NO_CHART,
    "재고자산": "금융업은 재고자산이 없음",
    "DSO(일)": _NO_CHART,
    "DPO(일)": _NO_CHART,
    "DIO(일)": "금융업은 재고자산이 없음",
    "CCC(일)": _NO_CHART,
    "유동비율(%)": "금융업은 유동/비유동 구분 재무상태표를 쓰지 않음",
    "R&D집약도(%)": "금융업은 연구개발비를 별도 공시하지 않음",
    "유형자산활용율(%)": _NO_REVENUE,
    # ── 계산은 되지만 오해를 부름 ──
    "FCF": "금융업의 영업현금흐름은 트레이딩·금융자산 증감을 포함해 FCF로 해석할 수 없음",
    "FCF비율(%)": "금융업의 영업현금흐름은 트레이딩·금융자산 증감을 포함해 FCF로 해석할 수 없음",
    "순차입금": "금융업의 차입부채·예수부채는 영업 자금조달이라 순차입금 정의가 성립하지 않음",
    "이자보상배율(x)": "금융업은 이자비용이 영업비용이라 이자보상배율이 의미 없음",
    "EBITDA": "금융업은 감가상각비를 현금흐름표에 별도 공시하지 않는 경우가 많고 EBITDA가 의미 없음",
    "EBITDA마진(%)": "금융업은 EBITDA가 의미 없음",
    "CapEx집약도(%)": _NO_REVENUE,
    # ── 매출 계열: 후속 단계에서 영업수익 정의 후 복원 ──
    "매출": _NO_REVENUE,
    "영업이익률(%)": _NO_REVENUE,
    "순이익률(%)": _NO_REVENUE,
    "판관비율(%)": _NO_REVENUE,
    "매출성장률(%)": _NO_REVENUE,
}


def not_applicable_metrics(sector: Optional[str]) -> dict[str, str]:
    """지표 이름 → N/A 사유. 미분류(None)이거나 규칙이 없는 업종은 빈 dict."""
    if sector == FINANCIAL:
        return dict(_FINANCIAL_NA)
    return {}
