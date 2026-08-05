"""
Financial Metrics Calculator
23개 지표 계산 (SAP 분석용)
"""
from __future__ import annotations

from typing import Optional

import pandas as pd


def _safe_div(a: Optional[float], b: Optional[float]) -> Optional[float]:
    if a is None or b is None or b == 0:
        return None
    return a / b


def _pct(val: Optional[float]) -> Optional[float]:
    if val is None:
        return None
    return round(val * 100, 2)


def is_quarterly_period(period) -> bool:
    return isinstance(period, tuple)


def prior_growth_period(period):
    """Annual: prior calendar year. Quarterly: same quarter, prior year (YoY, ADR 0010)."""
    if is_quarterly_period(period):
        year, q = period
        return (year - 1, q)
    return period - 1


def trailing_quarters(period, n: int = 4) -> list[tuple[int, int]]:
    """n quarters ending at (and including) period, oldest first."""
    year, q = period
    out = []
    for i in range(n - 1, -1, -1):
        yy, qq = year, q - i
        while qq <= 0:
            qq += 4
            yy -= 1
        out.append((yy, qq))
    return out


def ttm_value(metrics_raw: pd.DataFrame, period, key: str) -> Optional[float]:
    """Annual mode: that period's own value (no aggregation needed — a fiscal
    year is already 12 months). Quarterly mode: sum of trailing 4 quarters,
    or None if any of the 4 is missing from the index. See ADR 0019."""
    if not is_quarterly_period(period):
        if period not in metrics_raw.index:
            return None
        v = metrics_raw.loc[period].get(key)
        return float(v) if v is not None and not (isinstance(v, float) and pd.isna(v)) else None

    total = 0.0
    for p in trailing_quarters(period):
        if p not in metrics_raw.index:
            return None
        v = metrics_raw.loc[p].get(key)
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return None
        total += float(v)
    return total


def calc_metrics(metrics_raw: pd.DataFrame) -> pd.DataFrame:
    """
    metrics_raw: index=year(int), columns=표준 키
    반환: index=지표명(한글), columns=year
    결과 단위:
        KRW/USD 계열 → 원래 단위 그대로
        비율 계열    → % (× 100)
        일수 계열    → 일 (day)
    """
    if metrics_raw is None or metrics_raw.empty:
        return pd.DataFrame()

    results: dict[int, dict] = {}
    years = sorted([y for y in metrics_raw.index if isinstance(y, (int, float))])

    for i, yr in enumerate(years):
        row = metrics_raw.loc[yr]

        def g(key: str) -> Optional[float]:
            v = row.get(key)
            if v is None or (isinstance(v, float) and pd.isna(v)):
                return None
            return float(v)

        rev   = g("revenue")
        cogs  = g("cogs")
        sga   = g("sga")
        op_in = g("operating_income")
        ni    = g("net_income")
        ar    = g("accounts_receivable")
        ap    = g("accounts_payable")
        inv   = g("inventory")
        ppe   = g("ppe")
        ta    = g("total_assets")
        ocf   = g("operating_cashflow")
        capex_raw = g("capex")

        # CapEx는 대개 음수로 보고됨 → 절대값 사용
        capex = abs(capex_raw) if capex_raw is not None else None

        # FCF = OCF - CapEx
        fcf: Optional[float] = None
        if ocf is not None and capex is not None:
            fcf = ocf - capex
        elif ocf is not None:
            fcf = ocf

        # 전년도 매출 (성장률 계산용)
        prev_rev: Optional[float] = None
        if i > 0:
            prev_row = metrics_raw.loc[years[i - 1]]
            pv = prev_row.get("revenue")
            if pv is not None and not (isinstance(pv, float) and pd.isna(pv)):
                prev_rev = float(pv)

        d: dict[str, Optional[float]] = {}

        # ── 절대값 지표 (원/달러) ──
        d["매출"]       = rev
        d["매출원가"]   = cogs
        d["판관비"]     = sga
        d["영업이익"]   = op_in
        d["당기순이익"] = ni
        d["매출채권"]   = ar
        d["매입채무"]   = ap
        d["재고자산"]   = inv
        d["유형자산"]   = ppe
        d["자산총계"]   = ta
        d["FCF"]        = fcf

        # ── 비율 지표 (%) ──
        d["FCF비율(%)"]         = _pct(_safe_div(fcf, rev))
        d["매출성장률(%)"]      = _pct(_safe_div(
            (rev - prev_rev) if rev and prev_rev else None,
            prev_rev
        ))
        d["원가비율(%)"]        = _pct(_safe_div(cogs, rev))
        d["판관비율(%)"]        = _pct(_safe_div(sga, rev))
        d["영업이익률(%)"]      = _pct(_safe_div(op_in, rev))
        d["잉여현금흐름비율(%)"] = _pct(_safe_div(fcf, rev))

        # ── 효율성 지표 (일수) ──
        # DIO = (재고자산 / 매출원가) × 365
        d["DIO(일)"] = round(_safe_div(inv, cogs) * 365, 1) \
            if inv and cogs else None
        # DSO = (매출채권 / 매출) × 365
        d["DSO(일)"] = round(_safe_div(ar, rev) * 365, 1) \
            if ar and rev else None
        # DPO = (매입채무 / 매출원가) × 365
        d["DPO(일)"] = round(_safe_div(ap, cogs) * 365, 1) \
            if ap and cogs else None
        # CCC = DIO + DSO - DPO
        if d["DIO(일)"] is not None and d["DSO(일)"] is not None and d["DPO(일)"] is not None:
            d["CCC(일)"] = round(d["DIO(일)"] + d["DSO(일)"] - d["DPO(일)"], 1)
        else:
            d["CCC(일)"] = None

        # ── 수익성 지표 ──
        d["ROA(%)"] = _pct(_safe_div(ni, ta))

        # 매출 대비 유형자산활용율 = PP&E / Revenue × 100 (자본집약도)
        d["유형자산활용율(%)"] = _pct(_safe_div(ppe, rev))

        results[yr] = d

    out = pd.DataFrame(results)
    out.index.name = "지표"
    return out


METRIC_GROUPS = {
    "손익 계정": ["매출", "매출원가", "판관비", "영업이익", "당기순이익"],
    "재무상태 계정": ["매출채권", "매입채무", "재고자산", "유형자산", "자산총계"],
    "현금흐름": ["FCF"],
    "비율 지표 (%)": [
        "FCF비율(%)", "매출성장률(%)", "원가비율(%)", "판관비율(%)",
        "영업이익률(%)", "잉여현금흐름비율(%)"
    ],
    "운전자본 효율 (일수)": ["DIO(일)", "DSO(일)", "DPO(일)", "CCC(일)"],
    "수익성·자산 효율": ["ROA(%)", "유형자산활용율(%)"],
}

CURRENCY_METRICS = {
    "매출", "매출원가", "판관비", "영업이익", "당기순이익",
    "매출채권", "매입채무", "재고자산", "유형자산", "자산총계", "FCF"
}
PCT_METRICS = {
    "FCF비율(%)", "매출성장률(%)", "원가비율(%)", "판관비율(%)",
    "영업이익률(%)", "잉여현금흐름비율(%)", "ROA(%)", "유형자산활용율(%)"
}
DAY_METRICS = {"DIO(일)", "DSO(일)", "DPO(일)", "CCC(일)"}
