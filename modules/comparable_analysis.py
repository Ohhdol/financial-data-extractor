"""
Comparable Analysis Engine — SAP 관점 경쟁사 분석 및 Governing Message 도출
"""
from __future__ import annotations

from typing import Optional

import pandas as pd


def _latest(series: pd.Series) -> Optional[float]:
    s = series.dropna()
    return float(s.iloc[-1]) if not s.empty else None


def _first(series: pd.Series) -> Optional[float]:
    s = series.dropna()
    return float(s.iloc[0]) if not s.empty else None


def _cagr(first: Optional[float], last: Optional[float], n: int) -> Optional[float]:
    if first and last and first > 0 and n > 0:
        return ((last / first) ** (1 / n) - 1) * 100
    return None


def _rank(companies: list[str], values: dict[str, Optional[float]], higher_better: bool = True) -> dict[str, int]:
    valid = {c: v for c, v in values.items() if v is not None}
    sorted_c = sorted(valid.keys(), key=lambda c: valid[c], reverse=higher_better)
    ranks = {c: sorted_c.index(c) + 1 for c in sorted_c}
    for c in companies:
        if c not in ranks:
            ranks[c] = len(companies)
    return ranks


def build_comparable(
    company_metrics: dict[str, pd.DataFrame],
    company_currencies: dict[str, str],
) -> tuple[pd.DataFrame, str]:
    """
    Parameters
    ----------
    company_metrics : {회사명: metrics_df (지표 × 연도)}
    company_currencies : {회사명: 통화코드}

    Returns
    -------
    (comparable_df, governing_message_html)
    """
    if not company_metrics:
        return pd.DataFrame(), ""

    companies = list(company_metrics.keys())

    # ── 주요 지표 최신값 집계 ──
    summary: dict[str, dict] = {c: {} for c in companies}

    for company, mdf in company_metrics.items():
        if mdf.empty:
            continue
        currency = company_currencies.get(company, "")

        def get_row(label: str) -> pd.Series:
            if label in mdf.index:
                return mdf.loc[label]
            return pd.Series(dtype=float)

        rev_s   = get_row("매출")
        ni_s    = get_row("당기순이익")
        oi_s    = get_row("영업이익")
        fcf_s   = get_row("FCF")
        ccc_s   = get_row("CCC(일)")
        roa_s   = get_row("ROA(%)")
        margin_s = get_row("영업이익률(%)")
        growth_s = get_row("매출성장률(%)")
        dio_s   = get_row("DIO(일)")
        dso_s   = get_row("DSO(일)")
        dpo_s   = get_row("DPO(일)")
        fcfr_s  = get_row("FCF비율(%)")

        years_avail = sorted(rev_s.dropna().index.tolist())
        n_years = len(years_avail)

        summary[company] = {
            "Currency":             currency,
            "Latest Revenue":       _latest(rev_s),
            "Revenue CAGR (%)":     _cagr(_first(rev_s), _latest(rev_s), n_years - 1) if n_years > 1 else None,
            "Latest Operating Margin (%)": _latest(margin_s),
            "Latest Net Income":    _latest(ni_s),
            "Latest FCF":           _latest(fcf_s),
            "Latest FCF Ratio (%)": _latest(fcfr_s),
            "Latest CCC (days)":    _latest(ccc_s),
            "Latest DIO (days)":    _latest(dio_s),
            "Latest DSO (days)":    _latest(dso_s),
            "Latest DPO (days)":    _latest(dpo_s),
            "Latest ROA (%)":       _latest(roa_s),
            "Years Analyzed":       n_years,
        }

    comp_df = pd.DataFrame(summary).T
    comp_df.index.name = "Company"

    # ── Governing Message 생성 ──
    msg = _build_governing_message(companies, summary, company_metrics)

    return comp_df, msg


def _fmt_num(v: Optional[float], currency: str = "", billions: bool = True) -> str:
    if v is None:
        return "N/A"
    if billions and abs(v) >= 1e9:
        return f"{currency}{v/1e9:.1f}B"
    if abs(v) >= 1e6:
        return f"{currency}{v/1e6:.1f}M"
    return f"{currency}{v:,.0f}"


def _fmt_pct(v: Optional[float]) -> str:
    if v is None:
        return "N/A"
    return f"{v:.1f}%"


def _fmt_day(v: Optional[float]) -> str:
    if v is None:
        return "N/A"
    return f"{v:.0f}일"


def _build_governing_message(
    companies: list[str],
    summary: dict[str, dict],
    metrics_dict: dict[str, pd.DataFrame],
) -> str:
    n = len(companies)
    is_multi = n > 1

    # 순위 산정
    margins  = {c: summary[c].get("Latest Operating Margin (%)") for c in companies}
    ccc_vals = {c: summary[c].get("Latest CCC (days)") for c in companies}
    growth   = {c: summary[c].get("Revenue CAGR (%)") for c in companies}
    roa_vals = {c: summary[c].get("Latest ROA (%)") for c in companies}
    fcfr_vals = {c: summary[c].get("Latest FCF Ratio (%)") for c in companies}

    margin_rank = _rank(companies, margins, higher_better=True)
    ccc_rank    = _rank(companies, ccc_vals, higher_better=False)  # 낮을수록 좋음
    growth_rank = _rank(companies, growth, higher_better=True)
    roa_rank    = _rank(companies, roa_vals, higher_better=True)

    # Best performers
    best_margin  = min(margin_rank, key=margin_rank.get) if any(v for v in margins.values() if v) else None
    best_ccc     = min(ccc_rank, key=ccc_rank.get) if any(v for v in ccc_vals.values() if v) else None
    best_growth  = min(growth_rank, key=growth_rank.get) if any(v for v in growth.values() if v) else None
    best_roa     = min(roa_rank, key=roa_rank.get) if any(v for v in roa_vals.values() if v) else None

    lines = []
    lines.append("=" * 70)
    lines.append("  SAP Financial Analysis — Governing Message")
    lines.append("=" * 70)
    lines.append("")

    # 1. Executive Summary
    lines.append("■ EXECUTIVE SUMMARY")
    lines.append("-" * 50)
    if is_multi:
        lines.append(
            f"본 분석은 {n}개 기업({', '.join(companies)})의 재무 성과를 "
            "다각도로 비교하여 운영 효율성, 수익성, 성장성을 평가합니다."
        )
    else:
        c = companies[0]
        s = summary[c]
        lines.append(
            f"{c}의 재무 성과를 수익성, 성장성, 운전자본 효율성 측면에서 "
            "심층 분석합니다."
        )
    lines.append("")

    # 2. 개별 기업 프로파일
    lines.append("■ COMPANY PROFILES")
    lines.append("-" * 50)
    for c in companies:
        s = summary[c]
        cur = s.get("Currency", "")
        rev = s.get("Latest Revenue")
        margin = s.get("Latest Operating Margin (%)")
        ccc = s.get("Latest CCC (days)")
        roa = s.get("Latest ROA (%)")
        cagr = s.get("Revenue CAGR (%)")
        fcfr = s.get("Latest FCF Ratio (%)")

        lines.append(f"▶ {c} ({cur})")
        lines.append(f"  · 최근 매출: {_fmt_num(rev, cur)}")
        lines.append(f"  · 매출 CAGR: {_fmt_pct(cagr)}")
        lines.append(f"  · 영업이익률: {_fmt_pct(margin)}")
        lines.append(f"  · FCF 비율: {_fmt_pct(fcfr)}")
        lines.append(f"  · CCC: {_fmt_day(ccc)}")
        lines.append(f"  · ROA: {_fmt_pct(roa)}")
        lines.append("")

    # 3. 비교 인사이트
    if is_multi:
        lines.append("■ COMPARATIVE INSIGHTS")
        lines.append("-" * 50)
        if best_margin and margins.get(best_margin) is not None:
            lines.append(
                f"수익성 우위: {best_margin}이 영업이익률 "
                f"{_fmt_pct(margins[best_margin])}로 가장 높은 수익성을 시현."
            )
        if best_ccc and ccc_vals.get(best_ccc) is not None:
            lines.append(
                f"운전자본 효율: {best_ccc}이 CCC {_fmt_day(ccc_vals[best_ccc])}로 "
                "최단 현금 전환 주기를 달성, 유동성 관리 역량 최우수."
            )
        if best_growth and growth.get(best_growth) is not None:
            lines.append(
                f"성장성: {best_growth}이 매출 CAGR {_fmt_pct(growth[best_growth])}로 "
                "가장 빠른 톱라인 성장을 기록."
            )
        if best_roa and roa_vals.get(best_roa) is not None:
            lines.append(
                f"자산 활용: {best_roa}이 ROA {_fmt_pct(roa_vals[best_roa])}로 "
                "자산 대비 최고 수익 창출."
            )
        lines.append("")

    # 4. SAP 관점 시사점
    lines.append("■ SAP PERSPECTIVE — STRATEGIC IMPLICATIONS")
    lines.append("-" * 50)
    lines.append("SAP S/4HANA 및 Intelligent Enterprise 관점에서의 핵심 시사점:")
    lines.append("")

    for c in companies:
        s = summary[c]
        insights = []

        ccc = s.get("Latest CCC (days)")
        if ccc and ccc > 60:
            insights.append(
                f"  · 높은 CCC({_fmt_day(ccc)}): SAP IBP(Integrated Business Planning) 및 "
                "Ariba 도입을 통해 재고 최적화·지급/수취 주기 단축 가능."
            )
        elif ccc and ccc <= 30:
            insights.append(
                f"  · 탁월한 CCC({_fmt_day(ccc)}): 현 공급망 효율성 유지를 위해 "
                "SAP Supply Chain Control Tower로 실시간 가시성 강화 권장."
            )

        margin = s.get("Latest Operating Margin (%)")
        if margin and margin < 10:
            insights.append(
                f"  · 낮은 영업이익률({_fmt_pct(margin)}): SAP S/4HANA Finance로 "
                "원가 투명성 확보 및 간접비 절감 기회 발굴 필요."
            )

        roa = s.get("Latest ROA (%)")
        if roa and roa < 5:
            insights.append(
                f"  · 낮은 ROA({_fmt_pct(roa)}): 자산 활용 효율화를 위해 "
                "SAP Asset Management 솔루션 적용 검토 권장."
            )

        fcfr = s.get("Latest FCF Ratio (%)")
        if fcfr and fcfr < 5:
            insights.append(
                f"  · FCF 비율 저조({_fmt_pct(fcfr)}): SAP Treasury & Risk Management로 "
                "현금흐름 예측 정확도 향상 필요."
            )

        if insights:
            lines.append(f"▶ {c}:")
            lines.extend(insights)
            lines.append("")

    # 5. 결론
    lines.append("■ CONCLUSION")
    lines.append("-" * 50)
    if is_multi and best_margin:
        top = best_margin
        lines.append(
            f"종합적으로, {top}이 수익성·효율성 측면에서 가장 강건한 재무 구조를 "
            f"보유하고 있으며, 경쟁사 대비 지속 가능한 성장 기반을 갖추고 있습니다. "
            "SAP는 각 기업의 개선 영역에 맞는 솔루션을 제공함으로써 "
            "Intelligent Enterprise 전환을 지원할 수 있습니다."
        )
    else:
        c = companies[0]
        lines.append(
            f"{c}의 분석 결과, 지속적인 재무 모니터링과 SAP 솔루션 기반의 "
            "프로세스 최적화를 통해 운영 효율성 및 수익성 개선이 기대됩니다."
        )
    lines.append("")
    lines.append("=" * 70)
    lines.append("  본 분석은 SAP Financial Data Extractor로 자동 생성되었습니다.")
    lines.append(f"  데이터 출처: DART (국내), SEC EDGAR (미국), Yahoo Finance (기타)")
    lines.append("=" * 70)

    return "\n".join(lines)
