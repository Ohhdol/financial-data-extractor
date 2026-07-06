"""
Yahoo Finance client — 기타 국외기업 재무제표 추출
"""
from __future__ import annotations

from typing import Callable, Optional

import pandas as pd

YF_IS_MAP = {
    "revenue":          ["Total Revenue", "TotalRevenue", "Operating Revenue"],
    "cogs":             ["Cost Of Revenue", "CostOfRevenue", "Reconciled Cost Of Revenue"],
    "gross_profit":     ["Gross Profit", "GrossProfit"],
    "sga":              ["Selling General And Administration",
                         "Selling General Administrative",
                         "SellingGeneralAdministrative"],
    "rd_expense":       ["Research And Development", "ResearchAndDevelopment"],
    "restructuring":    ["Restructuring", "Restructuring And Mergern Acquisition"],
    "impairment":       ["Impairment Of Capital Assets", "Write Off",
                         "Other Special Charges"],
    "other_op_expense": ["Other Operating Expenses", "Other Taxes",
                         "Operating Expense"],
    "operating_income": ["Operating Income", "Total Operating Income As Reported",
                         "OperatingIncome", "Ebit", "EBIT"],
    "interest_income":  ["Interest Income Non Operating", "Net Interest Income",
                         "Interest Income", "InterestIncome",
                         "Net Non Operating Interest Income Expense"],
    "interest_expense": ["Interest Expense Non Operating", "Interest Expense",
                         "InterestExpense"],
    "other_nonop":      ["Other Non Operating Income Expenses",
                         "Other Income Expense",
                         "OtherNonOperatingIncomeExpenses"],
    "pretax_income":    ["Pretax Income", "PretaxIncome"],
    "income_tax":       ["Tax Provision", "IncomeTaxExpense"],
    "net_income":       ["Net Income", "Net Income Common Stockholders",
                         "Net Income From Continuing Operation Net Minority Interest",
                         "NetIncome"],
    "eps_basic":        ["Basic EPS", "BasicEPS"],
    "eps_diluted":      ["Diluted EPS", "DilutedEPS"],
    "shares_basic":     ["Basic Average Shares"],
    "shares_diluted":   ["Diluted Average Shares"],
    "dda":              ["Reconciled Depreciation",
                         "Depreciation Amortization Depletion",
                         "Depreciation And Amortization"],
    "ebitda":           ["EBITDA", "Normalized EBITDA"],
}

YF_BS_MAP = {
    "total_assets":        ["Total Assets", "TotalAssets"],
    "current_assets":      ["Current Assets", "TotalCurrentAssets"],
    "cash":                ["Cash And Cash Equivalents",
                            "Cash Cash Equivalents And Short Term Investments",
                            "Cash Financial"],
    "short_term_investments": ["Other Short Term Investments",
                               "Available For Sale Securities"],
    "accounts_receivable": ["Accounts Receivable", "Net Receivables", "Receivables"],
    "inventory":           ["Inventory"],
    "prepaid_other_current": ["Other Current Assets", "Prepaid Assets"],
    "ppe":                 ["Net PPE", "Net Property Plant And Equipment"],
    "ppe_gross":           ["Gross PPE", "Gross Property Plant And Equipment"],
    "accumulated_dep":     ["Accumulated Depreciation",
                            "Accumulated Depreciation Depletion And Amortization Property Plant And Equipment"],
    "operating_lease_rou": ["Leases", "Right Of Use Asset"],
    "goodwill":            ["Goodwill"],
    "intangible_assets":   ["Other Intangible Assets", "Intangible Assets",
                            "Goodwill And Other Intangible Assets"],
    "long_term_investments": ["Long Term Equity Investment",
                              "Investments And Advances",
                              "Other Investments",
                              "Investmentin Financial Assets"],
    "deferred_tax_asset":  ["Non Current Deferred Taxes Assets",
                            "Non Current Deferred Assets"],
    "other_lt_assets":     ["Other Non Current Assets"],
    "total_liabilities":   ["Total Liabilities Net Minority Interest",
                            "TotalLiabilitiesNetMinorityInterest"],
    "current_liabilities": ["Current Liabilities", "TotalCurrentLiabilities"],
    "accounts_payable":    ["Accounts Payable", "AccountsPayable", "Payables"],
    "accrued_liabilities": ["Current Accrued Expenses",
                            "Payables And Accrued Expenses",
                            "Current Accruedexpenses"],
    "deferred_revenue":    ["Current Deferred Revenue", "Deferred Revenue",
                            "Contract Liabilities"],
    "short_term_debt":     ["Current Debt", "Current Debt And Capital Lease Obligation",
                            "Other Current Borrowings", "Commercial Paper"],
    "long_term_debt":      ["Long Term Debt", "LongTermDebt",
                            "Long Term Debt And Capital Lease Obligation"],
    "deferred_revenue_lt": ["Non Current Deferred Revenue",
                            "Non Current Deferred Liabilities"],
    "operating_lease_lt":  ["Long Term Capital Lease Obligation",
                            "Capital Lease Obligations"],
    "deferred_tax_liab":   ["Deferred Tax Liabilities Net",
                            "Non Current Deferred Taxes Liabilities"],
    "other_lt_liabilities": ["Other Non Current Liabilities",
                              "Tradeand Other Payables Non Current"],
    "common_stock":        ["Common Stock", "Capital Stock"],
    "apic":                ["Additional Paid In Capital"],
    "retained_earnings":   ["Retained Earnings"],
    "aoci":                ["Gains Losses Not Affecting Retained Earnings",
                            "Other Equity Adjustments"],
    "treasury_stock":      ["Treasury Stock", "Treasury Shares Number"],
    "stockholders_equity": ["Total Equity Gross Minority Interest",
                            "Stockholders Equity", "Common Stock Equity"],
}

YF_CF_MAP = {
    "operating_cashflow":  ["Operating Cash Flow", "Cash Flow From Continuing Operating Activities",
                            "Cash From Operations"],
    "net_income":          ["Net Income From Continuing Operations",
                            "Net Income From Continuing Operation Net Minority Interest"],
    "dda":                 ["Depreciation Amortization Depletion",
                            "Depreciation And Amortization",
                            "Reconciled Depreciation"],
    "sbc":                 ["Stock Based Compensation"],
    "deferred_tax_cf":     ["Deferred Income Tax", "Deferred Tax"],
    "change_ar":           ["Changes In Account Receivables", "Change In Receivables"],
    "change_inventory":    ["Change In Inventory", "Changes In Inventory"],
    "change_ap":           ["Change In Account Payable", "Change In Payable",
                            "Change In Payables And Accrued Expense"],
    "change_deferred_rev": ["Change In Other Current Liabilities"],
    "other_op_cf":         ["Change In Other Working Capital",
                            "Other Non Cash Items",
                            "Change In Other Current Assets"],
    "investing_cashflow":  ["Investing Cash Flow",
                            "Cash Flow From Continuing Investing Activities",
                            "Cash From Investing Activities"],
    "capex":               ["Capital Expenditure", "Purchase Of PPE"],
    "acquisitions":        ["Purchase Of Business", "Net Business Purchase And Sale"],
    "purchases_investments": ["Purchase Of Investment"],
    "proceeds_investments":  ["Sale Of Investment"],
    "other_investing":     ["Net Other Investing Changes"],
    "financing_cashflow":  ["Financing Cash Flow",
                            "Cash Flow From Continuing Financing Activities",
                            "Cash From Financing Activities"],
    "debt_issuance":       ["Long Term Debt Issuance", "Issuance Of Debt",
                            "Net Long Term Debt Issuance"],
    "debt_repayment":      ["Long Term Debt Payments", "Repayment Of Debt",
                            "Net Issuance Payments Of Debt"],
    "dividends_paid":      ["Common Stock Dividend Paid", "Cash Dividends Paid",
                            "Payment Of Dividends"],
    "buybacks":            ["Repurchase Of Capital Stock", "Common Stock Payments",
                            "Common Stock Repurchase"],
    "other_financing":     ["Net Other Financing Charges", "Net Common Stock Issuance"],
    "fx_effect":           ["Changes In Cash", "Effect Of Exchange Rate Changes"],
    "ending_cash":         ["End Cash Position"],
    "beginning_cash":      ["Beginning Cash Position"],
}


def _find(df: pd.DataFrame, candidates: list[str], col) -> Optional[float]:
    for cand in candidates:
        for idx in df.index:
            if str(idx).replace(" ", "").lower() == cand.replace(" ", "").lower():
                v = df.loc[idx, col]
                if pd.notna(v):
                    try:
                        return float(v)
                    except (ValueError, TypeError):
                        pass
    return None


def _extract(df_raw: pd.DataFrame, mapping: dict,
             start_year: int, end_year: int) -> dict[int, dict]:
    if df_raw is None or df_raw.empty:
        return {}
    result: dict[int, dict] = {}
    for col in df_raw.columns:
        try:
            yr = pd.Timestamp(col).year
        except Exception:
            continue
        if not (start_year <= yr <= end_year):
            continue
        vals = {}
        for key, candidates in mapping.items():
            vals[key] = _find(df_raw, candidates, col)
        # 유효 값이 하나라도 있는 연도만 포함 (Yahoo 4개년 초과 요청 시 빈 컬럼 방지)
        if any(v is not None for v in vals.values()):
            result[yr] = vals
    return result


def extract_yahoo(
    ticker: str,
    start_year: int,
    end_year: int,
    log: Callable[[str], None],
) -> dict:
    try:
        import yfinance as yf
    except ImportError:
        raise ImportError("yfinance 미설치")

    log(f"  [{ticker}] Yahoo Finance 데이터 조회 중...")
    tk = yf.Ticker(ticker)

    log(f"  [{ticker}] 연간 재무제표 다운로드 중...")
    income_raw   = tk.income_stmt
    balance_raw  = tk.balance_sheet
    cashflow_raw = tk.cashflow

    company_name = ticker
    currency = "USD"
    try:
        info = tk.info or {}
        company_name = info.get("longName") or ticker
        # financialCurrency = 재무제표 작성 통화 (예: SAP → EUR)
        # currency         = 주식 거래 통화 (ADR이면 USD, 원주식이면 로컬통화)
        # financialCurrency를 우선 사용해야 올바른 환율 적용 가능
        currency = (info.get("financialCurrency")
                    or info.get("currency")
                    or "USD")
    except Exception:
        pass

    log(f"    → {company_name} ({currency})")

    is_data  = _extract(income_raw,   YF_IS_MAP,  start_year, end_year)
    bs_data  = _extract(balance_raw,  YF_BS_MAP,  start_year, end_year)
    cf_data  = _extract(cashflow_raw, YF_CF_MAP,  start_year, end_year)

    valid_years = sorted(set(list(is_data) + list(bs_data) + list(cf_data)))
    if not valid_years:
        log(f"    ⚠ {ticker}: {start_year}~{end_year} 데이터 없음")
        return {k: pd.DataFrame() for k in ["year_data", "Metrics Raw"]}

    log(f"    → 유효 연도: {valid_years}")

    year_data: dict[int, dict] = {}
    for yr in valid_years:
        merged = {}
        merged.update(is_data.get(yr, {}))
        merged.update(bs_data.get(yr, {}))
        merged.update(cf_data.get(yr, {}))
        year_data[yr] = merged

    # Metrics Raw
    from modules.edgar_client import ALL_METRIC_KEYS
    metrics_df = pd.DataFrame(year_data).T
    metrics_df.index.name = "year"
    keep = [c for c in ALL_METRIC_KEYS if c in metrics_df.columns]
    metrics_raw = metrics_df[keep]

    # 원시 DataFrame 저장 (전체 행)
    def _raw_filtered(df_raw: pd.DataFrame) -> pd.DataFrame:
        if df_raw is None or df_raw.empty:
            return pd.DataFrame()
        cols = [c for c in df_raw.columns
                if start_year <= pd.Timestamp(c).year <= end_year]
        if not cols:
            return pd.DataFrame()
        sub = df_raw[cols].copy()
        sub.columns = [pd.Timestamp(c).year for c in sub.columns]
        return sub

    return {
        "year_data":    year_data,
        "raw_is":       _raw_filtered(income_raw),
        "raw_bs":       _raw_filtered(balance_raw),
        "raw_cf":       _raw_filtered(cashflow_raw),
        "valid_years":  valid_years,
        "Metrics Raw":  metrics_raw,
        "_company_name": company_name,
        "_currency":    currency,
    }
