"""
SEC EDGAR client — 미국기업 재무제표 추출 (full account list)
"""
from __future__ import annotations

import os
import time
from typing import Callable, Optional

import pandas as pd
import requests

# SEC asks every client to identify itself with a contact address:
# set SEC_USER_AGENT, e.g. "FinancialDataExtractor you@example.com".
EDGAR_HEADERS = {
    "User-Agent": os.environ.get("SEC_USER_AGENT", "FinancialDataExtractor admin@example.com"),
    "Accept-Encoding": "gzip, deflate",
}

# ── 확장된 XBRL 개념 매핑 (IB 전체 항목 기준) ──────────────────────
CONCEPTS: dict[str, list[str]] = {
    # ─ Income Statement ─
    "revenue": [
        "RevenueFromContractWithCustomerExcludingAssessedTax",
        "Revenues", "SalesRevenueNet", "SalesRevenueGoodsNet",
        "RevenueFromContractWithCustomerIncludingAssessedTax",
    ],
    "gross_profit": [
        "GrossProfit",
    ],
    "cogs": [
        "CostOfGoodsSold", "CostOfRevenue", "CostOfGoodsAndServicesSold",
    ],
    "sga": [
        "SellingGeneralAndAdministrativeExpense",
        "SellingAndMarketingExpense",
    ],
    "rd_expense": [
        "ResearchAndDevelopmentExpense",
    ],
    "restructuring": [
        "RestructuringCharges", "RestructuringAndRelatedCostIncurredCost",
    ],
    "impairment": [
        "GoodwillImpairmentLoss", "AssetImpairmentCharges",
    ],
    "other_op_expense": [
        "OtherOperatingIncomeExpenseNet", "OtherCostAndExpenseOperating",
    ],
    "operating_income": [
        "OperatingIncomeLoss",
    ],
    "interest_income": [
        "InvestmentIncomeNonoperating", "InterestAndDividendIncomeOperating",
        "InterestIncomeOperating", "InterestAndOtherIncome",
        "NonoperatingIncomeExpense",
    ],
    "interest_expense": [
        "InterestExpense", "InterestExpenseDebt",
        "InterestExpenseNonoperating", "InterestCostsIncurred",
    ],
    "other_nonop": [
        "OtherNonoperatingIncomeExpense",
        "OtherNonoperatingIncomeExpenseNet",
    ],
    "pretax_income": [
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
        "IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments",
    ],
    "income_tax": [
        "IncomeTaxExpenseBenefit",
    ],
    "net_income": [
        "NetIncomeLoss", "ProfitLoss",
        "NetIncomeLossAvailableToCommonStockholdersBasic",
    ],
    "eps_basic": ["EarningsPerShareBasic"],
    "eps_diluted": ["EarningsPerShareDiluted"],
    "shares_basic": ["WeightedAverageNumberOfSharesOutstandingBasic"],
    "shares_diluted": ["WeightedAverageNumberOfDilutedSharesOutstanding"],

    # ─ Balance Sheet — Assets ─
    "cash": [
        "CashAndCashEquivalentsAtCarryingValue", "Cash",
        "CashCashEquivalentsAndShortTermInvestments",
    ],
    "short_term_investments": [
        "AvailableForSaleSecuritiesCurrent", "ShortTermInvestments",
        "MarketableSecuritiesCurrent",
    ],
    "accounts_receivable": [
        "AccountsReceivableNetCurrent", "ReceivablesNetCurrent",
        "AccountsReceivableNet",
    ],
    "inventory": [
        "InventoryNet", "Inventories",
    ],
    "prepaid_other_current": [
        "PrepaidExpenseAndOtherAssetsCurrent", "OtherAssetsCurrent",
    ],
    "current_assets": [
        "AssetsCurrent",
    ],
    "ppe_gross": [
        "PropertyPlantAndEquipmentGross",
    ],
    "accumulated_dep": [
        "AccumulatedDepreciationDepletionAndAmortizationPropertyPlantAndEquipment",
    ],
    "ppe": [
        "PropertyPlantAndEquipmentNet",
    ],
    "operating_lease_rou": [
        "OperatingLeaseRightOfUseAsset",
    ],
    "goodwill": [
        "Goodwill", "GoodwillNet", "GoodwillGross",
    ],
    "intangible_assets": [
        "FiniteLivedIntangibleAssetsNet", "IntangibleAssetsNetExcludingGoodwill",
        "IntangibleAssetsNetIncludingGoodwill", "OtherIntangibleAssetsNet",
        "CapitalizedComputerSoftwareNet",
    ],
    "long_term_investments": [
        "LongTermInvestments", "EquitySecuritiesFVNI",
        "MarketableSecuritiesNoncurrent",
    ],
    "deferred_tax_asset": [
        "DeferredIncomeTaxAssetsNet", "DeferredTaxAssetsNet",
    ],
    "other_lt_assets": [
        "OtherAssetsNoncurrent",
    ],
    "total_assets": [
        "Assets",
    ],

    # ─ Balance Sheet — Liabilities ─
    "accounts_payable": [
        "AccountsPayableCurrent", "AccountsPayable",
    ],
    "accrued_liabilities": [
        "AccruedLiabilitiesCurrent", "EmployeeRelatedLiabilitiesCurrent",
        "AccruedExpensesAndOtherCurrentLiabilities",
        "OtherAccruedLiabilitiesCurrent", "OtherLiabilitiesCurrent",
        "AccruedAndOtherLiabilitiesCurrent",
    ],
    "deferred_revenue": [
        "DeferredRevenueCurrent",
        "ContractWithCustomerLiabilityCurrent",
    ],
    "short_term_debt": [
        "ShortTermBorrowings", "LongTermDebtCurrent",
        "DebtCurrent", "CommercialPaper",
    ],
    "current_liabilities": [
        "LiabilitiesCurrent",
    ],
    "long_term_debt": [
        "LongTermDebtNoncurrent", "LongTermDebt",
        "LongTermNotesPayable", "LongTermDebtAndCapitalLeaseObligations",
        "SeniorLongTermNotes",
    ],
    "deferred_revenue_lt": [
        "ContractWithCustomerLiabilityNoncurrent",
        "DeferredRevenueNoncurrent",
        "DeferredRevenueAndCreditsNoncurrent",
        "ContractWithCustomerLiability",
    ],
    "operating_lease_lt": [
        "OperatingLeaseLiabilityNoncurrent",
        "FinanceLeaseLiabilityNoncurrent",
    ],
    "deferred_tax_liab": [
        "DeferredIncomeTaxLiabilities", "DeferredIncomeTaxLiabilitiesNet",
        "DeferredTaxLiabilitiesNet", "DeferredTaxAndOtherLiabilitiesNoncurrent",
    ],
    "other_lt_liabilities": [
        "OtherLiabilitiesNoncurrent",
    ],
    "total_liabilities": [
        "Liabilities",
    ],

    # ─ Balance Sheet — Equity ─
    "common_stock": [
        "CommonStocksIncludingAdditionalPaidInCapital",
        "CommonStockValue",
    ],
    "apic": [
        "AdditionalPaidInCapital", "AdditionalPaidInCapitalCommonStock",
        "AdditionalPaidInCapitalPreferredStock",
    ],
    "retained_earnings": [
        "RetainedEarningsAccumulatedDeficit",
    ],
    "aoci": [
        "AccumulatedOtherComprehensiveIncomeLossNetOfTax",
    ],
    "treasury_stock": [
        "TreasuryStockValue", "TreasuryStockCommonValue",
        "StockRepurchasedAndRetiredDuringPeriodValue",
        "TreasuryStockValueAcquiredCostMethod",
    ],
    "stockholders_equity": [
        "StockholdersEquity",
        "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest",
    ],

    # ─ Cash Flow ─
    "dda": [
        "DepreciationDepletionAndAmortization", "Depreciation",
        "DepreciationAndAmortization",
    ],
    "sbc": [
        "ShareBasedCompensation",
        "AllocatedShareBasedCompensationExpense",
    ],
    "change_ar": [
        "IncreaseDecreaseInAccountsReceivable",
    ],
    "change_inventory": [
        "IncreaseDecreaseInInventories",
    ],
    "change_ap": [
        "IncreaseDecreaseInAccountsPayable",
    ],
    "change_deferred_rev": [
        "IncreaseDecreaseInDeferredRevenue",
        "IncreaseDecreaseInContractWithCustomerLiability",
        "IncreaseDecreaseInDeferredRevenueAndCustomerAdvancesAndDeposits",
    ],
    "other_op_cf": [
        "OtherOperatingActivitiesCashFlowStatement",
        "IncreaseDecreaseInOtherOperatingLiabilities",
        "IncreaseDecreaseInOtherOperatingAssets",
        "OtherNoncashIncomeExpense",
    ],
    "operating_cashflow": [
        "NetCashProvidedByUsedInOperatingActivities",
    ],
    "capex": [
        "PaymentsToAcquirePropertyPlantAndEquipment",
        "AcquisitionsOfPropertyPlantAndEquipment",
    ],
    "acquisitions": [
        "PaymentsToAcquireBusinessesNetOfCashAcquired",
        "BusinessAcquisitionCostOfAcquiredEntityTransactionCosts",
    ],
    "purchases_investments": [
        "PaymentsToAcquireAvailableForSaleSecuritiesDebt",
        "PaymentsToAcquireAvailableForSaleSecurities",
        "PaymentsToAcquireMarketableSecurities",
        "PaymentsToAcquireOtherInvestments",
        "PaymentsForProceedsFromInvestments",
    ],
    "proceeds_investments": [
        "ProceedsFromMaturitiesPrepaymentsAndCallsOfAvailableForSaleSecurities",
        "ProceedsFromSaleOfAvailableForSaleSecuritiesDebt",
        "ProceedsFromSaleAndMaturityOfMarketableSecurities",
        "ProceedsFromSaleOfAvailableForSaleSecurities",
        "ProceedsFromSaleOfOtherInvestments",
    ],
    "other_investing": [
        "PaymentsForProceedsFromOtherInvestingActivities",
        "OtherPaymentsToAcquireBusinesses",
    ],
    "investing_cashflow": [
        "NetCashProvidedByUsedInInvestingActivities",
    ],
    "debt_issuance": [
        "ProceedsFromIssuanceOfLongTermDebt",
        "ProceedsFromDebtMaturingInMoreThanThreeMonths",
    ],
    "debt_repayment": [
        "RepaymentsOfLongTermDebt",
        "RepaymentsOfDebtMaturingInMoreThanThreeMonths",
    ],
    "dividends_paid": [
        "PaymentsOfDividends", "PaymentsOfDividendsCommonStock",
    ],
    "buybacks": [
        "PaymentsForRepurchaseOfCommonStock",
        "TreasuryStockValueAcquiredCostMethod",
    ],
    "other_financing": [
        "ProceedsFromPaymentsForOtherFinancingActivities",
        "OtherFinancingActivitiesCashFlowStatement",
    ],
    "financing_cashflow": [
        "NetCashProvidedByUsedInFinancingActivities",
    ],
    "fx_effect": [
        "EffectOfExchangeRateOnCashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents",
        "EffectOfExchangeRateonCashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents",
        "EffectOfExchangeRateOnCashAndCashEquivalents",
        "EffectOfExchangeRateOnCashAndCashEquivalentsIncludingDiscontinuedOperations",
    ],
    "ending_cash": [
        "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents",
        "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalentsIncludingDisposalGroupAndDiscontinuedOperations",
        "CashAndCashEquivalentsPeriodIncreaseDecrease",
        "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalentsPeriodIncreaseDecreaseIncludingExchangeRateEffect",
    ],
}

# Metrics Raw에서 쓸 핵심 키 (기존 edgar_client.py 호환)
IS_KEYS  = ["revenue", "cogs", "gross_profit", "sga", "rd_expense", "operating_income",
            "interest_expense", "net_income"]
BS_KEYS  = ["total_assets", "current_assets", "cash", "accounts_receivable",
            "inventory", "ppe", "goodwill", "total_liabilities",
            "accounts_payable", "long_term_debt", "stockholders_equity"]
CF_KEYS  = ["operating_cashflow", "investing_cashflow", "financing_cashflow",
            "capex", "dda", "dividends_paid"]
ALL_METRIC_KEYS = IS_KEYS + BS_KEYS + CF_KEYS


def _get(url: str, retries: int = 3) -> dict:
    for attempt in range(retries):
        try:
            r = requests.get(url, headers=EDGAR_HEADERS, timeout=30)
            r.raise_for_status()
            return r.json()
        except Exception:
            if attempt == retries - 1:
                raise
            time.sleep(2 ** attempt)


def get_cik(ticker: str, log: Callable[[str], None]) -> tuple[str, str]:
    log(f"  SEC EDGAR '{ticker}' CIK 조회 중...")
    data = _get("https://www.sec.gov/files/company_tickers.json")
    ticker_upper = ticker.upper()
    for entry in data.values():
        if entry.get("ticker", "").upper() == ticker_upper:
            cik = str(entry["cik_str"]).zfill(10)
            name = entry.get("title", ticker)
            log(f"    → {name} (CIK: {int(cik)})")
            return cik, name
    raise ValueError(
        f"EDGAR에서 '{ticker}' 티커를 찾을 수 없습니다. "
        "티커 확인 후 재시도 (예: AAPL, MSFT, SAP)"
    )


def _yr_of(r: dict) -> Optional[int]:
    """기간 종료 연도로 회계연도 결정 (end 날짜 우선, fy 필드는 fallback).

    EDGAR의 fy 필드는 "이 데이터가 수록된 10-K의 회계연도"이므로,
    비교기간 데이터(예: FY2020 10-K에 수록된 FY2019 비교치)가
    fy=2020으로 태깅돼 잘못 배정되는 문제를 방지한다.
    """
    end = r.get("end", "")
    if end and len(end) >= 4:
        try:
            yr = int(end[:4])
            if yr > 1990:
                return yr
        except ValueError:
            pass
    fy = r.get("fy")
    if isinstance(fy, int) and fy > 1990:
        return fy
    return None


def _is_full_year(r: dict) -> bool:
    """실제 기간 길이로 연간 보고서 여부 판별.

    fp='FY'만으로는 불충분: P&G 등 일부 기업은 10-K 내 분기 데이터에도
    fp='FY'를 태깅하여 분기 수치가 연간 수치를 덮어쓰는 문제 발생.
    start~end 기간이 330~400일인 레코드만 연간으로 인정.
    """
    fp = r.get("fp")
    if fp and fp != "FY":      # Q1/Q2/Q3/Q4/H1/H2 등 명시적 비연간
        return False
    start = r.get("start", "")
    end   = r.get("end",   "")
    if start and end:
        try:
            from datetime import datetime as _dt
            s = _dt.strptime(start[:10], "%Y-%m-%d")
            e = _dt.strptime(end[:10],   "%Y-%m-%d")
            return 330 <= (e - s).days <= 400
        except ValueError:
            pass
    # start/end 없으면 fp='FY' 태그만으로 허용 (구형 파일 호환)
    return fp == "FY"


def _extract_annual_series(
    facts: dict, key: str, start_year: int, end_year: int
) -> dict[int, Optional[float]]:
    """연도별 값 추출. 태그 우선순위대로 연도를 채우되, 태그 변경(rename)에 대응하기 위해
    이미 채워진 연도는 덮어쓰지 않고 빈 연도만 후순위 태그로 보완한다.

    예: FY2020-2024는 태그 A로 보고되고 FY2025는 태그 B로만 보고될 때,
    기존 로직은 태그 A의 데이터(FY2025 없음)만 반환하지만
    이 로직은 태그 B로 FY2025를 추가로 채운다.
    """
    us_gaap = facts.get("facts", {}).get("us-gaap", {})
    tags = CONCEPTS.get(key, [])

    merged: dict[int, float] = {}

    for tag in tags:
        if tag not in us_gaap:
            continue
        units = us_gaap[tag].get("units", {})
        unit_data = (units.get("USD")
                     or units.get("shares")
                     or (list(units.values())[0] if units else []))

        records = [
            r for r in unit_data
            if r.get("form") == "10-K" and _is_full_year(r)
        ]
        if not records:
            continue

        by_fy: dict[int, float] = {}
        for r in sorted(records, key=lambda x: x.get("filed", "")):
            yr = _yr_of(r)
            if yr and start_year <= yr <= end_year:
                by_fy[yr] = r["val"]

        # 우선순위가 높은 태그가 이미 채운 연도는 덮어쓰지 않음
        for yr, val in by_fy.items():
            if yr not in merged:
                merged[yr] = val

        # 모든 요청 연도가 채워지면 조기 종료
        if all(yr in merged for yr in range(start_year, end_year + 1)):
            break

    return merged


def extract_edgar(
    ticker: str,
    start_year: int,
    end_year: int,
    log: Callable[[str], None],
) -> dict:
    cik, company_name = get_cik(ticker, log)

    log(f"  [{ticker}] XBRL 전체 재무 데이터 다운로드 중...")
    facts = _get(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json")
    log("    → 다운로드 완료")

    log(f"  [{ticker}] 연도별 데이터 추출 중 ({start_year}~{end_year})...")

    # 모든 키에 대해 연도별 값 추출
    all_keys = list(CONCEPTS.keys())
    year_data: dict[int, dict[str, Optional[float]]] = {
        yr: {} for yr in range(start_year, end_year + 1)
    }

    for key in all_keys:
        series = _extract_annual_series(facts, key, start_year, end_year)
        for yr, val in series.items():
            if yr in year_data:
                year_data[yr][key] = val

    # 유효 연도 = revenue 존재
    valid_years = sorted([yr for yr in year_data if year_data[yr].get("revenue")])
    if not valid_years:
        log(f"    ⚠ {ticker}: 유효 연도 없음")
        return {k: pd.DataFrame() for k in
                ["Income Statement", "Balance Sheet", "Cash Flow", "Metrics Raw"]}

    log(f"    → 유효 연도: {valid_years}")

    # Metrics Raw (기존 호환)
    metrics_raw = pd.DataFrame(
        {yr: year_data[yr] for yr in valid_years}
    ).T
    metrics_raw.index.name = "year"
    # 필요한 키만 남기기
    keep_cols = [c for c in ALL_METRIC_KEYS if c in metrics_raw.columns]
    metrics_raw = metrics_raw[keep_cols]

    return {
        "year_data":    year_data,
        "valid_years":  valid_years,
        "Metrics Raw":  metrics_raw,
        "_company_name": company_name,
        "_currency":    "USD",
    }
