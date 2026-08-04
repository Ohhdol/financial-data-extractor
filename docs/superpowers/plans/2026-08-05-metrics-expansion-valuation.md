# Financial Metrics Expansion + EV/EBITDA Valuation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Fix `calc_metrics()`'s existing stock/flow-mismatched ratios to use TTM in quarterly mode, add ten new metrics from already-extracted-but-unused fields, and add a minimal EV/EBITDA valuation multiple via a scoped-down price lookup.

**Architecture:** `financial_metrics.py` gains period-aware helpers (quarterly vs. annual index detection, trailing-4-quarter aggregation, same-quarter-prior-year lookup) that `calc_metrics()` uses uniformly — the same helper works for annual mode (returns the single period's value, no aggregation) and quarterly mode (sums trailing 4 quarters), so ROE/ROA/DIO/DSO/DPO/CCC are correct in both without branching logic scattered through the function. A new `modules/price_lookup.py` provides a minimal `yfinance`-based market-cap fetch, feeding EV/EBITDA into the Financial Metrics sheet's snapshot column (built in Plan 2 Task 2).

**Tech Stack:** Python, pandas, yfinance (existing dependency), pytest.

## Global Constraints

**REQUIRED CITATION — quote this verbatim wherever this plan's tasks touch the snapshot column, do not paraphrase from memory:**

> ADR 0024 (as updated): "The DataFrame passed to the generic table-writer gets one additional column beyond the historical FY/quarter columns, labeled with the snapshot date rather than a period... Only the EV/EBITDA (and market cap, if displayed) rows get a value in that column... If price lookup fails entirely for a company... the writer omits the snapshot column entirely for that company's workbook, rather than emitting an empty trailing column with nothing in it."

**REQUIRED CITATION — quote this verbatim wherever this plan's tasks decide whether a metric needs TTM, do not paraphrase from memory:**

> ADR 0019: "any ratio combining a balance-sheet stock figure with an income-statement/cash-flow flow figure uses TTM (trailing 4 quarters) for the flow side, in quarterly mode... Metrics that are flow-over-flow-same-period (margins, growth, interest coverage, FCF conversion, CapEx/R&D intensity) are unaffected... Stock-over-stock metrics (Debt Ratio, Current Ratio, Net Debt) are also unaffected."

- Scope boundary from ADR 0022: the price lookup is "just enough to compute EV/EBITDA... Not a price-history feature, not a general quote/lookup utility, not a replacement for the removed `yahoo_client.py`."
- This plan depends on Plan 2 (`write_period_sheet`'s snapshot-column parameters, `calc_metrics()` already wired into `build_excel`) and benefits from Plan 3 (quarterly `(year, quarter)` tuple period keys) but does not require Plan 3 to be merged first — the TTM helpers must work correctly today for annual-only data (where TTM degenerates to "just that period's value") so this plan's tests don't need Plan 3's quarterly extraction to exist.
- Do not modify `modules/yahoo_client.py` (deleted in Plan 1) or resurrect any multi-year price-history fetching.

---

### Task 1: Period-aware helpers — quarterly detection, trailing-4-quarter aggregation, YoY-prior-period lookup

**Files:**
- Modify: `modules/financial_metrics.py` (add helpers before `calc_metrics`)
- Test: `tests/test_financial_metrics_period_helpers.py`

**Interfaces:**
- Produces:
  ```python
  def is_quarterly_period(period) -> bool
  def prior_growth_period(period)
  def trailing_quarters(period, n: int = 4) -> list[tuple[int, int]]
  def ttm_value(metrics_raw: pd.DataFrame, period, key: str) -> Optional[float]
  ```

- [ ] **Step 1: Write the failing test**

```python
# tests/test_financial_metrics_period_helpers.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
from modules.financial_metrics import (
    is_quarterly_period, prior_growth_period, trailing_quarters, ttm_value,
)


def test_is_quarterly_period():
    assert is_quarterly_period((2024, 1)) is True
    assert is_quarterly_period(2024) is False


def test_prior_growth_period_annual_is_year_minus_one():
    assert prior_growth_period(2024) == 2023


def test_prior_growth_period_quarterly_is_same_quarter_prior_year():
    assert prior_growth_period((2024, 2)) == (2023, 2)


def test_trailing_quarters_within_same_year():
    assert trailing_quarters((2024, 4)) == [(2024, 1), (2024, 2), (2024, 3), (2024, 4)]


def test_trailing_quarters_spans_year_boundary():
    assert trailing_quarters((2024, 2)) == [(2023, 3), (2023, 4), (2024, 1), (2024, 2)]


def test_ttm_value_annual_mode_returns_single_period_value():
    df = pd.DataFrame({2023: {"net_income": 100.0}, 2024: {"net_income": 120.0}}).T
    df.index.name = "year"
    assert ttm_value(df, 2024, "net_income") == 120.0


def test_ttm_value_quarterly_mode_sums_trailing_four():
    df = pd.DataFrame({
        (2023, 3): {"net_income": 10.0}, (2023, 4): {"net_income": 15.0},
        (2024, 1): {"net_income": 20.0}, (2024, 2): {"net_income": 25.0},
    }).T
    assert ttm_value(df, (2024, 2), "net_income") == 70.0


def test_ttm_value_quarterly_mode_missing_quarter_returns_none():
    df = pd.DataFrame({
        (2024, 1): {"net_income": 20.0}, (2024, 2): {"net_income": 25.0},
    }).T
    # (2023,3) and (2023,4) are missing from the index entirely
    assert ttm_value(df, (2024, 2), "net_income") is None
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_financial_metrics_period_helpers.py -v`
Expected: FAIL with `ImportError` — none of these functions exist yet

- [ ] **Step 3: Write minimal implementation**

Add to `modules/financial_metrics.py`, before `calc_metrics`:

```python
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
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_financial_metrics_period_helpers.py -v`
Expected: PASS (8 passed)

- [ ] **Step 5: Commit**

```bash
git add modules/financial_metrics.py tests/test_financial_metrics_period_helpers.py
git commit -m "feat: add period-aware TTM and YoY-growth helpers to financial_metrics"
```

---

### Task 2: Fix existing metrics — period-aware growth, TTM for ROA/DIO/DSO/DPO/CCC, dedupe FCF label

**Files:**
- Modify: `modules/financial_metrics.py` (`calc_metrics`)
- Test: `tests/test_calc_metrics_ttm_fixes.py`

**Interfaces:**
- Consumes: `is_quarterly_period`, `prior_growth_period`, `ttm_value` (Task 1)
- Modifies: `calc_metrics(metrics_raw: pd.DataFrame) -> pd.DataFrame` — same signature, now correct for both annual (unchanged output) and quarterly (previously undefined/wrong) input

- [ ] **Step 1: Write the failing test**

```python
# tests/test_calc_metrics_ttm_fixes.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
from modules.financial_metrics import calc_metrics


def test_calc_metrics_annual_mode_unchanged_growth_and_roa():
    df = pd.DataFrame({
        2023: {"revenue": 1000.0, "net_income": 100.0, "total_assets": 2000.0},
        2024: {"revenue": 1100.0, "net_income": 120.0, "total_assets": 2200.0},
    }).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["매출성장률(%)", 2024] == 10.0
    assert result.loc["ROA(%)", 2024] == round(120.0 / 2200.0 * 100, 2)


def test_calc_metrics_dedupes_fcf_ratio_label():
    df = pd.DataFrame({2024: {"revenue": 1000.0, "operating_cashflow": 200.0, "capex": -50.0}}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert "FCF비율(%)" in result.index
    assert "잉여현금흐름비율(%)" not in result.index


def test_calc_metrics_quarterly_growth_is_yoy_same_quarter_not_qoq():
    df = pd.DataFrame({
        (2023, 2): {"revenue": 1000.0},
        (2024, 1): {"revenue": 1300.0},
        (2024, 2): {"revenue": 1100.0},
    }).T
    result = calc_metrics(df)
    # YoY: (2024,2) vs (2023,2) = (1100-1000)/1000 = 10%, NOT vs (2024,1) which would be QoQ
    assert result.loc["매출성장률(%)", (2024, 2)] == 10.0


def test_calc_metrics_quarterly_roa_uses_ttm_net_income():
    df = pd.DataFrame({
        (2023, 3): {"net_income": 10.0, "total_assets": 2000.0},
        (2023, 4): {"net_income": 15.0, "total_assets": 2050.0},
        (2024, 1): {"net_income": 20.0, "total_assets": 2100.0},
        (2024, 2): {"net_income": 25.0, "total_assets": 2200.0},
    }).T
    result = calc_metrics(df)
    ttm_ni = 10.0 + 15.0 + 20.0 + 25.0  # 70.0
    expected_roa = round(ttm_ni / 2200.0 * 100, 2)  # current period's total_assets, not TTM'd
    assert result.loc["ROA(%)", (2024, 2)] == expected_roa


def test_calc_metrics_quarterly_dio_uses_ttm_cogs_not_single_quarter():
    df = pd.DataFrame({
        (2023, 3): {"cogs": 100.0, "inventory": 50.0},
        (2023, 4): {"cogs": 110.0, "inventory": 55.0},
        (2024, 1): {"cogs": 120.0, "inventory": 60.0},
        (2024, 2): {"cogs": 130.0, "inventory": 65.0},
    }).T
    result = calc_metrics(df)
    ttm_cogs = 100.0 + 110.0 + 120.0 + 130.0  # 460.0
    expected_dio = round(65.0 / ttm_cogs * 365, 1)  # current period's inventory ÷ TTM cogs
    assert result.loc["DIO(일)", (2024, 2)] == expected_dio
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_calc_metrics_ttm_fixes.py -v`
Expected: FAIL — current `calc_metrics()` has the duplicate label, uses row-order-based prior lookup (wrong for quarterly), and doesn't use TTM for ROA/DIO/DSO/DPO/CCC

- [ ] **Step 3: Write minimal implementation**

Replace the body of `calc_metrics` in `modules/financial_metrics.py` (the whole function, lines 24-131) with:

```python
def calc_metrics(metrics_raw: pd.DataFrame) -> pd.DataFrame:
    if metrics_raw is None or metrics_raw.empty:
        return pd.DataFrame()

    results: dict = {}
    periods = sorted(metrics_raw.index.tolist())

    for period in periods:
        row = metrics_raw.loc[period]

        def g(key: str) -> Optional[float]:
            v = row.get(key)
            if v is None or (isinstance(v, float) and pd.isna(v)):
                return None
            return float(v)

        rev, cogs, sga = g("revenue"), g("cogs"), g("sga")
        op_in, ni = g("operating_income"), g("net_income")
        ar, ap, inv, ppe = g("accounts_receivable"), g("accounts_payable"), g("inventory"), g("ppe")
        ta, ocf = g("total_assets"), g("operating_cashflow")
        capex_raw = g("capex")
        capex = abs(capex_raw) if capex_raw is not None else None

        fcf: Optional[float] = (ocf - capex) if (ocf is not None and capex is not None) else ocf

        prior_period = prior_growth_period(period)
        prev_rev: Optional[float] = None
        if prior_period in metrics_raw.index:
            pv = metrics_raw.loc[prior_period].get("revenue")
            if pv is not None and not (isinstance(pv, float) and pd.isna(pv)):
                prev_rev = float(pv)

        d: dict = {}
        d["매출"] = rev
        d["매출원가"] = cogs
        d["판관비"] = sga
        d["영업이익"] = op_in
        d["당기순이익"] = ni
        d["매출채권"] = ar
        d["매입채무"] = ap
        d["재고자산"] = inv
        d["유형자산"] = ppe
        d["자산총계"] = ta
        d["FCF"] = fcf

        d["FCF비율(%)"] = _pct(_safe_div(fcf, rev))
        d["매출성장률(%)"] = _pct(_safe_div((rev - prev_rev) if rev and prev_rev else None, prev_rev))
        d["원가비율(%)"] = _pct(_safe_div(cogs, rev))
        d["판관비율(%)"] = _pct(_safe_div(sga, rev))
        d["영업이익률(%)"] = _pct(_safe_div(op_in, rev))

        ttm_cogs = ttm_value(metrics_raw, period, "cogs")
        ttm_rev = ttm_value(metrics_raw, period, "revenue")
        ttm_ni = ttm_value(metrics_raw, period, "net_income")

        d["DIO(일)"] = round(_safe_div(inv, ttm_cogs) * 365, 1) if inv and ttm_cogs else None
        d["DSO(일)"] = round(_safe_div(ar, ttm_rev) * 365, 1) if ar and ttm_rev else None
        d["DPO(일)"] = round(_safe_div(ap, ttm_cogs) * 365, 1) if ap and ttm_cogs else None
        if d["DIO(일)"] is not None and d["DSO(일)"] is not None and d["DPO(일)"] is not None:
            d["CCC(일)"] = round(d["DIO(일)"] + d["DSO(일)"] - d["DPO(일)"], 1)
        else:
            d["CCC(일)"] = None

        d["ROA(%)"] = _pct(_safe_div(ttm_ni, ta))
        d["유형자산활용율(%)"] = _pct(_safe_div(ppe, rev))

        results[period] = d

    out = pd.DataFrame(results)
    out.index.name = "지표"
    return out
```

Add the import at the top of `modules/financial_metrics.py`:
```python
from modules.financial_metrics import is_quarterly_period, prior_growth_period, ttm_value
```
Wait — this is a self-import; instead, since Task 1 added these functions to the same file, no import statement is needed (they're already in module scope). Skip this line.

Also delete the now-superseded `METRIC_GROUPS`/`CURRENCY_METRICS`/`PCT_METRICS`/`DAY_METRICS` dicts at the bottom of the file (lines 134-155) — they still reference `"잉여현금흐름비율(%)"` (now removed) and aren't consumed by `excel_builder.py` (which derives `fmt` from the metric-name string pattern, per Plan 2 Task 4). Confirm with `grep -rn "METRIC_GROUPS\|CURRENCY_METRICS\|PCT_METRICS\|DAY_METRICS" modules/ main.py` before deleting — if truly unreferenced, remove; if something references them, update instead of deleting.

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_calc_metrics_ttm_fixes.py -v`
Expected: PASS (5 passed)

Run also: `pytest tests/ -v` (full suite, confirms Plan 2's `test_build_excel_metrics.py` still passes with this rewritten `calc_metrics`)
Expected: all PASS

- [ ] **Step 5: Commit**

```bash
git add modules/financial_metrics.py tests/test_calc_metrics_ttm_fixes.py
git commit -m "fix: make calc_metrics period-aware — YoY growth basis, TTM for ROA/DIO/DSO/DPO/CCC"
```

---

### Task 3: Add the ten new metrics (ADR 0021)

**Files:**
- Modify: `modules/financial_metrics.py` (`calc_metrics`)
- Test: `tests/test_calc_metrics_new_metrics.py`

**Interfaces:**
- Produces: also exposes `calc_ttm_ebitda(metrics_raw: pd.DataFrame, period) -> Optional[float]` for Task 7's price-lookup wiring to consume

- [ ] **Step 1: Write the failing test**

```python
# tests/test_calc_metrics_new_metrics.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pandas as pd
from modules.financial_metrics import calc_metrics, calc_ttm_ebitda


def _annual_row():
    return {
        "revenue": 1000.0, "cogs": 600.0, "gross_profit": 400.0, "sga": 150.0,
        "operating_income": 200.0, "net_income": 150.0,
        "stockholders_equity": 800.0, "total_liabilities": 500.0,
        "current_assets": 600.0, "current_liabilities": 300.0,
        "long_term_debt": 200.0, "short_term_debt": 50.0, "cash": 100.0,
        "interest_expense": 20.0, "dda": 80.0, "rd_expense": 40.0, "capex": -60.0,
    }


def test_calc_metrics_gross_margin_uses_reported_gross_profit():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["매출총이익률(%)", 2024] == round(400.0 / 1000.0 * 100, 2)


def test_calc_metrics_gross_margin_falls_back_to_revenue_minus_cogs():
    row = _annual_row()
    del row["gross_profit"]
    df = pd.DataFrame({2024: row}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["매출총이익률(%)", 2024] == round((1000.0 - 600.0) / 1000.0 * 100, 2)


def test_calc_metrics_net_margin():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["순이익률(%)", 2024] == round(150.0 / 1000.0 * 100, 2)


def test_calc_metrics_ebitda_and_margin():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["EBITDA", 2024] == 200.0 + 80.0
    assert result.loc["EBITDA마진(%)", 2024] == round((200.0 + 80.0) / 1000.0 * 100, 2)


def test_calc_metrics_roe_uses_ttm_net_income_over_current_equity():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["ROE(%)", 2024] == round(150.0 / 800.0 * 100, 2)


def test_calc_metrics_debt_ratio_and_current_ratio_no_ttm():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["부채비율(%)", 2024] == round(500.0 / 800.0 * 100, 2)
    assert result.loc["유동비율(%)", 2024] == round(600.0 / 300.0 * 100, 2)


def test_calc_metrics_interest_coverage_capex_rd_intensity():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["이자보상배율(x)", 2024] == round(200.0 / 20.0, 2)
    assert result.loc["CapEx집약도(%)", 2024] == round(60.0 / 1000.0 * 100, 2)
    assert result.loc["R&D집약도(%)", 2024] == round(40.0 / 1000.0 * 100, 2)


def test_calc_metrics_net_debt_no_ttm():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    result = calc_metrics(df)
    assert result.loc["순차입금", 2024] == (200.0 + 50.0) - 100.0


def test_calc_ttm_ebitda_annual_mode_returns_single_period():
    df = pd.DataFrame({2024: _annual_row()}).T
    df.index.name = "year"
    assert calc_ttm_ebitda(df, 2024) == 280.0


def test_calc_ttm_ebitda_quarterly_mode_sums_trailing_four():
    rows = {
        (2023, 3): {"operating_income": 40.0, "dda": 15.0},
        (2023, 4): {"operating_income": 45.0, "dda": 16.0},
        (2024, 1): {"operating_income": 50.0, "dda": 17.0},
        (2024, 2): {"operating_income": 55.0, "dda": 18.0},
    }
    df = pd.DataFrame(rows).T
    result = calc_ttm_ebitda(df, (2024, 2))
    expected = (40.0 + 15.0) + (45.0 + 16.0) + (50.0 + 17.0) + (55.0 + 18.0)
    assert result == expected
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_calc_metrics_new_metrics.py -v`
Expected: FAIL — none of these new metric rows or `calc_ttm_ebitda` exist yet

- [ ] **Step 3: Write minimal implementation**

Add to the `calc_metrics` loop body in `modules/financial_metrics.py` (inside the `for period in periods:` loop, after the existing `d["ROA(%)"]`/`유형자산활용율(%)` lines, before `results[period] = d`):

```python
        gross_profit = g("gross_profit")
        if gross_profit is None and rev is not None and cogs is not None:
            gross_profit = rev - cogs
        d["매출총이익률(%)"] = _pct(_safe_div(gross_profit, rev))
        d["순이익률(%)"] = _pct(_safe_div(ni, rev))

        dda = g("dda")
        ebitda = (op_in + dda) if (op_in is not None and dda is not None) else None
        d["EBITDA"] = ebitda
        d["EBITDA마진(%)"] = _pct(_safe_div(ebitda, rev))

        stockholders_equity = g("stockholders_equity")
        d["ROE(%)"] = _pct(_safe_div(ttm_ni, stockholders_equity))

        total_liabilities = g("total_liabilities")
        d["부채비율(%)"] = _pct(_safe_div(total_liabilities, stockholders_equity))

        current_assets = g("current_assets")
        current_liabilities = g("current_liabilities")
        d["유동비율(%)"] = _pct(_safe_div(current_assets, current_liabilities))

        interest_expense = g("interest_expense")
        ratio = _safe_div(op_in, interest_expense)
        d["이자보상배율(x)"] = round(ratio, 2) if ratio is not None else None

        d["CapEx집약도(%)"] = _pct(_safe_div(capex, rev))

        rd_expense = g("rd_expense")
        d["R&D집약도(%)"] = _pct(_safe_div(rd_expense, rev))

        long_term_debt = g("long_term_debt")
        short_term_debt = g("short_term_debt")
        cash = g("cash")
        if long_term_debt is not None or short_term_debt is not None:
            d["순차입금"] = (long_term_debt or 0) + (short_term_debt or 0) - (cash or 0)
        else:
            d["순차입금"] = None
```

Add the standalone `calc_ttm_ebitda` function after `calc_metrics`:

```python
def calc_ttm_ebitda(metrics_raw: pd.DataFrame, period) -> Optional[float]:
    """TTM EBITDA = TTM operating_income + TTM dda. Annual mode: that period's
    own EBITDA (ttm_value degenerates to single-period lookup). Used by the
    minimal price lookup (ADR 0022) for EV/EBITDA — kept separate from
    calc_metrics()'s per-period EBITDA row, which stays single-quarter for
    display (like FCF), not TTM."""
    op_in = ttm_value(metrics_raw, period, "operating_income")
    dda = ttm_value(metrics_raw, period, "dda")
    if op_in is None or dda is None:
        return None
    return op_in + dda
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_calc_metrics_new_metrics.py -v`
Expected: PASS (9 passed)

Run also: `pytest tests/ -v` (full suite)
Expected: all PASS

- [ ] **Step 5: Commit**

```bash
git add modules/financial_metrics.py tests/test_calc_metrics_new_metrics.py
git commit -m "feat: add ten new Financial Metrics per ADR 0021, expose calc_ttm_ebitda"
```

---

### Task 4: Update `excel_builder.py`'s metric row formatting for the new metrics' fmt types

**Files:**
- Modify: `modules/excel_builder.py` (the `fmt` inference in the Financial Metrics block from Plan 2 Task 4)
- Test: `tests/test_build_excel_metrics.py` (extend)

**Interfaces:** No new interfaces — this task fixes the `fmt` string derived per metric row so `이자보상배율(x)` and `EBITDA`/`순차입금` (absolute KRW values, not percentages) render with the right number format.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_build_excel_metrics.py (append)

def test_build_excel_interest_coverage_uses_ratio_format_not_pct():
    from openpyxl import load_workbook
    from modules.excel_builder import build_excel
    import tempfile, os as _os

    year_data = {2024: {"revenue": 1000.0, "operating_income": 200.0,
                         "interest_expense": 20.0, "net_income": 150.0,
                         "total_assets": 2000.0}}
    with tempfile.TemporaryDirectory() as tmp:
        path = build_excel(
            output_path=_os.path.join(tmp, "out.xlsx"), company="테스트", region="K",
            currency_original="KRW", year_data=year_data, valid_years=[2024],
            raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        )
        wb = load_workbook(path)
        ws = wb["Financial Metrics"]
        row_labels = {ws.cell(row=r, column=1).value: r for r in range(1, ws.max_row + 1)}
        r = row_labels["이자보상배율(x)"]
        assert "%" not in ws.cell(row=r, column=2).number_format
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_build_excel_metrics.py::test_build_excel_interest_coverage_uses_ratio_format_not_pct -v`
Expected: FAIL — Plan 2 Task 4's `fmt = "pct" if "(%)" in metric_name else "day" if "(일)" in metric_name else "krw"` inference doesn't know about `(x)` suffix, falls through to `"krw"` (still not `"pct"`, so this specific assertion might actually already pass — the real risk is `이자보상배율(x)` silently rendering as `"krw"` format, i.e. `#,##0`, on a ratio like `10.0`, which reads oddly but isn't `%`). Re-check: this test asserts absence of `%`, which may already hold. The meaningful fix is Step 3's format correction — extend the test if needed to assert `number_format` is the ratio format specifically.

Adjust the test assertion to be precise:
```python
        assert ws.cell(row=r, column=2).number_format == "0.0x"
```
Re-run — this stricter assertion should now FAIL against the current `"krw"` fallback.

- [ ] **Step 3: Write minimal implementation**

In `modules/excel_builder.py`, in the Financial Metrics block (from Plan 2 Task 4), update the `fmt` inference line:

```python
    for metric_name in metrics_df.index:
        if "(%)" in metric_name:
            fmt = "pct"
        elif "(일)" in metric_name:
            fmt = "day"
        elif "(x)" in metric_name:
            fmt = "ratio"
        else:
            fmt = "krw"
        metrics_row_defs.append((metric_name, metric_name, "data", fmt))
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_build_excel_metrics.py -v`
Expected: PASS (all, including the new one)

- [ ] **Step 5: Commit**

```bash
git add modules/excel_builder.py tests/test_build_excel_metrics.py
git commit -m "fix: use ratio number format for interest-coverage-style (x) metrics"
```

---

### Task 5: Minimal price lookup module (ADR 0022)

**Files:**
- Create: `modules/price_lookup.py`
- Test: `tests/test_price_lookup.py`

**Interfaces:**
- Produces:
  ```python
  def resolve_kr_price(stock_code: str) -> Optional[dict]   # {"price", "shares_outstanding", "ticker"}
  def resolve_us_price(ticker: str) -> Optional[dict]
  def get_market_cap(region: str, identifier: str) -> Optional[dict]
  ```

- [ ] **Step 1: Write the failing test**

```python
# tests/test_price_lookup.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from unittest.mock import MagicMock
import modules.price_lookup as price_lookup


def _fake_ticker(fast_info_dict):
    m = MagicMock()
    m.fast_info = fast_info_dict
    return m


def test_resolve_kr_price_tries_ks_first(monkeypatch):
    calls = []

    def fake_ticker_ctor(ticker_str):
        calls.append(ticker_str)
        return _fake_ticker({"lastPrice": 70000.0, "shares": 5_969_782_550})

    monkeypatch.setattr(price_lookup.yf, "Ticker", fake_ticker_ctor)
    result = price_lookup.resolve_kr_price("005930")
    assert calls[0] == "005930.KS"
    assert result["price"] == 70000.0
    assert result["ticker"] == "005930.KS"


def test_resolve_kr_price_falls_back_to_kq_when_ks_has_no_data(monkeypatch):
    calls = []

    def fake_ticker_ctor(ticker_str):
        calls.append(ticker_str)
        if ticker_str.endswith(".KS"):
            return _fake_ticker({})  # no price data
        return _fake_ticker({"lastPrice": 15000.0, "shares": 10_000_000})

    monkeypatch.setattr(price_lookup.yf, "Ticker", fake_ticker_ctor)
    result = price_lookup.resolve_kr_price("999999")
    assert calls == ["999999.KS", "999999.KQ"]
    assert result["ticker"] == "999999.KQ"


def test_resolve_kr_price_returns_none_when_both_fail(monkeypatch):
    monkeypatch.setattr(price_lookup.yf, "Ticker", lambda t: _fake_ticker({}))
    assert price_lookup.resolve_kr_price("000000") is None


def test_resolve_us_price(monkeypatch):
    monkeypatch.setattr(price_lookup.yf, "Ticker",
                         lambda t: _fake_ticker({"lastPrice": 190.0, "shares": 15_000_000_000}))
    result = price_lookup.resolve_us_price("AAPL")
    assert result["price"] == 190.0


def test_get_market_cap_dispatches_by_region(monkeypatch):
    monkeypatch.setattr(price_lookup.yf, "Ticker",
                         lambda t: _fake_ticker({"lastPrice": 100.0, "shares": 1000.0}))
    kr = price_lookup.get_market_cap("K", "005930")
    us = price_lookup.get_market_cap("U", "AAPL")
    assert kr is not None and us is not None


def test_get_market_cap_exception_returns_none(monkeypatch):
    def raising_ticker(t):
        raise RuntimeError("network error")
    monkeypatch.setattr(price_lookup.yf, "Ticker", raising_ticker)
    assert price_lookup.get_market_cap("K", "005930") is None
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_price_lookup.py -v`
Expected: FAIL — `modules/price_lookup.py` doesn't exist yet

- [ ] **Step 3: Write minimal implementation**

Create `modules/price_lookup.py`:

```python
"""
Minimal price lookup — just enough to compute EV/EBITDA (ADR 0022).
Not a price-history feature. Not a general quote utility.
"""
from __future__ import annotations

from typing import Optional

import yfinance as yf


def _fetch(ticker_str: str) -> Optional[dict]:
    try:
        fast = yf.Ticker(ticker_str).fast_info
        price = fast.get("lastPrice") or fast.get("last_price")
        shares = fast.get("shares") or fast.get("sharesOutstanding")
        if price and shares:
            return {"price": float(price), "shares_outstanding": float(shares),
                    "ticker": ticker_str}
    except Exception:
        pass
    return None


def resolve_kr_price(stock_code: str) -> Optional[dict]:
    """Try KOSPI (.KS) first, fall back to KOSDAQ (.KQ). No static exchange
    reference table — companies occasionally migrate exchanges (ADR 0022)."""
    result = _fetch(f"{stock_code}.KS")
    if result is not None:
        return result
    return _fetch(f"{stock_code}.KQ")


def resolve_us_price(ticker: str) -> Optional[dict]:
    return _fetch(ticker)


def get_market_cap(region: str, identifier: str) -> Optional[dict]:
    """region: 'K' (DART stock_code) or 'U' (EDGAR ticker, already yfinance-compatible)."""
    try:
        if region == "K":
            return resolve_kr_price(identifier)
        return resolve_us_price(identifier)
    except Exception:
        return None
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_price_lookup.py -v`
Expected: PASS (6 passed)

- [ ] **Step 5: Commit**

```bash
git add modules/price_lookup.py tests/test_price_lookup.py
git commit -m "feat: add minimal price lookup module for EV/EBITDA (ADR 0022)"
```

---

### Task 6: `fetch_stock_codes()` — resolve a DART corp_code's KRX stock_code

**Files:**
- Modify: `modules/dart_client.py` (add new function)
- Test: `tests/test_fetch_stock_codes.py`

**Interfaces:**
- Produces: `fetch_stock_codes(api_key: str, corp_codes: set[str], log: Callable) -> dict[str, str]`

Note: kept as a separate function from `fetch_corp_list` (not merged into it) — `fetch_corp_list`'s existing `dict[name, code]` return shape is depended on by `main.py`/`search_company` today; changing that shape would ripple through the working extraction flow for no benefit to this plan's narrow need (one company's stock_code for ticker construction). The cost is a second `corpCode.xml` download when price lookup runs in the same session as a normal extraction — acceptable, occurs at most once per app session.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_fetch_stock_codes.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import io
import zipfile
from unittest.mock import MagicMock
import modules.dart_client as dart_client


def _fake_corpcode_xml_zip():
    xml = b"""<result>
      <list><corp_code>00126380</corp_code><corp_name>\xec\x82\xbc\xec\x84\xb1\xec\xa0\x84\xec\x9e\x90</corp_name><stock_code>005930</stock_code></list>
      <list><corp_code>00164779</corp_code><corp_name>\xec\x9d\xb4\xea\xb1\xb4\xed\x9d\xa5\xec\x82\xb0\xec\x97\x85</corp_name><stock_code></stock_code></list>
    </result>"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("CORPCODE.xml", xml)
    return buf.getvalue()


def test_fetch_stock_codes_returns_only_requested_and_only_nonempty(monkeypatch):
    fake_response = MagicMock()
    fake_response.content = _fake_corpcode_xml_zip()
    fake_response.raise_for_status = lambda: None
    monkeypatch.setattr(dart_client.requests, "get", lambda *a, **k: fake_response)

    result = dart_client.fetch_stock_codes(
        "fake-key", {"00126380", "00164779"}, log=lambda *a, **k: None)
    assert result == {"00126380": "005930"}  # second entry excluded — empty stock_code
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_fetch_stock_codes.py -v`
Expected: FAIL — `fetch_stock_codes` doesn't exist yet

- [ ] **Step 3: Write minimal implementation**

Add to `modules/dart_client.py`, after `fetch_corp_list`:

```python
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
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_fetch_stock_codes.py -v`
Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add modules/dart_client.py tests/test_fetch_stock_codes.py
git commit -m "feat: add fetch_stock_codes for DART ticker resolution"
```

---

### Task 7: Wire EV/EBITDA into `build_excel`'s snapshot column

**Files:**
- Modify: `modules/excel_builder.py` (`build_excel`, Financial Metrics block)
- Test: `tests/test_build_excel_ev_ebitda.py`

**Interfaces:**
- Consumes: `calc_ttm_ebitda` (Task 3), `modules.price_lookup.get_market_cap` (Task 5)
- Modifies: `build_excel(..., price_lookup_identifier: Optional[str] = None)` — new optional parameter; `None` means "don't attempt price lookup" (used by tests that don't care about valuation)

- [ ] **Step 1: Write the failing test**

```python
# tests/test_build_excel_ev_ebitda.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from unittest.mock import MagicMock
from openpyxl import load_workbook
import modules.excel_builder as excel_builder


def test_build_excel_adds_snapshot_column_when_price_lookup_succeeds(monkeypatch, tmp_path):
    monkeypatch.setattr(
        excel_builder.price_lookup, "get_market_cap",
        lambda region, identifier: {"price": 100.0, "shares_outstanding": 1000.0, "ticker": "X"},
    )
    year_data = {2024: {"revenue": 1000.0, "operating_income": 200.0, "dda": 50.0,
                         "long_term_debt": 100.0, "short_term_debt": 20.0, "cash": 30.0}}
    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier="005930",
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    header_row = [c.value for c in ws[2]]
    assert any(h and "시가총액" in str(h) for h in header_row)


def test_build_excel_omits_snapshot_column_when_price_lookup_fails(monkeypatch, tmp_path):
    monkeypatch.setattr(excel_builder.price_lookup, "get_market_cap",
                         lambda region, identifier: None)
    year_data = {2024: {"revenue": 1000.0}}
    path = excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier="005930",
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    header_row = [c.value for c in ws[2]]
    assert not any(h and "시가총액" in str(h) for h in header_row)


def test_build_excel_no_price_lookup_attempted_when_identifier_is_none(monkeypatch, tmp_path):
    called = []
    monkeypatch.setattr(excel_builder.price_lookup, "get_market_cap",
                         lambda region, identifier: called.append(1) or None)
    year_data = {2024: {"revenue": 1000.0}}
    excel_builder.build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2024],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        price_lookup_identifier=None,
    )
    assert called == []
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_build_excel_ev_ebitda.py -v`
Expected: FAIL — `build_excel` doesn't accept `price_lookup_identifier`, `excel_builder.price_lookup` isn't imported

- [ ] **Step 3: Write minimal implementation**

In `modules/excel_builder.py`, add the import at the top:
```python
from modules import price_lookup
```

Add `price_lookup_identifier: Optional[str] = None` to `build_excel`'s signature (alongside the `quarterly_data`/`quarterly_periods` params from Plan 3 Task 4).

In the Financial Metrics block (from Plan 2 Task 4 / Plan 3 Task 4), after `metrics_df = calc_metrics(metrics_raw)` and before the `write_period_sheet(...)` call, add:

```python
    snapshot_label = None
    snapshot_values = None
    if price_lookup_identifier is not None:
        market_cap_data = price_lookup.get_market_cap(region, price_lookup_identifier)
        if market_cap_data is not None:
            latest_period = period_labels[-1] if period_labels else None
            latest_key = list(period_data.keys())[-1] if period_data else None
            # Use the same period key type build_excel already computed for
            # period_data/metrics_raw (int year, or (year,quarter) tuple).
            latest_index_key = (valid_years[-1] if not is_quarterly
                                 else quarterly_periods[-1])
            ttm_ebitda = calc_ttm_ebitda(metrics_raw, latest_index_key)
            market_cap = market_cap_data["price"] * market_cap_data["shares_outstanding"]
            net_debt_row = metrics_df.loc["순차입금"] if "순차입금" in metrics_df.index else None
            net_debt = float(net_debt_row.get(latest_index_key)) \
                if net_debt_row is not None and net_debt_row.get(latest_index_key) is not None else None
            if ttm_ebitda and net_debt is not None:
                ev = (market_cap / UNIT_DIVISOR) + net_debt  # market_cap converted to KRW millions
                ev_ebitda = ev / ttm_ebitda if ttm_ebitda else None
                snapshot_label = f"시가총액 산정일: {extracted_at[:10]}"
                snapshot_values = {"ev_ebitda_snapshot": round(ev_ebitda, 2)} if ev_ebitda else None

    if snapshot_values:
        metrics_row_defs.append(("ev_ebitda_snapshot", "EV/EBITDA", "data", "ratio"))
```

Update the `write_period_sheet` call in the Financial Metrics block to pass the snapshot params:
```python
    write_period_sheet(ws_m, "Financial Metrics", company, period_labels,
                        metrics_row_defs, metrics_values, extracted_at,
                        snapshot_label=snapshot_label, snapshot_values=snapshot_values)
```

Note: this task assumes `metrics_raw`'s index uses the same key type (`int` year or `(year,quarter)` tuple) that `period_data`/`period_labels` were built from — already established by Plan 3 Task 4's generalization. `is_quarterly` and `quarterly_periods` are already in scope from that same `build_excel` function body.

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_build_excel_ev_ebitda.py -v`
Expected: PASS (3 passed)

Run also: `pytest tests/ -v` (full suite)
Expected: all PASS

- [ ] **Step 5: Commit**

```bash
git add modules/excel_builder.py tests/test_build_excel_ev_ebitda.py
git commit -m "feat: wire EV/EBITDA into Financial Metrics snapshot column"
```

---

### Task 8: Wire price lookup identifier through `main.py`

**Files:**
- Modify: `main.py` (`_run`, DART branch; new EDGAR ticker passthrough)
- Test: `tests/test_main_price_lookup_wiring.py`

**Interfaces:**
- Consumes: `fetch_stock_codes` (Task 6)

- [ ] **Step 1: Write the failing test**

```python
# tests/test_main_price_lookup_wiring.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main


def test_run_passes_stock_code_as_price_lookup_identifier(monkeypatch, tmp_path):
    captured = {}

    monkeypatch.setattr(main, "fetch_corp_list", lambda key, log: {"삼성전자": "00126380"})
    monkeypatch.setattr(main, "search_company", lambda cm, name: [("삼성전자", "00126380")])
    monkeypatch.setattr(main, "extract_dart", lambda *a, **k: {
        "year_data": {2024: {"revenue": 1000.0}}, "valid_years": [2024], "raw_by_year": {}})
    monkeypatch.setattr(main, "fetch_stock_codes",
                         lambda key, codes, log: {"00126380": "005930"})

    def fake_build_excel(**kwargs):
        captured.update(kwargs)
        return kwargs["output_path"]

    monkeypatch.setattr(main, "build_excel", fake_build_excel)

    app = main.App()
    try:
        app._run("삼성전자", "K", "test-key", 2024, 2024, str(tmp_path))
        assert captured.get("price_lookup_identifier") == "005930"
    finally:
        app.destroy()
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_main_price_lookup_wiring.py -v`
Expected: FAIL — `main` doesn't import `fetch_stock_codes`, `_run` doesn't pass `price_lookup_identifier`

- [ ] **Step 3: Write minimal implementation**

In `main.py`, update the DART import line to also bring in `fetch_stock_codes`:
```python
from modules.dart_client   import fetch_corp_list, search_company, extract_dart, extract_dart_quarterly, format_quarter_label, fetch_stock_codes
```

In `main.py`'s `_run`, in the DART branch (`if region == "K":`), after `corp_code` is resolved (after the company-selector logic, where `company_name, corp_code` are set), add:

```python
            stock_codes = fetch_stock_codes(dart_key, {corp_code}, self._log)
            price_lookup_identifier = stock_codes.get(corp_code)
```

For the EDGAR branch (`elif region == "U":`), add:
```python
            price_lookup_identifier = name.strip().upper()  # EDGAR ticker, already yfinance-compatible
```

Update the `build_excel(...)` call (main.py:756-767) to pass:
```python
                price_lookup_identifier = price_lookup_identifier,
```
(Set `price_lookup_identifier = None` as a default before the region branches, in case neither branch runs — defensive, matches the existing pattern for `raw_by_year`.)

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_main_price_lookup_wiring.py -v`
Expected: PASS

Run also: `pytest tests/ -v` (full suite)
Expected: all PASS

- [ ] **Step 5: Commit**

```bash
git add main.py tests/test_main_price_lookup_wiring.py
git commit -m "feat: wire stock_code/ticker price lookup identifier through main.py"
```

---

## Self-Review Notes

- **Spec coverage**: ADR 0019 (TTM generalization) → Tasks 1-3. ADR 0021 (10 new metrics + dedupe) → Tasks 2-4. ADR 0022 (minimal price lookup, .KS/.KQ fallback, graceful None) → Tasks 5-6, 8. ADR 0024 (snapshot column wiring, omit-when-empty) → Task 7.
- **Placeholder scan**: no TBDs.
- **Type consistency**: `period` used consistently as either `int` or `(int,int)` across `financial_metrics.py`'s new helpers and `calc_metrics`/`calc_ttm_ebitda`. `price_lookup_identifier: Optional[str]` consistent from `main.py` through `build_excel` to `price_lookup.get_market_cap`.
- **Cross-plan dependency note**: Task 7 assumes Plan 3 Task 4's `build_excel` generalization (`period_data`, `is_quarterly`, `quarterly_periods` in scope) — if Plan 3 hasn't landed yet when this plan is executed, Task 7 needs `is_quarterly`/`quarterly_periods` to default to the annual-only shape (`is_quarterly = False`, `quarterly_periods = None`, using `valid_years` directly), which is already `build_excel`'s existing default per Plan 2. No code change needed for this to degrade gracefully — noted for the implementer's awareness.
