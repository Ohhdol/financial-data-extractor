# Quarterly Financial Lookup (DART Only) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Let the analyst request DART financial data by quarter range (e.g. FY2023Q2 → FY2024Q3), showing standalone (not YTD-cumulative) quarter figures on flow statements while balance-sheet figures stay as-disclosed snapshots.

**Architecture:** DART's quarterly report codes (11013/11012/11014/11011) return year-to-date cumulative figures. A new `extract_dart_quarterly()` fetches the current and prior cumulative reports per requested quarter and subtracts them — but only for Income Statement/Cash Flow (flow) accounts; Balance Sheet (snapshot) accounts use the current cumulative report's value directly, never subtracted. The GUI gains a period-type dropdown (연간/분기), gated to DART only. Excel column/filename labels use `FY2024Q1` format, reusing Plan 2's `write_period_sheet` unchanged.

**Tech Stack:** Python, pandas, requests (existing), pytest.

## Global Constraints

**REQUIRED CITATION — quote this verbatim wherever this plan's tasks touch column headers or `write_period_sheet`, do not paraphrase from memory:**

> ADR 0018: "The generic table-writer takes column headers as pre-formatted, opaque display strings — it does not know or care whether a given period is annual or quarterly. Period-label formatting (`FY2020` vs. `FY2024Q1`) happens upstream, in whichever layer builds the DataFrame passed to the writer."

- Quarterly mode is **DART only** (ADR 0009). The GUI must not offer 분기 mode when region = EDGAR.
- Standalone-vs-cumulative subtraction (ADR 0004) applies **only to flow accounts** (Income Statement, Cash Flow). Balance Sheet accounts must never be subtracted between periods.
- This plan does **not** make the Financial Metrics sheet fully correct in quarterly mode — YoY-same-quarter growth (ADR 0010) and TTM-based ratios (ADR 0011/0019) are Plan 4's responsibility, since they require `calc_metrics()` rework that Plan 4 also needs for the new metrics (ADR 0021). This plan only needs quarterly IS/BS/CF sheets and GUI wiring to be correct; the Financial Metrics sheet may show incorrect quarterly growth/ratios until Plan 4 lands (acceptable since both plans merge into one branch/PR, ADR 0017).
- Do not modify `modules/edgar_client.py` — EDGAR stays annual-only.

---

### Task 1: Pure logic — quarter range generation, report-code mapping, cumulative-to-standalone subtraction

**Files:**
- Modify: `modules/dart_client.py` (add new functions near the top, after `REPRT_CODE`)
- Test: `tests/test_dart_quarterly_logic.py`

**Interfaces:**
- Produces:
  ```python
  def generate_quarter_range(start_year: int, start_q: int, end_year: int, end_q: int) -> list[tuple[int, int]]
  def cumulative_reprt_code(quarter: int) -> str
  def prior_cumulative_quarter(year: int, quarter: int) -> Optional[tuple[int, int]]
  def standalone_value(current: Optional[float], prior: Optional[float], needs_subtraction: bool) -> Optional[float]
  def format_quarter_label(year: int, quarter: int) -> str
  ```

- [ ] **Step 1: Write the failing test**

```python
# tests/test_dart_quarterly_logic.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from modules.dart_client import (
    generate_quarter_range, cumulative_reprt_code, prior_cumulative_quarter,
    standalone_value, format_quarter_label,
)


def test_generate_quarter_range_single_year():
    assert generate_quarter_range(2023, 1, 2023, 4) == [
        (2023, 1), (2023, 2), (2023, 3), (2023, 4)
    ]


def test_generate_quarter_range_spans_years():
    assert generate_quarter_range(2023, 3, 2024, 2) == [
        (2023, 3), (2023, 4), (2024, 1), (2024, 2)
    ]


def test_generate_quarter_range_single_quarter():
    assert generate_quarter_range(2024, 1, 2024, 1) == [(2024, 1)]


def test_cumulative_reprt_code_mapping():
    assert cumulative_reprt_code(1) == "11013"
    assert cumulative_reprt_code(2) == "11012"
    assert cumulative_reprt_code(3) == "11014"
    assert cumulative_reprt_code(4) == "11011"


def test_prior_cumulative_quarter_q1_has_no_prior():
    assert prior_cumulative_quarter(2024, 1) is None


def test_prior_cumulative_quarter_q2_q3_q4():
    assert prior_cumulative_quarter(2024, 2) == (2024, 1)
    assert prior_cumulative_quarter(2024, 3) == (2024, 2)
    assert prior_cumulative_quarter(2024, 4) == (2024, 3)


def test_standalone_value_q1_no_subtraction():
    assert standalone_value(current=100.0, prior=None, needs_subtraction=False) == 100.0


def test_standalone_value_subtracts_when_needed():
    assert standalone_value(current=180.0, prior=100.0, needs_subtraction=True) == 80.0


def test_standalone_value_missing_data_returns_none():
    assert standalone_value(current=None, prior=100.0, needs_subtraction=True) is None
    assert standalone_value(current=180.0, prior=None, needs_subtraction=True) is None


def test_format_quarter_label():
    assert format_quarter_label(2024, 1) == "FY2024Q1"
    assert format_quarter_label(2023, 4) == "FY2023Q4"
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_dart_quarterly_logic.py -v`
Expected: FAIL with `ImportError` — none of these functions exist yet

- [ ] **Step 3: Write minimal implementation**

Add to `modules/dart_client.py`, after the `REPRT_CODE = "11011"` line:

```python
QUARTER_REPRT_CODE = {1: "11013", 2: "11012", 3: "11014", 4: "11011"}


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
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_dart_quarterly_logic.py -v`
Expected: PASS (11 passed)

- [ ] **Step 5: Commit**

```bash
git add modules/dart_client.py tests/test_dart_quarterly_logic.py
git commit -m "feat: add quarter-range and cumulative-to-standalone subtraction logic"
```

---

### Task 2: Flow-vs-snapshot account classification

**Files:**
- Modify: `modules/dart_client.py` (add a module-level classification dict)
- Test: `tests/test_dart_quarterly_logic.py` (extend)

**Interfaces:**
- Produces: `STATEMENT_TYPE_FOR_KEY: dict[str, str]` (values in `{"IS", "BS", "CF"}`), `needs_quarterly_subtraction(key: str) -> bool`

- [ ] **Step 1: Write the failing test**

```python
# tests/test_dart_quarterly_logic.py (append)
from modules.dart_client import STATEMENT_TYPE_FOR_KEY, needs_quarterly_subtraction


def test_statement_type_classification_matches_known_keys():
    assert STATEMENT_TYPE_FOR_KEY["revenue"] == "IS"
    assert STATEMENT_TYPE_FOR_KEY["total_assets"] == "BS"
    assert STATEMENT_TYPE_FOR_KEY["operating_cashflow"] == "CF"
    assert STATEMENT_TYPE_FOR_KEY["stockholders_equity"] == "BS"


def test_needs_quarterly_subtraction_true_for_flow_accounts():
    assert needs_quarterly_subtraction("revenue") is True       # IS
    assert needs_quarterly_subtraction("operating_cashflow") is True  # CF
    assert needs_quarterly_subtraction("dda") is True            # CF


def test_needs_quarterly_subtraction_false_for_snapshot_accounts():
    assert needs_quarterly_subtraction("total_assets") is False       # BS
    assert needs_quarterly_subtraction("stockholders_equity") is False  # BS
    assert needs_quarterly_subtraction("current_liabilities") is False  # BS
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_dart_quarterly_logic.py -v`
Expected: FAIL — `STATEMENT_TYPE_FOR_KEY`/`needs_quarterly_subtraction` don't exist yet

- [ ] **Step 3: Write minimal implementation**

Add to `modules/dart_client.py`, after `QUARTER_REPRT_CODE`. This mirrors the existing `STMT_FOR` dict inside `extract_dart` (lines 278-321) as a static, module-level classification — same key groupings, declared as plain "IS"/"BS"/"CF" strings instead of local list references:

```python
STATEMENT_TYPE_FOR_KEY: dict[str, str] = {
    "revenue": "IS", "cogs": "IS", "gross_profit": "IS", "sga": "IS",
    "operating_income": "IS", "net_income": "IS", "interest_income": "IS",
    "pretax_income": "IS", "rd_expense": "IS", "interest_expense": "IS",
    "income_tax": "IS", "eps_basic": "IS", "eps_diluted": "IS",
    "accounts_receivable": "BS", "accounts_payable": "BS", "inventory": "BS",
    "ppe": "BS", "total_assets": "BS", "total_liabilities": "BS",
    "total_equity_and_liabilities": "BS", "stockholders_equity": "BS",
    "current_assets": "BS", "current_liabilities": "BS",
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
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_dart_quarterly_logic.py -v`
Expected: PASS (17 passed total)

- [ ] **Step 5: Commit**

```bash
git add modules/dart_client.py tests/test_dart_quarterly_logic.py
git commit -m "feat: classify DART account keys as flow (IS/CF) vs snapshot (BS)"
```

---

### Task 3: `extract_dart_quarterly()` — orchestration with mocked HTTP

**Files:**
- Modify: `modules/dart_client.py` (add new function after `extract_dart`)
- Test: `tests/test_extract_dart_quarterly.py`

**Interfaces:**
- Consumes: `generate_quarter_range`, `cumulative_reprt_code`, `prior_cumulative_quarter`, `standalone_value`, `needs_quarterly_subtraction` (Task 1-2), existing `_get`, `DART_ACCOUNT_MAP`, `_val`, `_match` (unchanged)
- Produces:
  ```python
  def extract_dart_quarterly(
      api_key: str, corp_code: str, corp_name: str,
      start_year: int, start_q: int, end_year: int, end_q: int,
      log: Callable[[str], None],
  ) -> dict:
      # Returns: {"quarterly_data": {(year,quarter): {key: value}},
      #           "valid_periods": [(year,quarter), ...], "_currency": "KRW"}
  ```

- [ ] **Step 1: Write the failing test**

```python
# tests/test_extract_dart_quarterly.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import modules.dart_client as dart_client


def _fake_dart_response(revenue_cumulative, total_assets):
    """Builds a minimal fnlttSinglAcntAll-shaped response."""
    return {
        "status": "000",
        "list": [
            {"sj_div": "IS", "account_nm": "매출액", "thstrm_amount": str(revenue_cumulative)},
            {"sj_div": "BS", "account_nm": "자산총계", "thstrm_amount": str(total_assets)},
        ],
    }


def test_extract_dart_quarterly_q1_no_subtraction_needed(monkeypatch):
    def fake_get(url, params, retries=3):
        assert params["reprt_code"] == "11013"  # Q1 cumulative == Q1 standalone
        return _fake_dart_response(revenue_cumulative=1000, total_assets=5000)

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart_quarterly(
        "fake-key", "00126380", "테스트기업", 2024, 1, 2024, 1, log=lambda *a, **k: None
    )
    assert result["quarterly_data"][(2024, 1)]["revenue"] == 1000.0
    assert result["quarterly_data"][(2024, 1)]["total_assets"] == 5000.0


def test_extract_dart_quarterly_q2_subtracts_flow_not_snapshot(monkeypatch):
    responses = {
        "11013": _fake_dart_response(revenue_cumulative=1000, total_assets=5000),  # Q1
        "11012": _fake_dart_response(revenue_cumulative=2200, total_assets=5300),  # H1
    }

    def fake_get(url, params, retries=3):
        return responses[params["reprt_code"]]

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart_quarterly(
        "fake-key", "00126380", "테스트기업", 2024, 2, 2024, 2, log=lambda *a, **k: None
    )
    q2 = result["quarterly_data"][(2024, 2)]
    assert q2["revenue"] == 1200.0       # 2200 - 1000, standalone Q2 flow
    assert q2["total_assets"] == 5300.0  # NOT subtracted — BS snapshot as-disclosed


def test_extract_dart_quarterly_missing_prior_data_returns_none_for_flow(monkeypatch):
    def fake_get(url, params, retries=3):
        if params["reprt_code"] == "11013":
            return {"status": "013", "list": []}  # Q1: no data
        return _fake_dart_response(revenue_cumulative=2200, total_assets=5300)  # H1: has data

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart_quarterly(
        "fake-key", "00126380", "테스트기업", 2024, 2, 2024, 2, log=lambda *a, **k: None
    )
    q2 = result["quarterly_data"][(2024, 2)]
    assert q2["revenue"] is None       # can't compute standalone without Q1 cumulative
    assert q2["total_assets"] == 5300.0  # BS unaffected by missing IS prior period
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_extract_dart_quarterly.py -v`
Expected: FAIL — `extract_dart_quarterly` doesn't exist yet

- [ ] **Step 3: Write minimal implementation**

Add to `modules/dart_client.py`, after `extract_dart`:

```python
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
            needs_sub = needs_quarterly_subtraction(key)
            result[key] = standalone_value(
                current.get(key), prior.get(key), needs_subtraction=needs_sub)
        quarterly_data[(year, quarter)] = result

    return {
        "quarterly_data": quarterly_data,
        "valid_periods": [p for p in periods if quarterly_data.get(p)],
        "_currency": "KRW",
    }
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_extract_dart_quarterly.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add modules/dart_client.py tests/test_extract_dart_quarterly.py
git commit -m "feat: add extract_dart_quarterly with cumulative-to-standalone subtraction"
```

---

### Task 4: Generalize `_write_canonical_statement` to accept pre-labeled period data (unblocks quarterly Excel output)

**Files:**
- Modify: `modules/excel_builder.py` (`_write_canonical_statement`, `build_excel`)
- Test: `tests/test_build_excel_quarterly.py`

**Interfaces:**
- Modifies: `_write_canonical_statement(ws, layout, period_data: dict[str, dict], period_labels: list[str], title, company, extracted_at, fcf_by_year=None)` — replaces its `year_data`/`valid_years` params with the already-labeled `period_data`/`period_labels` shape (per Plan 2's Task 3 self-review note flagging this exact follow-up)

- [ ] **Step 1: Write the failing test**

```python
# tests/test_build_excel_quarterly.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
from modules.excel_builder import build_excel


def test_build_excel_quarterly_mode_uses_quarter_labels(tmp_path):
    quarterly_data = {
        (2024, 1): {"revenue": 1_000_000_000.0, "total_assets": 5_000_000_000.0},
        (2024, 2): {"revenue": 1_200_000_000.0, "total_assets": 5_300_000_000.0},
    }
    path = build_excel(
        output_path=str(tmp_path / "q.xlsx"), company="분기테스트", region="K",
        currency_original="KRW", year_data={}, valid_years=[],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        quarterly_data=quarterly_data,
        quarterly_periods=[(2024, 1), (2024, 2)],
    )
    wb = load_workbook(path)
    ws = wb["Income Statement"]
    header_row = [c.value for c in ws[2]]
    assert "FY2024Q1" in header_row
    assert "FY2024Q2" in header_row


def test_build_excel_annual_mode_unaffected_by_quarterly_param(tmp_path):
    """Regression guard: Plan 2's annual-mode tests must still pass unchanged."""
    year_data = {2020: {"revenue": 1_000_000_000.0}}
    path = build_excel(
        output_path=str(tmp_path / "a.xlsx"), company="연간테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2020],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Income Statement"]
    header_row = [c.value for c in ws[2]]
    assert "FY2020" in header_row
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_build_excel_quarterly.py -v`
Expected: FAIL — `build_excel` doesn't accept `quarterly_data`/`quarterly_periods` yet

- [ ] **Step 3: Write minimal implementation**

In `modules/excel_builder.py`, replace `_write_canonical_statement` (added in Plan 2 Task 3) with the generalized version:

```python
def _write_canonical_statement(ws, layout, period_data, period_labels, title,
                                company, extracted_at, fcf_by_year_by_label=None):
    """period_data: {period_label: {key: raw_krw_value}}. period_labels already
    opaque, pre-formatted strings — this function does not know or care whether
    a label is annual (FY2020) or quarterly (FY2024Q1). See ADR 0018."""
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
                    raw = (rev - cogs) if (rev is not None and cogs is not None) else None
                    if raw is not None:
                        values[period_label][key] = raw / UNIT_DIVISOR
                    continue
                else:
                    values[period_label][key] = raw / UNIT_DIVISOR
                    continue
            else:
                raw = period_vals.get(key)
            if raw is not None:
                values[period_label][key] = raw if key in PER_SHARE_KEYS else raw / UNIT_DIVISOR

    write_period_sheet(ws, title, company, period_labels, row_defs, values, extracted_at)
```

Update `build_excel`'s signature to add two new optional parameters and branch on them:

```python
def build_excel(
    output_path: str,
    company: str,
    region: str,
    currency_original: str,
    year_data: dict[int, dict],
    valid_years: list[int],
    raw_by_year_dart: Optional[dict],
    krw_rate: float,
    log=None,
    include_sap_analysis: bool = False,
    quarterly_data: Optional[dict[tuple[int, int], dict]] = None,
    quarterly_periods: Optional[list[tuple[int, int]]] = None,
) -> str:
    ...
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
```

Replace every subsequent use of `year_data`/`valid_years` inside `build_excel`'s IS/BS/CF/Metrics-building section (from Plan 2 Task 3/4) with `period_data`/`period_labels`, and update the FCF pre-computation block (near the top of `build_excel`) to key by label instead of by year:

```python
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
```

And update the three `_write_canonical_statement(...)` call sites to pass `period_data, period_labels` instead of `year_data, valid_years`, and `fcf_by_year_by_label` instead of `fcf_by_year`. Update the Financial Metrics block similarly: build `metrics_raw` from `period_data` (indexed by period label string, not year int) — `calc_metrics()`'s exact quarterly-awareness is Plan 4's job (per this plan's Global Constraints), so for this task just ensure the DataFrame construction doesn't crash: `metrics_raw = pd.DataFrame(period_data).T`.

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_build_excel_quarterly.py -v`
Expected: PASS (2 passed)

Run also: `pytest tests/ -v` (full suite, confirms Plan 2's tests still pass with the generalized signature)
Expected: all PASS

- [ ] **Step 5: Commit**

```bash
git add modules/excel_builder.py tests/test_build_excel_quarterly.py
git commit -m "feat: generalize canonical statement writer to support quarterly period labels"
```

---

### Task 5: GUI — period-type dropdown, quarter-range inputs, gated to DART only

**Files:**
- Modify: `main.py` (`_build_ui`, `_on_region_change`, `_validate`)
- Test: `tests/test_main_quarterly_ui.py`

**Interfaces:**
- Produces: `self.period_type_var: tk.StringVar` (values `"annual"`/`"quarterly"`), `self.start_q_var`/`self.end_q_var: tk.StringVar` (values `"1"`-`"4"`)

- [ ] **Step 1: Write the failing test**

```python
# tests/test_main_quarterly_ui.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main


def test_period_type_dropdown_defaults_to_annual():
    app = main.App()
    try:
        assert app.period_type_var.get() == "annual"
    finally:
        app.destroy()


def test_quarterly_mode_hidden_when_region_is_edgar():
    app = main.App()
    try:
        app.region_var.set("U")
        app._on_region_change()
        # period-type dropdown itself should be disabled/hidden for EDGAR
        assert str(app._period_type_menu.cget("state")) == "disabled"
    finally:
        app.destroy()


def test_quarterly_mode_available_when_region_is_dart():
    app = main.App()
    try:
        app.region_var.set("K")
        app._on_region_change()
        assert str(app._period_type_menu.cget("state")) != "disabled"
    finally:
        app.destroy()
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_main_quarterly_ui.py -v`
Expected: FAIL — `period_type_var`, `_period_type_menu` don't exist yet

- [ ] **Step 3: Write minimal implementation**

In `main.py`, inside `_build_ui`, after the "분석 기간" label block (after line 400, before the "저장 경로" section), add:

```python
        # ─ 조회 방식 (연간/분기) ─ DART(K)에서만 분기 옵션 활성화
        self._label(body, "조회 방식")
        period_type_f = tk.Frame(body, bg=BG)
        period_type_f.pack(fill="x")
        self.period_type_var = tk.StringVar(value="annual")
        self._period_type_menu = ttk.Combobox(
            period_type_f, textvariable=self.period_type_var,
            values=["annual", "quarterly"], state="readonly", width=12,
        )
        self._period_type_menu.pack(side="left")
        self._period_type_menu.bind("<<ComboboxSelected>>", lambda e: self._on_period_type_change())

        # 분기 입력 (분기 선택 시에만 표시)
        self._quarter_frame = tk.Frame(body, bg=BG)
        self.start_q_var = tk.StringVar(value="1")
        self.end_q_var = tk.StringVar(value="4")
        tk.Label(self._quarter_frame, text="시작 분기", bg=BG, fg=TEXT_MUTED, font=FONT_SM).pack(side="left")
        ttk.Combobox(self._quarter_frame, textvariable=self.start_q_var,
                     values=["1", "2", "3", "4"], state="readonly", width=3).pack(side="left", padx=(4, 12))
        tk.Label(self._quarter_frame, text="종료 분기", bg=BG, fg=TEXT_MUTED, font=FONT_SM).pack(side="left")
        ttk.Combobox(self._quarter_frame, textvariable=self.end_q_var,
                     values=["1", "2", "3", "4"], state="readonly", width=3).pack(side="left", padx=(4, 0))
```

Add the new handler methods near `_on_region_change`:

```python
    def _on_period_type_change(self):
        if self.period_type_var.get() == "quarterly":
            self._quarter_frame.pack(after=self._period_type_menu.master, fill="x", pady=(6, 0))
        else:
            self._quarter_frame.pack_forget()
```

Modify `_on_region_change` (main.py:523-528) to also gate the period-type dropdown:

```python
    def _on_region_change(self):
        if self.region_var.get() == "K":
            self._dart_frame.pack(after=self._region_frame, fill="x")
            self._period_type_menu.configure(state="readonly")
        else:
            self._dart_frame.pack_forget()
            self._period_type_menu.configure(state="disabled")
            self.period_type_var.set("annual")
            self._quarter_frame.pack_forget()
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_main_quarterly_ui.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add main.py tests/test_main_quarterly_ui.py
git commit -m "feat: add period-type dropdown and quarter-range inputs, gated to DART only"
```

---

### Task 6: Wire quarterly extraction into `_run()`, quarterly filename convention (ADR 0012)

**Files:**
- Modify: `main.py` (`_validate`, `_run`)
- Test: `tests/test_main_quarterly_run.py`

**Interfaces:**
- Consumes: `extract_dart_quarterly` (Task 3), `format_quarter_label` (Task 1), `build_excel(..., quarterly_data=..., quarterly_periods=...)` (Task 4)

- [ ] **Step 1: Write the failing test**

```python
# tests/test_main_quarterly_run.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main


def test_run_quarterly_mode_calls_extract_dart_quarterly_and_builds_labeled_filename(monkeypatch, tmp_path):
    captured = {}

    def fake_fetch_corp_list(key, log):
        return {"삼성전자": "00126380"}

    def fake_search_company(corp_map, name):
        return [("삼성전자", "00126380")]

    def fake_extract_dart_quarterly(api_key, corp_code, corp_name, sy, sq, ey, eq, log):
        return {
            "quarterly_data": {(2024, 1): {"revenue": 1000.0}},
            "valid_periods": [(2024, 1)],
            "_currency": "KRW",
        }

    def fake_build_excel(**kwargs):
        captured.update(kwargs)
        return kwargs["output_path"]

    monkeypatch.setattr(main, "fetch_corp_list", fake_fetch_corp_list)
    monkeypatch.setattr(main, "search_company", fake_search_company)
    monkeypatch.setattr(main, "extract_dart_quarterly", fake_extract_dart_quarterly)
    monkeypatch.setattr(main, "build_excel", fake_build_excel)

    app = main.App()
    try:
        app.period_type_var.set("quarterly")
        app._run_quarterly("삼성전자", "test-key", 2024, 1, 2024, 1, str(tmp_path))
        assert captured["quarterly_periods"] == [(2024, 1)]
        assert "FY2024Q1" in captured["output_path"]
    finally:
        app.destroy()
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_main_quarterly_run.py -v`
Expected: FAIL — `App._run_quarterly` doesn't exist yet, `extract_dart_quarterly`/`build_excel` not imported into `main`'s namespace for quarterly use

- [ ] **Step 3: Write minimal implementation**

In `main.py`, update the import line (main.py:62) to also import the new function:

```python
from modules.dart_client   import fetch_corp_list, search_company, extract_dart, extract_dart_quarterly, format_quarter_label
```

Add a new method `_run_quarterly` to `App`, parallel to the existing `_run` (place it right after `_run`):

```python
    def _run_quarterly(self, name: str, dart_key: str,
                        start_year: int, start_q: int, end_year: int, end_q: int,
                        out_dir: str):
        self._log("─" * 52, "head")
        self._log(f"  기업: {name}  |  기간: FY{start_year}Q{start_q}~FY{end_year}Q{end_q}", "head")
        self._log("─" * 52, "head")

        if self._dart_corp_map is None:
            self._dart_corp_map = fetch_corp_list(dart_key, self._log)

        candidates = search_company(self._dart_corp_map, name)
        if not candidates:
            self._log(f"❌ '{name}' 기업을 찾을 수 없습니다.", "err")
            return
        company_name, corp_code = candidates[0]

        q_data = extract_dart_quarterly(
            dart_key, corp_code, company_name, start_year, start_q, end_year, end_q, self._log)
        quarterly_data = q_data.get("quarterly_data", {})
        valid_periods = q_data.get("valid_periods", [])

        if not valid_periods:
            self._log("❌ 유효한 분기 데이터가 없습니다.", "err")
            return

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        safe = company_name[:20].replace("/", "-").replace("\\", "-")
        start_label = format_quarter_label(start_year, start_q)
        end_label = format_quarter_label(end_year, end_q)
        fname = f"{safe}_{start_label}_{end_label}_{ts}.xlsx"
        out_path = os.path.join(out_dir, fname)

        build_excel(
            output_path=out_path, company=company_name, region="K",
            currency_original="KRW", year_data={}, valid_years=[],
            raw_by_year_dart=None, krw_rate=1.0, log=self._log,
            include_sap_analysis=self.sap_var.get(),
            quarterly_data=quarterly_data, quarterly_periods=valid_periods,
        )
        self._log(f"  ✅ 완료: {out_path}", "done")
```

Update `_validate` (main.py:572-595) to branch on `period_type_var` and validate quarter fields when quarterly mode is selected — add after the existing year validation:

```python
        if self.period_type_var.get() == "quarterly":
            try:
                sq = int(self.start_q_var.get())
                eq = int(self.end_q_var.get())
                assert 1 <= sq <= 4 and 1 <= eq <= 4
                assert (sy, sq) <= (ey, eq)
            except Exception:
                messagebox.showerror("입력 오류", "분기를 올바르게 입력하세요 (1-4).")
                return None
```

Update `_start` to dispatch to `_run_quarterly` when `period_type_var.get() == "quarterly"` and `region == "K"` (thread target selection), keeping the existing `_run` path for annual mode unchanged.

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_main_quarterly_run.py -v`
Expected: PASS

Run also: `pytest tests/ -v` (full suite)
Expected: all PASS

- [ ] **Step 5: Commit**

```bash
git add main.py tests/test_main_quarterly_run.py
git commit -m "feat: wire quarterly extraction into GUI run flow with FYnnnnQn filenames"
```

---

## Self-Review Notes

- **Spec coverage**: ADR 0004 (standalone vs cumulative, flow/snapshot) → Tasks 1-3. ADR 0006 (dropdown) → Task 5. ADR 0007 (quarter range shape) → Tasks 1, 5. ADR 0008 (FY2024Q1 labels) → Tasks 1, 4. ADR 0009 (DART only) → Task 5 (gating). ADR 0012 (filename) → Task 6.
- **Placeholder scan**: no TBDs.
- **Type consistency**: `(year, quarter)` tuples used consistently as dict keys across Tasks 1, 3, 4, 6. `period_label` strings (`FY2024Q1`) consistently produced by `format_quarter_label` and consumed by `write_period_sheet`.
- **Known handoff to Plan 4**: Financial Metrics sheet's quarterly correctness (YoY growth basis, TTM ratios) is explicitly out of scope here — see Global Constraints.
