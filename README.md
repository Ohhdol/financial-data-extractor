# SAP Financial Data Extractor

A GUI tool that pulls multi-year financial statements from DART and SEC EDGAR, then exports them as IB-style Excel workbooks, with an optional SAP Value Proposition sheet for presales use.

![Python 3.8+](https://img.shields.io/badge/python-3.8%2B-blue) ![Platform](https://img.shields.io/badge/platform-macOS%20%7C%20Windows-lightgrey)

---

## What it does

1. **Extracts** Income Statement, Balance Sheet, and Cash Flow data for a given company and year range
2. **Converts** all values to KRW (live FX rates via yfinance, with fallback)
3. **Calculates** 30+ financial KPIs and writes them as computed values
4. **Exports** a formatted `.xlsx` workbook across 5–6 sheets
5. **Optionally generates** a SAP Value Proposition sheet mapping detected pain points to SAP solutions

---

## Quick Start

| OS | How to run |
|---|---|
| macOS | Double-click `run_mac.command` |
| Windows | Double-click `run_windows.bat` |

First run: automatically creates a virtual environment and installs dependencies (~1–2 min). Subsequent runs open immediately.

**Requires Python 3.8+**: download from [python.org](https://www.python.org/downloads/). On Windows, check "Add Python to PATH" during install.

### Before your first run: get your own DART API key

Korean company data comes from DART, which needs a personal API key. It's free and takes about 5 minutes. The app does not ship with a key, so every user brings their own.

1. Sign up at [OpenDART](https://opendart.fss.or.kr) (회원가입) and verify your email.
2. Go to **인증키 신청/관리 → 인증키 신청** and submit the short form (purpose can be "personal research").
3. Find your 40-character key under **인증키 신청/관리 → 오픈API 이용현황**.
4. Paste it into the **DART API 키** field the first time you open the app.

The key is saved only on your machine, in `~/.financial_extractor.json`, and fills in automatically on later launches. It never goes into the repo. Each key has a daily request limit (about 20,000 calls), so keep yours to yourself.

### US companies (SEC EDGAR)

No key needed, but the SEC asks every client to identify itself with a contact email. Set it once in your shell:

```bash
export SEC_USER_AGENT="FinancialDataExtractor you@example.com"
```

Add that line to `~/.zshrc` (macOS) to keep it across sessions. Without it, the SEC may reject requests.

---

## Data Sources

| Region | Source | Notes |
|---|---|---|
| Korea (국내) | [DART OpenAPI](https://opendart.fss.or.kr) | Requires free API key. Uses consolidated (CFS) statements, falls back to standalone (OFS). |
| United States | SEC EDGAR (XBRL) | Ticker-based lookup of 10-K filings. US GAAP. |

See [Before your first run](#before-your-first-run-get-your-own-dart-api-key) for how to get a DART key.

---

## Output

**File:** `<output_folder>/<CompanyName>_<StartYear>_<EndYear>_<Timestamp>.xlsx`

| Sheet | Contents |
|---|---|
| Cover | Source, currency, FX rate, analysis period |
| Income Statement | Revenue → Net Income with all line items |
| Balance Sheet | Assets, Liabilities, Equity |
| Cash Flow | Operating, Investing, Financing activities |
| Financial Metrics | 30+ KPIs, written as computed literal values (not live Excel formulas) |
| SAP Value Proposition | Pain point diagnosis + SAP solution mapping *(optional)* |

All monetary values are displayed in **KRW millions**.

---

## Quarterly Lookup

The **조회 방식** dropdown switches between `annual` and `quarterly`.

- **DART only.** The dropdown is disabled for SEC EDGAR, which stays annual.
- Pick a start and end quarter (1–4) alongside the year range; columns are then
  labelled `FY2024Q1`, `FY2024Q2`, … instead of `FY2024`.
- Output filename: `<CompanyName>_FY2024Q1_FY2025Q2_<Timestamp>.xlsx`
- The SAP Value Proposition sheet is annual-only and is disabled while
  quarterly mode is selected.

---

## Financial Metrics Calculated

| Metric | Formula |
|---|---|
| Revenue Growth (YoY) | (Current − Prior) / Prior |
| Gross / Operating / Net Margin | ÷ Revenue |
| EBITDA Margin | EBITDA ÷ Revenue |
| ROE / ROA | Net Income ÷ Equity / Assets |
| Debt Ratio | Total Liabilities ÷ Equity |
| Current Ratio | Current Assets ÷ Current Liabilities |
| DIO / DSO / DPO | Inventory, Receivables, Payables turnover days |
| CCC | DIO + DSO − DPO |
| FCF | Operating CF − CapEx |
| FCF Conversion | FCF ÷ Revenue |
| CapEx / R&D Intensity | ÷ Revenue |
| Interest Coverage | Operating Income ÷ Interest Expense |
| Net Debt | Total Debt − Cash |
| EV / EBITDA | (Market Cap + Net Debt) ÷ EBITDA |

---

## SAP Value Proposition Sheet

Automatically diagnoses financial pain points (profitability, working capital, FCF, SG&A, etc.) and maps them to SAP solutions using a YAML knowledge base.

To update product names or add new solutions, **no code changes needed**: just edit `modules/sap_kb.yaml`:

```yaml
meta:
  version: "2026-Q2"
  last_updated: "2026-05-12"

pain_solutions:
  profitability:
    primary: "SAP S/4HANA Finance"
    secondary: "SAP Analytics Cloud (FP&A)"
    approach_text: >
      ...
```

Changes take effect on next app launch.

---

## Maintenance Scripts (manual, not part of the GUI)

| Script | Purpose | Run |
|---|---|---|
| `run_evals.py` | Regression-checks `DART_ACCOUNT_MAP` against a golden dataset of manually-verified companies. Run before accepting any account-map change. | `python run_evals.py` |
| `discover_accounts.py` | Samples ~50 listed DART companies, proposes new account-label mappings via Claude, checks each against the golden dataset inline. Never edits source; it writes a review file for manual approval. Requires `pip install -r requirements-discovery.txt` and an Anthropic API key. | `python discover_accounts.py` |

---

## Project Structure

```
├── main.py                   # GUI entry point (tkinter)
├── run_mac.command            # macOS launcher
├── run_windows.bat            # Windows launcher
├── requirements.txt
└── modules/
    ├── dart_client.py         # DART OpenAPI extractor
    ├── edgar_client.py        # SEC EDGAR XBRL extractor
    ├── excel_builder.py       # IB-style Excel workbook builder
    ├── financial_metrics.py   # KPI calculation logic
    ├── comparable_analysis.py # Pain point analysis
    └── sap_kb.yaml            # SAP solution knowledge base
```

---

## Known Limitations

| Item | Detail |
|---|---|
| DART unlisted companies | Non-listed companies with no DART disclosure obligation cannot be queried |
| EPS (international) | Shown in original currency per share (KRW conversion not applied) |

---

## Dependencies

```
pandas>=2.0.0
openpyxl>=3.1.0
requests>=2.31.0
yfinance>=0.2.28
pyyaml>=6.0
```

---

*Built by Seokjun Oh ([@Ohhdol](https://github.com/Ohhdol)) during the SAP Korea Business AI internship.*
