# 0021: Expand Financial Metrics sheet using already-extracted fields

Status: Accepted

## Context

`modules/financial_metrics.py`'s `calc_metrics()` (line 24) only computes ~11 metrics today, despite `dart_client.py`/`edgar_client.py` already extracting `stockholders_equity`, `total_liabilities`, `current_assets`, `current_liabilities`, `long_term_debt`, `short_term_debt`, `interest_expense`, `dda`, `rd_expense`, `cash`, and `gross_profit` — none of these feed any ratio in `calc_metrics()`'s `g()` calls (verified: `g()` only reads `revenue, cogs, sga, operating_income, net_income, accounts_receivable, accounts_payable, inventory, ppe, total_assets, operating_cashflow, capex`). Separately, `README.md`'s "Financial Metrics Calculated" table lists ~14 rows (some covering multiple metrics, e.g. "Gross / Operating / Net Margin") as if implemented; most were never wired up. Also found: `financial_metrics.py:95` and `:103` compute the identical formula (`_pct(_safe_div(fcf, rev))`) under two different labels, `"FCF비율(%)"` and `"잉여현금흐름비율(%)"`.

## Decision

Add the following metrics to `calc_metrics()`, all computable from fields already extracted (no new data source):
- 매출총이익률 (Gross Margin) = `gross_profit / revenue`, falling back to `(revenue - cogs) / revenue` if `gross_profit` isn't populated for that company/year
- 순이익률 (Net Margin) = `net_income / revenue`
- EBITDA (absolute) and EBITDA마진(%) = `(operating_income + dda) / revenue`
- ROE(%) = `net_income / stockholders_equity`
- 부채비율(%) (Debt Ratio) = `total_liabilities / stockholders_equity`
- 유동비율(%) (Current Ratio) = `current_assets / current_liabilities`
- 이자보상배율 (Interest Coverage) = `operating_income / interest_expense`
- CapEx집약도(%) = `capex / revenue`
- R&D집약도(%) = `rd_expense / revenue`
- 순차입금 (Net Debt) = `(long_term_debt + short_term_debt) - cash`

Dedupe `financial_metrics.py:95`/`:103`: keep `"FCF비율(%)"`, drop `"잉여현금흐름비율(%)"` as a redundant label for the same formula.

None of these ten new metrics require a new TTM decision beyond what ADR 0019 already established: ROE is exactly the stock/flow case ADR 0019 covers (TTM net income in quarterly mode); Debt Ratio, Current Ratio, and Net Debt are stock/stock (no TTM, point-in-time snapshot); Gross/Net/EBITDA margins, Interest Coverage, and CapEx/R&D intensity are flow/flow-same-period (fine at single-quarter, no distortion).

## Consequences / rejected alternatives

- `README.md`'s Financial Metrics table needs updating to match what's actually implemented after this change (still won't include EV/EBITDA/P/E without ADR 0022).
- `METRIC_GROUPS`/`CURRENCY_METRICS`/`PCT_METRICS` dicts at the bottom of `financial_metrics.py` need corresponding entries for each new metric, consistent with the existing grouping/formatting pattern.
