# 0022: Minimal standalone price lookup for EV/EBITDA

Status: Accepted

## Context

EV/EBITDA (and any P/E-style multiple) needs market cap/share price, which only `yahoo_client.py` provided — and it's being removed this round (ADR 0002). Explicitly flagged rather than silently decided: should valuation multiples be dropped, or is a minimal price lookup in scope?

## Decision

Build a minimal standalone price lookup — not a resurrection of `yahoo_client.py`'s multi-year statement extraction, just enough to compute EV/EBITDA: current price × shares outstanding + net debt (net debt from ADR 0021's new Net Debt metric), divided by EBITDA (ADR 0021's new EBITDA metric).

- **Data source**: `yfinance`, already staying as a dependency for FX conversion (`modules/currency.py`, per ADR 0002's consequence note) — no new dependency.
- **DART ticker resolution**: DART's `stock_code` (already being extracted/filtered for the ontology-discovery agent's listed-company sampling, ADR 0015) needs an exchange suffix to resolve in `yfinance` — `"005930"` → `"005930.KS"` or `"005930.KQ"`. DART's `corpCode.xml` has no market (KOSPI/KOSDAQ) field to look this up directly, so: **try `.KS` first, fall back to `.KQ`** if no price data returns. Rejected a static KOSPI/KOSDAQ reference list — companies occasionally move between exchanges (이전상장), so a maintained list would drift; the same reasoning that favored a minimal lookup over resurrecting `yahoo_client.py` in the first place applies here too (avoid a second data source to keep in sync).
- **Graceful failure**: if both `.KS` and `.KQ` return no price data (delisted, bad `stock_code`, etc.), that company's EV/EBITDA comes back blank/`None` rather than erroring out the whole extraction — same defensive pattern already used by `_safe_div`/`_val` in `dart_client.py`.
- **EDGAR tickers**: need no mapping — already `yfinance`-compatible as extracted.
- **Labeling**: market cap/price must be visually and textually distinct from the FY2020-2024 historical filed-statement columns in the Financial Metrics sheet — e.g. labeled `"시가총액 (YYYY-MM-DD 기준)"`. Every other figure in that sheet comes from a company's own filed statement for a specific fiscal year; price/market cap is the one live, point-in-time input, and must not read as if it came from a filing.

## Consequences / rejected alternatives

- Rejected: skip valuation multiples entirely — considered as the simpler default, but user opted to build the minimal lookup instead, with explicit guardrails to prevent scope creep back toward a second `yahoo_client.py`.
- Rejected: static KOSPI/KOSDAQ reference table for exchange resolution — more reliable per-lookup, but introduces exchange-migration drift risk and a second data source, which contradicts the reasoning that motivated dropping Yahoo Finance in the first place.
- Scope boundary (explicit): just enough to compute EV/EBITDA. Not a price-history feature, not a general quote/lookup utility, not a replacement for the removed `yahoo_client.py`.
