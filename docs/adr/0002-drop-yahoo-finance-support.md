# 0002: Drop Yahoo Finance support

Status: Accepted

## Context

The app currently supports three data sources: DART (Korea), EDGAR (US), Yahoo Finance (international catch-all, last 4 fiscal years only, per README known-limitations). Quarterly lookup requires source-specific work (DART report-code differencing, EDGAR 10-Q handling). Yahoo's quarterly data via `yfinance` is comparatively unreliable (normalized values already diverge from IFRS/GAAP per README) and would be a third quarterly implementation to maintain for a source that only covers the last 4 years.

## Decision

Remove Yahoo Finance support entirely: delete `modules/yahoo_client.py`, remove the "기타 (Yahoo Finance)" GUI option and `extract_yahoo` import/call in `main.py` (refs at lines 64, 321, 358, 714-719), and strip Yahoo-related sections/dependency (`yfinance` for statement-fetching, though it may still be needed for FX conversion via `modules/currency.py` — verify before removing from `requirements.txt`) from `README.md`.

## Consequences / rejected alternatives

- Explicit tradeoff accepted: the tool now only covers Korea (DART) + US (EDGAR). "Other countries" coverage disappears entirely — user confirmed this is acceptable.
- Rejected: keep Yahoo for annual-only, add quarterly only to DART/EDGAR — rejected as inconsistent (some sources quarterly-capable, one not) and not worth the added branching for a source already flagged as the least reliable.
