# 0011: Turnover-day ratios (DIO/DSO/DPO/CCC) use TTM in quarterly mode

Status: Accepted

## Context

DIO/DSO/DPO/CCC formulas assume a 365-day annual flow figure. Three options were weighed for quarterly mode: (a) rescale the formula to a ~90-day quarter denominator, (b) keep them annual-only and simply absent from quarterly-mode output, (c) compute on a trailing-twelve-months (TTM) basis at every quarter column — the actual industry convention for showing these ratios at quarterly granularity, since it smooths seasonality by using trailing-4-quarter flow figures against the current balance-sheet snapshot.

## Decision

Compute DIO/DSO/DPO/CCC on a TTM basis at every quarter column in quarterly mode: numerator uses the sum of the trailing 4 quarters' flow figures (revenue/COGS/etc.), denominator uses the current period's balance-sheet snapshot, same 365-day-equivalent formula as annual mode.

## Consequences / rejected alternatives

- Rejected: ~90-day quarter denominator with single-quarter flow figures — user explicitly did not want quarter-only turnover ratios (initial preference was "don't need these quarterly, annual is enough").
- Rejected: annual-only/absent from quarterly output — simpler, but user opted for the real industry-standard approach once the tradeoff was explained.
- Consequence: requires trailing-4-quarter flow data available for every quarter shown — reinforces the ADR 0010 requirement to fetch further back than the requested range's start, now for TTM aggregation rather than just YoY comparison. The earliest displayable quarter needs 3 prior quarters of flow data on top of its own.
- Consequence: this changes the DART fetch range calculation — needs the quarter-range-to-fetch-range logic to account for both the YoY lookback (0010) and the TTM lookback (this ADR); TTM's 3-prior-quarters requirement is the binding constraint (YoY only needs the same quarter, TTM needs all 3 preceding quarters).
