# 0024: EV/EBITDA snapshot value fits the generic writer as an extra opaque-labeled column

Status: Accepted

## Context

ADR 0013/0018 (generic table-writer for the Financial Metrics sheet) were designed around one column per fiscal period (year or quarter). ADR 0022 (minimal price lookup) introduced EV/EBITDA, whose price/market-cap input is a single live snapshot, not a historical per-period series (ADR 0022 explicitly excluded price history from scope). These two ADRs were never explicitly reconciled — raised as an open gap before implementation.

## Decision

The DataFrame passed to the generic table-writer gets one additional column beyond the historical FY/quarter columns, labeled with the snapshot date rather than a period (e.g. `"시가총액 산정일: 2026-08-05"`). Only the EV/EBITDA (and market cap, if displayed) rows get a value in that column; those rows leave all historical FY/quarter columns blank, and every other row leaves the snapshot column blank. This requires no change to the writer itself — ADR 0018 already made it treat column headers as opaque, pre-formatted strings, so a snapshot-dated column is no different from a `FY2024Q1` column from the writer's point of view.

## Update

If price lookup fails entirely for a company (both `.KS` and `.KQ` return no data, per ADR 0022's graceful-failure behavior), the snapshot column would be blank in every row — no cell in it would ever be populated. In that case the writer omits the snapshot column entirely for that company's workbook, rather than emitting an empty trailing column with nothing in it.

## Consequences / rejected alternatives

- Rejected (implicitly, by not pursuing it): a separate mini-table/block elsewhere in the sheet for EV/EBITDA — would have worked too, but requires the writer (or the sheet-assembly code) to know about a second table shape, contradicting the "one generic writer" simplification ADR 0013 was for.
- EV/EBITDA's denominator follows ADR 0019 as already decided: latest-FY EBITDA in annual mode, TTM EBITDA in quarterly mode — no new decision needed there, just confirming it composes correctly with this column placement.
- Consequence: the row-building logic (not the writer) needs to know which rows are "snapshot rows" (EV/EBITDA, market cap) vs. "historical rows" (everything else) so it populates the right column and leaves the rest blank — this classification already exists implicitly from ADR 0019's flow/stock/mixed categorization, extended one step further to mark EV/EBITDA specifically as snapshot-only.
