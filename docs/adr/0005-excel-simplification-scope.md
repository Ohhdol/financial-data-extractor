# 0005: Excel redesign — simplify analytical sheets, keep SAP sheet polished

Status: Accepted

## Context

`modules/excel_builder.py` (2,342 lines) hardcodes fonts/fills/merges/column widths/frozen panes manually via openpyxl for every sheet, creating a heavy exception-handling burden. Direction: prioritize numeric correctness over formatting completeness. Open question was whether this simplification should include the SAP Value Proposition sheet, which is presales/client-facing.

## Decision

Simplify Cover, Income Statement, Balance Sheet, Cash Flow, and Financial Metrics sheets. Leave the SAP Value Proposition sheet's current formatting as-is — it's the client-visible presales artifact and the formatting investment is justified there specifically.

## Consequences / rejected alternatives

- Rejected: simplifying all sheets uniformly — would have saved code-path consistency but degraded the one sheet whose polish has actual business purpose (client presentation).
- Consequence: `excel_builder.py` will have two different styling approaches after this change (simplified vs. current-style) — acceptable given the differing purposes, but worth a code comment marking the boundary so it doesn't look like an oversight later.
