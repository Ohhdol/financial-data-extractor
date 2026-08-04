# 0019: TTM rule generalized to all stock/flow-mismatched ratios

Status: Accepted

## Context

ADR 0011 applied TTM (trailing-twelve-months) to DIO/DSO/DPO/CCC in quarterly mode, to avoid the same kind of misleading-figure risk that motivated ADR 0004's cumulative-vs-standalone distinction. Follow-up review identified that ROE/ROA (net income [flow] ÷ equity/assets [stock]) and EV/EBITDA (market cap+net debt [stock] ÷ EBITDA [flow]) have the identical structural problem: a single quarter's flow figure against a point-in-time stock figure produces a ratio scaled ~4x off from the annual figure it'd sit beside on the same sheet — read unlabeled, it looks like a real swing in profitability/valuation rather than a units mismatch.

## Decision

Generalize the rule from ADR 0011: **any ratio combining a balance-sheet stock figure with an income-statement/cash-flow flow figure uses TTM (trailing 4 quarters) for the flow side, in quarterly mode.** This is one rule applied consistently, not per-metric special-casing. It covers, as of this decision: DIO, DSO, DPO, CCC (already established, 0011), ROE, ROA, EV/EBITDA. Metrics that are flow-over-flow-same-period (margins, growth, interest coverage, FCF conversion, CapEx/R&D intensity) are unaffected — they're scale-consistent at single-quarter granularity already. Stock-over-stock metrics (Debt Ratio, Current Ratio, Net Debt) are also unaffected — correct as point-in-time snapshots.

## Consequences / rejected alternatives

- Rejected: labeling-only fix (show the true single-quarter ratio with an "(annualized)" or period-scope caveat) — leaves an oddly-scaled number on the sheet relying on the reader to notice and correctly mentally-rescale a label, rather than fixing the number itself. Same class of risk ADR 0004 rejected for cumulative quarter figures.
- Consequence: implementation should classify each Financial Metrics row once (flow/flow, stock/stock, or stock/flow) rather than hand-picking which rows get TTM — reduces the chance of a future metric being added without this classification being reconsidered.
