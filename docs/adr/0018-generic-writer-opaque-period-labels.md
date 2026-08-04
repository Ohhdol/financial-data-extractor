# 0018: Generic table-writer treats column headers as opaque period-label strings

Status: Accepted

## Context

ADR 0013 (generic table-writer for Cover/IS/BS/CF/Metrics) and ADR 0007/0008 (quarterly range shape, `FY2024Q1` column labels) were designed as separate threads and needed explicit reconciliation. Verified in current code: `excel_builder.py:355` builds column headers via `f"FY{yr}"`, formatting a raw year integer inline inside the sheet-writing code itself — not accepting a pre-formatted label. If the ADR 0013 writer were implemented the same way, it would have no path to render `FY2024Q1` without hardcoding quarter-awareness into the "generic" writer, defeating its purpose.

## Decision

The generic table-writer takes column headers as pre-formatted, opaque display strings — it does not know or care whether a given period is annual or quarterly. Period-label formatting (`FY2020` vs. `FY2024Q1`) happens upstream, in whichever layer builds the DataFrame passed to the writer (annual-mode and quarterly-mode each construct their own labeled columns before handoff).

## Consequences / rejected alternatives

- Rejected: writer formats labels itself with year+optional-quarter logic — reintroduces exactly the kind of special-casing ADR 0013 was meant to eliminate, and ties the "generic" writer to knowledge of the quarterly feature.
- Consequence: this is now the seam between the quarterly feature (0004, 0006-0012) and the Excel refactor (0005, 0013) — the extraction/aggregation layer is responsible for producing a DataFrame with correctly-labeled columns in either mode; the writer is unaware of period granularity entirely.
