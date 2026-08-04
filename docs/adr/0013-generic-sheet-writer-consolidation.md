# 0013: Consolidate non-SAP sheets around one generic table-writer function

Status: Accepted

## Context

Follow-on to 0005 (simplify Cover/IS/BS/CF/Metrics, keep SAP sheet polished). `modules/excel_builder.py` (2,342 lines) currently has separate hand-crafted styling code per sheet, with special-casing for individual account-name variants — written when the author had less coding experience, now a heavy exception-handling burden. User's stated goal: formatting polish is not required for these sheets, faithful numeric reflection is what matters. Needed to decide the concrete consolidation shape.

## Decision

Replace the per-sheet hand-crafted styling functions (for Cover, Income Statement, Balance Sheet, Cash Flow, Financial Metrics) with **one generic table-writer function** that takes a list of row labels and a DataFrame of values, and applies a single uniform light style: bold header row, thin borders, KRW thousands-separator number format, frozen top row/first column, autofit column width. No per-account merges or per-sheet custom fonts/fills. The SAP Value Proposition sheet keeps its existing separate hand-styled function, untouched (per ADR 0005).

## Consequences / rejected alternatives

- Rejected: pre-built Excel template file filled in by openpyxl — doesn't fit because column count is dynamic (varies with requested year/quarter range per ADR 0007), so a fixed template can't accommodate arbitrary column counts cleanly.
- Rejected: bare `DataFrame.to_excel()` with near-zero styling — considered as a "go even more minimal" option but not chosen; the generic-writer approach keeps just enough structure (frozen panes, bold header, borders) to stay readable as a financial workbook, while still eliminating the special-casing burden that motivated this change.
- Consequence: this is the concrete implementation shape for the "simplify" side of ADR 0005 — `excel_builder.py` after this change has exactly two styling code paths: the new generic writer (5 sheets) and the existing SAP-sheet-specific styling (1 sheet).
