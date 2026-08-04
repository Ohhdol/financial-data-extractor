# 0025: Financial Metrics sheet uses literal computed values, not live Excel formulas

Status: Accepted

## Context

Verified in `excel_builder.py`: the current Financial Metrics sheet doesn't contain computed numbers — it contains live Excel formulas referencing specific cells in the IS/BS/CF sheets by row position (e.g. `='Income Statement'!B4/'Income Statement'!B10`). Building these requires `_write_dart_raw_sheet`/`_write_statement_sheet` to return a `key_row` dict (account name → row number) and `_dart_map_std_keys` (`excel_builder.py:479`) to translate DART's raw, per-company-variable Korean row layout into standard keys before a formula can reference the right row. This row-position-tracking machinery is itself a significant piece of the "exception handling burden" that motivated ADR 0005's simplification in the first place. Neither ADR 0005 nor ADR 0013/0018 explicitly settled whether the simplified Metrics sheet keeps this formula-cross-referencing behavior.

## Decision

Financial Metrics sheet switches to literal, pre-computed values. `financial_metrics.py`'s `calc_metrics()` (already the Python source of truth for every ratio) computes the numbers; the generic table-writer (ADR 0013/0018) just writes them as static cell values — no formula construction, no row-position tracking, no `key_row`/`_dart_map_std_keys` machinery.

## Consequences / rejected alternatives

- Rejected: keeping live formulas — preserves "edit a cell in IS, Metrics recalculates" spreadsheet-native behavior, but requires the generic writer to remain structure-aware (know row positions per sheet), retaining a substantial share of the exact complexity ADR 0013 exists to eliminate. Also DART-raw-sheet row positions are inherently per-company-variable, so this coupling can't be fully removed without also freezing DART's raw sheet into a fixed layout — a larger, undesired change.
- Consequence: this is a real behavior change for anyone who previously hand-edited a filed number directly in the IS/BS/CF sheets expecting Metrics to recalculate — it won't anymore. The workbook becomes a computed analytical snapshot, not a live linked model. Consistent with the user's stated priority ("formatting doesn't need to be there, just want the numbers reflected faithfully") — the numbers are still faithful to the extracted data, just not recalculable by hand-editing the Excel file afterward.
- Consequence for the generic writer's design: `_dart_map_std_keys` and the `key_row` dict return values become dead code to remove, not just bypass — the generic writer never needs a "row position" concept, cleanly delivering ADR 0018's "opaque column/no structural awareness" design all the way through, not just for column labels.
