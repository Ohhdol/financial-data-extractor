# 0026: Unify DART and EDGAR onto the same canonical statement layout

Status: Superseded by [ADR 0028](0028-restore-dart-raw-dump-supersedes-0026.md) — DART annual mode's IS/BS/CF sheets went back to a raw-disclosure view; this ADR's decision (and its removed `_write_dart_raw_sheet`) no longer describes current behavior. Kept here for the reasoning history, including why the reversal isn't a rejection of the complexity concern this ADR raised — see 0028's Consequences.

## Context

Verified in `excel_builder.py`: DART and EDGAR currently produce structurally different IS/BS/CF sheets. EDGAR/Yahoo use a fixed canonical layout (`IS_LAYOUT`/`BS_LAYOUT`/`CF_LAYOUT`, ~20-30 standard line items, identical rows for every company) via `_write_statement_sheet`. DART uses `_write_dart_raw_sheet` (`excel_builder.py:587-844`, ~260 lines) which dumps every raw disclosed account exactly as filed, dynamically merging same-concept-different-label rows across years via name-similarity heuristics (`_has_val_in_year`, `_coexist_any_year`, `_name_similarity`). This merge logic is itself a major source of the exception-handling burden described in ADR 0005, separate from and in addition to formatting complexity. ADR 0013 ("one generic table-writer") was compatible with either keeping this dual structure or unifying it — not decided until now.

## Decision

Unify DART and EDGAR onto the same fixed canonical layout. Both regions produce a `year_data: dict[year, dict[key, value]]` (already DART's and EDGAR's existing extraction output shape) and render through the same `IS_LAYOUT`/`BS_LAYOUT`/`CF_LAYOUT` + the same generic writer (ADR 0013/0018/0025). `_write_dart_raw_sheet`, `_dart_map_std_keys`, and their name-similarity/merge helpers are removed, not preserved as a parallel path.

## Consequences / rejected alternatives

- Rejected: keeping DART's full raw-disclosure view — valuable for an analyst wanting to see every exact filed line item, but keeps ~260 lines of per-company-variable-row merge logic alive; only formatting would have been simplified, not structure.
- Real, accepted trade-off: DART users lose visibility into raw disclosure line items that aren't among `DART_ACCOUNT_MAP`'s ~30 canonical keys (e.g. an unusual one-off disclosure line specific to one company/year). The canonical set already covers the standard IS/BS/CF line items both regions need for the Financial Metrics sheet (ADR 0021/0025).
- Consequence: `raw_by_year_dart` (currently threaded through `build_excel()` specifically to feed `_write_dart_raw_sheet`) becomes unnecessary for sheet-writing — DART's `year_data` dict (already computed via the 3-pass account matching in `dart_client.py`) is sufficient, same as EDGAR's. `raw_by_year` may still be retained in `dart_client.py`'s return value for other purposes (e.g. the QA pass's now-excluded CFS/OFS comparison, ADR 0020) but is no longer consumed by the Excel-writing path.
- Consequence: `_check_attribution_balance` (ADR 0016/0020's note about a future QA pass) operated on `_write_dart_raw_sheet`'s per-company raw row structure — with that function removed, this check has no current caller. Not restored or ported in this round (QA pass excluded per ADR 0020); noted so its removal isn't mistaken for an oversight.
