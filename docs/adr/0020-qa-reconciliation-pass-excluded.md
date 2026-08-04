# 0020: Post-extraction QA/reconciliation pass — excluded from this round

Status: Accepted

## Context

The post-extraction QA/reconciliation pass (originally deferred per ADR 0001/0016 alongside the reconciliation-agent idea) was reconsidered for inclusion in this round. Scoping proceeded through: existing-code check (`_check_attribution_balance` in `excel_builder.py:536` found to check a narrower identity — parent+NCI=total — than the assets=liabilities+equity example originally given, and to be embedded in the Excel-writing path rather than a standalone check), CFS/OFS fetch-behavior tradeoff (resolved: always fetch both, OFS feeding QA comparison only, CFS staying the source of truth for output), trigger mechanism (resolved: automatic in-process, every extraction), and check-type scope (resolved: structural identities DART+EDGAR, confidence flags DART-only). The output-format question, however, did not resolve cleanly even after surfacing a third option (dedicated in-workbook "QA Flags" sheet) beyond the original two (separate review file, inline GUL log) — none felt like a clean fit once weighed against each other.

## Decision

Exclude the QA/reconciliation pass from this round. It returns to deferred status, alongside 사업부문 filtering and embedding-based company search (per ADR 0016).

## Consequences / rejected alternatives

- Reverted: the "always fetch both CFS and OFS" decision — that change was solely motivated by feeding this QA pass's CFS/OFS comparison check. With the QA pass excluded, there's no consumer for a forced OFS fetch. `dart_client.py`'s existing behavior (`FS_DIV_ORDER` loop, `break` on first success — CFS preferred, OFS fetched only as a fallback when CFS fails) is unchanged.
- `_check_attribution_balance` stays exactly where it is (`excel_builder.py`), not extracted into a new QA module — there's no QA module being built this round to extract it into.
- Not rejected outright — this can be revisited in a future round with a cleaner run at the output-format question specifically, once it's not being decided under the pressure of an already-large round.
