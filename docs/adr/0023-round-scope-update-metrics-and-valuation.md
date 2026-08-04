# 0023: Round scope updated — Financial Metrics expansion + minimal price lookup

Status: Accepted

## Context

Following ADR 0020 (QA/reconciliation pass excluded), user proposed expanding the Financial Metrics sheet (ADR 0021) and, as a dependent sub-decision, a minimal price lookup for EV/EBITDA (ADR 0022) — both scoped and confirmed in this same conversation.

## Decision

Add ADR 0021 (Financial Metrics expansion) and ADR 0022 (minimal price lookup) to this round's scope, alongside the already-established: Yahoo removal (0002), key config (0003), Excel consolidation (0005, 0013, 0018), quarterly lookup (0004, 0006-0012), TTM generalization (0019), evals harness (0014), ontology-discovery agent (0015).

## Consequences / rejected alternatives

- Noted for future-round context: the excluded QA/reconciliation pass (ADR 0020) was meant to check, among other things, implausible YoY swings across the metric set. Once ADR 0021's expanded metrics exist, a future QA pass (if revisited) should evaluate swings across the fuller set (e.g. Debt Ratio, Current Ratio), not just revenue/net income — flagged here so it isn't lost, not acted on this round since ADR 0020 excluded the feature itself.
- This round's scope is now: Yahoo removal, key config, Excel consolidation, quarterly lookup, evals harness, ontology-discovery agent, Financial Metrics expansion, minimal EV/EBITDA price lookup — delivered as one branch/PR (ADR 0017).
