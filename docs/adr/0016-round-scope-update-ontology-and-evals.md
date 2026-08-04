# 0016: Round scope updated — add evals harness + ontology-discovery agent

Status: Accepted

## Context

ADR 0001 originally scoped this round to quarterly financial lookup only, with division-filtering deferred. Mid-session, user proposed four additional features (post-extraction QA agent, LLM-assisted account-map discovery/"self-maintaining ontology", an evals harness, embedding-based company search). These are a genuinely separate axis of work from quarterly lookup — they target extraction-pipeline reliability, not the quarterly feature itself.

## Decision

Amend the round scope: keep quarterly lookup (0001, 0004, 0006-0012), Yahoo removal (0002), DART key config (0003), and Excel consolidation (0005, 0013) as-is. Add the evals harness (0014) and ontology-discovery agent (0015) to this same round, since they form one dependent system (the discovery agent's proposals are only trustworthy once the evals harness can regression-check them). Defer the post-extraction reconciliation QA agent (idea #1) and embedding-based company search (idea #4) to a future round, alongside division-filtering (0001).

## Consequences / rejected alternatives

- Rejected: building all 4 new ideas now — the reconciliation QA agent and embedding search are independently useful but not coupled to the ontology/evals pair, and would have expanded this round indefinitely.
- Rejected: keeping the round exactly as originally scoped and pushing all 4 new ideas to later — user explicitly wants the ontology+evals pair now, having identified it as the direct answer to the actual recurring frustration (manual account-map patching after silent extraction failures).
- Confirmed intentional (not an oversight): the ontology-discovery agent's "DART only" scope (ADR 0015) mirrors this round's "DART only" scope for quarterly lookup (ADR 0009) — both are DART-first calls. Extending discovery to EDGAR's `CONCEPTS` map is deferred to a future round alongside 사업부문 filtering, the reconciliation QA agent, and embedding-based company search.
- Consequence: this round's build order should put the evals harness (0014) before the ontology-discovery agent (0015) — the golden dataset and diff script need to exist before the discovery agent's first proposal can be safely evaluated.
