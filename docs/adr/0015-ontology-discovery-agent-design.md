# 0015: LLM-assisted account-map discovery agent

Status: Accepted

## Context

User's actual recurring pain (per `dart_client.py`'s "Pass 3: rename/alias fallback" comment) is that when a Korean company renames a disclosed account label, extraction silently drops the value until the user notices and manually patches `DART_ACCOUNT_MAP`. Proposed (external ideation, user's stated top pick): an agent that proactively scans raw DART responses, identifies labels that don't match any known canonical concept, and proposes additions — never auto-merged, always human-reviewed. Depends on the evals harness (ADR 0014) existing first, so proposed changes can be regression-checked before acceptance.

## Decision

- **LLM**: Anthropic API (Claude), consistent with the rest of the toolchain. API key stored the same gitignored-local-config way as the DART key (ADR 0003).
- **Trigger**: manual script (e.g. `python discover_accounts.py`), run on-demand — not wired into every extraction (would add LLM latency/cost to every run) and not scheduled (no scheduler infra for a desktop tool).
- **Input scope**: samples ~50 companies per run, restricted to DART entities with a non-empty `stock_code` (i.e. actually listed on KOSPI/KOSDAQ, ~2,500 of DART's 90,000+ total registered entities) — not the full corp registry. `fetch_corp_list()` (`dart_client.py:177-192`) currently does zero filtering and only extracts `corp_name`/`corp_code`; it needs to also extract `stock_code` and filter on it, since the unfiltered registry is dominated by dissolved/unlisted/bond-only entities with no 사업보고서 to sample from — those would just return "데이터 없음" and waste the API call. Known minor inefficiency, not a blocker: some companies have separately-listed common/preferred share classes (e.g. 삼성전자 / 삼성전자우) as distinct `corp_code` entries, so the true unique-company count is somewhat under ~2,500 — worst case the agent samples the same company's labels twice across runs, harmless.
- **Map scope**: DART's `DART_ACCOUNT_MAP` only. EDGAR's XBRL `us-gaap:` taxonomy is standardized and drifts far less than DART's free-text Korean labels — the actual pain point is DART-specific.
- **Anthropic API key storage**: same gitignored config file as the DART key (`dart_config.json` from ADR 0003), as a separate field — not a second secret-storage mechanism.
- **Output**: writes a generated review file (e.g. `proposed_account_map_changes.md`) listing each proposed label → canonical-concept mapping with the raw context it was found in. For each proposed mapping, the script simulates applying it and re-runs the golden-dataset extraction (ADR 0014), including the pass/fail/regression result inline next to that proposal — so "here's what's proposed" and "here's whether it breaks anything" are seen together, not as a separate step the user could skip. User reviews the file and manually copies accepted entries into `DART_ACCOUNT_MAP` — the agent does not edit `dart_client.py` directly. The inline check and the standalone evals script (for manual `DART_ACCOUNT_MAP` edits made outside the discovery flow) share one underlying diff function, so the two paths can't drift apart.

## Consequences / rejected alternatives

- Rejected: inline/every-extraction trigger — cost and latency disproportionate to how often real renames actually occur.
- Rejected: scanning only previously-queried companies — narrower, would miss renames at companies the user hasn't touched yet, undermining the "catch it before it breaks" goal.
- Rejected: interactive CLI auto-writing accepted entries into source — faster to apply, but the review-file approach was chosen to keep the "never auto-merged" guarantee unambiguous (no code path where the script itself edits `dart_client.py`).
- Consequence: workflow becomes: run discovery script (which runs the evals check inline per proposal) → review generated file, which already shows regression status per proposal → manually add accepted entries to `DART_ACCOUNT_MAP` → commit. The standalone evals script remains available for hand-authored `DART_ACCOUNT_MAP` edits made outside this flow.
- Rejected: sampling from DART's unfiltered full corp registry (~90,000+ entities) — dominated by dissolved/unlisted/bond-only entities with no financial statements to sample, would waste most API calls on "데이터 없음" responses.
- New dependency: requires an Anthropic API key and associated per-run cost, on top of the existing DART API key requirement.
