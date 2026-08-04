# 0014: Evals harness for the extraction pipeline

Status: Accepted

## Context

User proposed (external ideation) an evals harness so changes to `DART_ACCOUNT_MAP`/EDGAR concept maps can be verified against a golden dataset before being trusted — paired with #2 (ontology-discovery agent, ADR 0015) as the safety net for its proposed changes. No prior test infrastructure exists in this repo (no `tests/`, no pytest dependency).

## Decision

- **Golden dataset**: built from scratch, not pre-existing. Claude selects 5-10 companies chosen specifically for edge-case coverage of the account map (e.g. split SG&A like LG Innotek, OFS-fallback-required companies, 반기순이익/분기순이익 alias labels, 2-3 EDGAR/US companies) rather than user-nominated companies — maximizes what the harness actually catches.
- **Build process**: extract each selected company with the current pipeline, user manually eyeballs/corrects the output once, that becomes the frozen golden baseline.
- **Trigger**: manual script (e.g. `python run_evals.py`), run by the user before accepting an account-map change (whether self-authored or proposed by the ontology-discovery agent, ADR 0015). Not pytest, not CI — this is a single-user local desktop tool without existing test/CI infrastructure; adding either would be disproportionate to the actual need.
- **Diff tolerance**: small tolerance (~0.1%), not exact match — guards against false failures from FX-rate drift (live `yfinance` rates) or floating-point rounding, while still catching real extraction breakage.

## Consequences / rejected alternatives

- Rejected: pytest suite — more standard, but adds a new dependency and test-framework overhead disproportionate to a manual, single-user review workflow.
- Rejected: GitHub Actions CI wiring — this repo's only existing CI (`.github/workflows/build.yml`) is a manual-trigger PyInstaller build, not a push-triggered gate; there's no existing CI culture here to extend.
- Rejected: exact-match diffing — would produce spurious failures purely from FX rate movement between golden-dataset creation and a later eval run, unrelated to whether the account map itself is correct.
- Open implementation detail (not yet decided): whether the golden dataset stores pre-FX-conversion native-currency figures (sidesteps FX drift entirely for non-KRW companies) vs. post-conversion KRW figures relying on the 0.1% tolerance — to be resolved during implementation.
