# 0017: Deliver this round as one feature branch / one PR

Status: Accepted

## Context

This round now spans: Yahoo Finance removal (0002), DART key config (0003), Excel sheet consolidation (0005, 0013), quarterly financial lookup (0004, 0006-0012), evals harness (0014), and the ontology-discovery agent (0015). Needed to decide whether to ship as one PR or several sequenced smaller ones.

## Decision

Ship as a single feature branch and single PR.

## Consequences / rejected alternatives

- Rejected: multiple sequenced PRs — lower per-PR review burden, but these pieces are genuinely interdependent (evals harness must exist before the ontology agent's proposals are trustworthy; the Excel refactor touches the same `excel_builder.py` code path the quarterly feature's new `FY2024Q1`-style columns write through), so a mid-sequence merge could leave the repo in a half-working state between PRs.
- This is a single-user repo (no team review queue to unblock), which reduces the usual cost/benefit case for splitting into reviewable chunks.
