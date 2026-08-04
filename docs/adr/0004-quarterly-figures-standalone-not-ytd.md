# 0004: Quarterly figures shown as standalone, not YTD cumulative

Status: Accepted

## Context

DART's quarterly report codes (11013 Q1, 11012 half-year, 11014 Q3) return year-to-date cumulative figures, not standalone-quarter figures — e.g. the half-year report's income statement shows H1 total, not Q2 alone. Showing raw cumulative values under a quarter label would be misleading.

## Decision

Derive standalone-quarter values by subtracting the prior cumulative period from the current one (Q2 = H1 cumulative − Q1 cumulative, Q3 = 9-month cumulative − H1 cumulative, Q4 = annual − 9-month cumulative). This subtraction applies **only to flow accounts** (income statement, cash flow — activity-over-a-period accounts). **Balance sheet accounts are point-in-time snapshots and must never be subtracted** — always shown exactly as disclosed for that period-end.

## Consequences / rejected alternatives

- Rejected: showing raw YTD cumulative figures under quarter labels — rejected as misleading to the financial-analyst end user.
- This is not a style preference but a correctness constraint: subtracting balance-sheet snapshots between periods would produce meaningless numbers (e.g. "change in total assets" mislabeled as "Q2 total assets").
- Applies to DART. EDGAR's quarterly handling (10-Q, `fp='FY'` mistagging guard already present in `edgar_client.py:364-388`) needs separate verification of whether EDGAR quarterly filings are already standalone or also cumulative — open item for the EDGAR quarterly implementation, not yet resolved.
