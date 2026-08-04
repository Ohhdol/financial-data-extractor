# 0010: Quarterly growth metric — YoY same-quarter

Status: Accepted

## Context

The existing Revenue Growth (and other margin-trend) metrics compare consecutive years. In quarterly mode, the comparison basis needed deciding: same-quarter-prior-year (YoY) vs. sequential prior-quarter (QoQ).

## Decision

Use YoY same-quarter comparison (e.g. Q2'24 vs Q2'23) as the default growth calculation in quarterly mode.

## Consequences / rejected alternatives

- Rejected: QoQ sequential — conflates real growth with seasonality (e.g. a retailer's Q4-to-Q1 drop isn't "declining," it's seasonal), less useful for trend analysis.
- Rejected: showing both — adds a second column set for marginal value against the added complexity; can be reconsidered later if requested.
- Consequence: requires the quarter range (ADR 0007) to fetch one extra year further back than requested, so the earliest requested quarter still has a same-quarter-prior-year to compare against.
