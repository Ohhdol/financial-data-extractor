# 0007: Quarter range specified as start(year,quarter) → end(year,quarter)

Status: Accepted

## Context

Follow-on to 0006 (period-type dropdown). Needed to decide how the quarter range itself is specified once "분기" is selected: a continuous multi-year quarter range, vs. picking quarters within a single selected year.

## Decision

Quarter mode uses a continuous range: start year+quarter → end year+quarter (e.g. 2023 Q2 → 2024 Q3), mirroring the existing annual start-year/end-year pattern at quarter granularity. This can span multiple years in one request.

## Consequences / rejected alternatives

- Rejected: single-year-then-pick-quarters — simpler widget but forces the analyst to make repeated requests to see a trend crossing a year boundary (e.g. Q3 2023 → Q2 2024), which is a common financial-analyst use case (trailing four quarters).
- Consequence: internal period representation becomes a list of (year, quarter) tuples in chronological order, generated from the two endpoints — the extraction/differencing logic (ADR 0004) iterates this list per source.
