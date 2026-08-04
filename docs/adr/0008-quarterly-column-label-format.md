# 0008: Quarterly column label format — FY2024Q1

Status: Accepted

## Context

Existing annual output columns are labeled `FY2020`, `FY2021`, etc. (`excel_builder.py`, header row). Needed a consistent label format for quarterly columns. Options considered: `FY2024Q1`, `2024Q1` (no FY prefix), `1Q24` (Korean IB shorthand).

## Decision

Use `FY2024Q1` — keeps the existing `FYnnnn` convention and appends a quarter suffix, rather than introducing a second, inconsistent labeling scheme alongside the current one.

## Consequences / rejected alternatives

- Rejected: `2024Q1` — technically more correct (a single quarter isn't a "fiscal year"), but breaks visual/sort consistency with the existing annual columns in the same workbook.
- Rejected: `1Q24` — most familiar to Korean sell-side analysts, but diverges furthest from the app's existing convention and would need a translation step wherever `FYnnnn` is currently parsed/generated in `excel_builder.py`.
