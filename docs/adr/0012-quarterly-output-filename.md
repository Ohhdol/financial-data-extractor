# 0012: Quarterly output filename uses FYnnnnQn format

Status: Accepted

## Context

Existing filename convention: `<Company>_<StartYear>_<EndYear>_<Timestamp>.xlsx`. Needed a quarterly-mode equivalent.

## Decision

`<Company>_FY2024Q1_FY2025Q2_<Timestamp>.xlsx` — reuses the column label format from ADR 0008 directly in the filename.

## Consequences / rejected alternatives

- Rejected: keeping a year-only filename (`<Company>_2024_2025_<Timestamp>.xlsx`) for quarterly exports — would make quarterly and annual outputs for the same company/year range indistinguishable by filename alone, and require opening the file to know the actual granularity.
