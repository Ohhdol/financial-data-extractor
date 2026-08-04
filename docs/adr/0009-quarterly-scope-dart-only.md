# 0009: Quarterly lookup — DART only this round, EDGAR deferred

Status: Accepted

## Context

User's initial preference was both DART and EDGAR quarterly in this round. Investigation of `modules/edgar_client.py` found quarterly is not an extension of existing code but a new capability:
- `_extract_annual_series()` (line 388) hard-filters to `form == "10-K"` and `_is_full_year()` (line 364, 330–400 day span check) — it actively excludes non-annual records; there's no quarterly path to extend.
- EDGAR has no clean per-period signal like DART's `reprt_code`. Detecting a "discrete quarter" vs. "YTD" XBRL fact requires inferring from date-span length (~80–100 days), and tagging consistency across companies is not guaranteed.
- Q4 is never directly filed (companies file 10-Q for Q1–Q3 only). Q4 must always be derived as `Annual(10-K) − Q1 − Q2 − Q3`, chaining two filing types — a strictly higher error surface than DART, where every quarter (including Q4/annual) has an actual filed report to check against.

Verified against code before accepting (line numbers and function names confirmed via grep against `edgar_client.py`).

## Decision

Ship DART quarterly only in this round. EDGAR quarterly is real, separate scope — deferred to a fast-follow round once the DART implementation (and its cumulative-to-discrete subtraction logic, ADR 0004) is proven out.

## Consequences / rejected alternatives

- Rejected: building both now — EDGAR quarterly's XBRL date-span inference and Q4-derivation-from-two-filing-types are materially riskier than "add a report code," not appropriately scoped into the same round as DART.
- Consequence: GUI period-type dropdown (ADR 0006) — quarterly option should be gated to DART only for now (disabled or hidden when region/source = EDGAR), to avoid silently offering a capability that doesn't exist yet.
