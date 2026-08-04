# 0006: GUI period-type switch via dropdown

Status: Accepted

## Context

Needed a way for the analyst to choose annual vs. quarterly lookup in the tkinter GUI. Candidates considered: dropdown, checkbox, separate tab/button.

## Decision

Add a period-type dropdown ("연간" / "분기") next to the existing start/end year fields. Selecting "분기" reveals quarter-range inputs in place of (or alongside) the plain year-range inputs.

## Consequences / rejected alternatives

- Rejected: checkbox — works for a binary toggle today but reads awkwardly if a third period type is ever added.
- Rejected: separate tab/button — would duplicate the existing form rather than reusing it, more code to maintain for two workflows that share most fields (company, region, source).
- Chosen because it's the most extensible if more period granularities are added later, and keeps one unified form.
