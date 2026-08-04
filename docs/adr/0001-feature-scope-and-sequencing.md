# 0001: Feature scope and sequencing

Status: Accepted

## Context

Two candidate features were proposed: (1) quarterly financial lookup (분기별 재무조회) and (2) business-division-only extraction (사업부만 발라내기). Both touch the DART/EDGAR clients and the Excel output; building both at once risked conflating unrelated design decisions.

## Decision

Build quarterly financial lookup first, as a complete round. Business-division extraction is deferred to a separate round — its actual shape is not yet settled (see below) and needs further ideation before implementation starts.

## Consequences / rejected alternatives

- Rejected: building both simultaneously — would have mixed two independently-risky designs into one implementation pass.
- Rejected: division-filter first — quarterly lookup has a clearer, already-verified data path (DART report codes), making it the safer first step.
- Division extraction, on initial framing, was assumed to mean "structured Excel export broken out by business division." Per the user, the actual want is closer to: user uploads a downloaded 사업보고서 (business report) and does natural-language Q&A/chat about a specific business segment — not a structured export. This is unconfirmed and explicitly not to be started until a dedicated ideation round.
