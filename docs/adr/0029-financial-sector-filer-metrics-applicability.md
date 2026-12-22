# 0029: Financial-sector filers — industry-aware Financial Metrics applicability

Status: Accepted. Complements [ADR 0028](0028-restore-dart-raw-dump-supersedes-0026.md), which fixed the IS/BS/CF *statement* sheets for these companies but left the Financial Metrics sheet (and everything downstream of it) unchanged.

## Context

Running the extractor on NH투자증권 (2026-09-21) produced a Financial Metrics sheet that was almost entirely empty, while the raw IS/BS/CF sheets were complete. Investigation found two distinct failure modes, both rooted in `calc_metrics` and `DART_ACCOUNT_MAP` assuming an industrial chart of accounts:

1. **Empty.** NH discloses no total-revenue line (only 수수료수익, 이자수익, 금융상품손익 separately), so `revenue` never matches and every revenue-dependent ratio is blank. COGS, inventory, receivables/payables, DSO/DPO/DIO/CCC, current ratio and EBITDA (no 감가상각비 line) don't exist for a securities firm at all.
2. **Filled but meaningless** — worse than blank. 순차입금 was `발행사채 − cash`, ignoring NH's 18.9조 of 차입부채; FCF and 이자보상배율 were computed from operating cash flow and interest expense that at a broker are trading-asset flows and an operating cost. Other securities firms (SK증권, 한국투자증권) showed values from the 9/9 financial-sector map fallbacks (`영업비용`→cogs, a component line → revenue) yielding gross margin 3.4% and FCF ratio 561%.

The SAP Value Proposition sheet — presales-facing — consumed these values and headlined NH with "FCF 적자 (-₩5.4조), ⚠ High", plus manufacturing/inventory/procurement claims from its fixed text. That turns a metrics defect into a false statement in front of a customer.

## Decision

Applies to DART annual and DART quarterly mode. See the glossary for **Financial-sector filer** and **N/A cell**.

1. **Phasing.** Phase A (this ADR): accuracy and honesty — never emit a wrong number, always say why a cell is empty. Phase B (later): financial-sector metric set with a real definition of operating revenue (영업수익), a financial-sector SAP knowledge base, and re-review of the 9/9 fallbacks.
2. **Identification.** By DART `company.json` industry code, KSIC divisions 64–66. Lookup failure → *unclassified*, extraction proceeds as before; classification never blocks a run.
3. **Representation.** Metric values stay numeric-or-`None` (no sentinel strings). A sector × metric rule table, with a reason per entry, decides applicability; the writer renders `N/A` for non-applicable cells and `–` for applicable-but-missing. Reasons also surface as Cover footnotes and are readable by downstream consumers.
4. **SAP Value Proposition sheet is not generated** for Financial-sector filers; Cover states why. Rejected: generating it with N/A-gated triggers (leaves generic content only, and any missed fixed string leaks an industrial claim).
5. **Rule table.** Keep: 영업이익, 당기순이익, 판관비, 유형자산, 자산총계, ROE, ROA, 부채비율 (with a leverage footnote — 600–800% is structurally normal). N/A as inapplicable: 매출원가, 원가비율, 매출총이익률, 매출채권, 매입채무, 재고자산, DSO, DPO, DIO, CCC, 유동비율, R&D집약도, 유형자산활용율. N/A as misleading: FCF, FCF비율, 순차입금, 이자보상배율, EBITDA, EBITDA마진, CapEx집약도. **N/A pending phase B:** 매출, 영업이익률, 순이익률, 판관비율, 매출성장률 — label matching cannot guarantee a *total* revenue line (SK증권's 매출 was smaller than its 이자수익 alone), and the golden dataset can't verify it.
6. **`sga` fallbacks.** Component/analog fallbacks (인건비, 대손상각비, 기타의영업비용, 종업원급여비용, 사업비, …) are removed from `DART_ACCOUNT_MAP["sga"]`; only true aliases remain, absent → `–`. The other 9/9 additions stay, marked as phase B review candidates, because the rows they feed are now N/A.
7. **DART response classification.** `000` ok; `013` genuine no-data (Cover warning as before; CFS→OFS fallthrough only if both are `013`); `020/800/900`/network are transient (backoff retry, then a distinct "조회 실패" on Cover, never an OFS fallthrough); `010/011/012/901` are credential errors (abort with a clear message). The CFS/OFS basis used per year is recorded on Cover. Independent of items 1–6; implemented as a separate task. The transient-failure hazards are theoretical — not observed in this investigation.
8. **Scope.** EDGAR excluded: SIC ≠ KSIC, bank XBRL tags differ, and there's no US financial-sector ground truth. US banks/insurers keep the old behavior; Cover does not currently flag it.
9. **Verification.** Offline fixture tests (NH FY2023 recorded DART response; 삼성전자 as unchanged-output control; status-code mocks) plus golden-dataset additions (NH, `sga` expected values) admitted only after independent cross-checking.

## Consequences

- Financial-sector filers' Metrics sheets are deliberately sparse in phase A (8 kept rows). That's the price of "no wrong numbers"; phase B recovers the revenue family.
- Any new metric row must be classified in the rule table for Financial-sector filers, or it silently defaults to applicable.
- The 9/9 fallbacks that stay in the map are known-hazardous as *standalone* values; they're only safe because the rows they feed are N/A for classified filers. An unclassified financial filer (lookup failure) still gets them.
- ADR 0028's "non-standard-chart-of-accounts industries" is now the defined term Financial-sector filer, limited to KSIC 64–66 — REITs and other non-64–66 filers from that discovery set are not covered.
