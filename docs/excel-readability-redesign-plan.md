# Excel Readability Redesign — Phased Plan

Scope, priorities, and boundary decisions are recorded in [ADR 0027](adr/0027-report-ready-styling-scope-and-phasing.md). This document is the concrete, phase-by-phase implementation plan for a follow-up session. **No code has been changed yet** — this is the design only.

## Non-goals (this round)

- SAP Value Proposition sheet (ADR 0027 §1)
- Any new analytical content — YoY%, CAGR column, sparklines, Executive Summary sheet (ADR 0027 §3, parked)
- Threshold/traffic-light conditional formatting (ADR 0027 §9, parked — depends on the above)
- Font change (staying Calibri)
- Palette re-theme (staying navy IB palette)
- Print headers/footers, repeat rows, page numbering

## Phase 1 — Foundational consistency

**Goal**: mechanical, low-risk changes that apply uniformly via existing shared constants — no new decisions required to implement.

1. **Negative-number convention** — parentheses + red, everywhere a number format constant is used (`write_period_sheet`'s `_ROW_FMT` lookup already routes every canonical-sheet number through one of these):
   - `FMT_KRW`: `'#,##0'` → `'#,##0;(#,##0)'`
   - `FMT_EPS`: `'#,##0.00'` → `'#,##0.00;(#,##0.00)'`
   - `FMT_RATIO`: `'0.0x'` → `'0.0"x";(0.0"x")'`
   - `FMT_DAY`: `'0.0"일"'` → `'0.0"일";(0.0"일")'`
   - `FMT_PCT` / `FMT_PCT1`: already need a negative branch (`'0.00"%"'` → `'0.00"%";(0.00"%")'`, similarly for `FMT_PCT1`)
   - The red-font-for-negative logic already exists in `write_period_sheet` (`F_NUM_NEG if val < 0 else F_NUM`) — no change needed there, parentheses and red now both fire off the same `val < 0` check via format + font respectively.
   - Check `_generate_sap_analysis`'s `_fmt_krw`/`_fmt_pct` helpers are unaffected (they're SAP-sheet-only, out of scope) — don't touch them.

2. **Palette consistency audit** — no new colors, just verify:
   - Every fill/font in the in-scope sheets resolves through a `C_*`/`F_*`/`FILL_*` constant (no ad-hoc hex literals snuck into `_write_cover`, `write_period_sheet`, or `_write_raw_statement_sheet`).
   - Row-banding parity (`FILL_STRIPE` on even rows) stays visually continuous across section/blank rows in `write_period_sheet` — confirm the `r % 2` check in the row loop doesn't produce a banding "flip" that looks arbitrary after a section header or blank spacer row (blank rows currently `continue` without incrementing a separate visual-row counter, so banding parity is tied to absolute row number, not visible data-row count — verify this still reads as regular stripes, not confirm/fix if it already does).
   - Confirm `C_RED` used for negative numbers is the same red used nowhere else with a different meaning on these sheets (no dual meaning for one color).

3. **Sheet tab color-coding** — `ws.sheet_properties.tabColor = "<hex>"` (no `#` prefix) set right after each `wb.create_sheet(...)` call in `build_excel`:
   - Cover → `C_NAVY`
   - Income Statement / Balance Sheet / Cash Flow → same family color (e.g. `C_NAVY_MID`) so the three statement tabs read as one group
   - Financial Metrics → an accent distinct from the IS/BS/CF family (e.g. `C_NAVY_LIGHT`) so it visually stands out as "the analysis sheet" vs. "the statements"

**Acceptance check**: open the workbook in Excel/LibreOffice — negative values show red + parenthesized on every in-scope sheet including Financial Metrics; tabs are visibly grouped by color; no stripe pattern looks broken around section headers.

## Phase 2 — Raw-dump sheet visual parity

**Goal**: bring `_write_raw_statement_sheet` (the DART unmapped-account dump) to the same table quality as the canonical sheets, without inventing semantics it doesn't have (ADR 0027 §8).

**Status: implemented, revised once after visual review.** The first pass kept the original long/tidy shape (연도/계정명/금액 as three columns, one row per account per year) and only added chrome around it. Reviewing an actual rendered sample workbook showed this didn't read consistently next to the canonical sheets — real feedback: pivot it to the same accounts-as-rows / years-as-columns shape as everything else.

Implemented shape: `_write_raw_statement_sheet` now collects the union of account labels across years (first-seen order), builds `row_defs`/`values` in the same shape `write_period_sheet` already expects, and delegates to it directly — title bar, header row, zebra stripe, freeze panes, print defaults, and the parens+red negative convention all come for free, no styling code duplicated between the two writers. Every row is row_type `"data"` — still no total/subtotal detection (ADR 0027 §8 still holds, just applied to a differently-shaped table). The now-unneeded "year-boundary divider" concept from the original long-format design was removed entirely — pivoting to years-as-columns made it moot, there's no longer a "block per year" to divide.

Known consequence: an account only lands in the same row across years when DART discloses it under the exact same label each year. A label that changes year to year produces two separate rows rather than merging — expected, since merging would require the semantic mapping this mode deliberately doesn't have.

**Acceptance check**: a raw-dump-mode workbook's IS/BS/CF sheets look structurally identical to the canonical-mode sheets (accounts down, years across, same header/banding/borders/number format), while every account row still looks equal — no row looks "promoted" to a total. ✅ Verified against a sample workbook with 2 years of raw DART-style data.

## Phase 3 — Print baseline

**Goal**: minimal print-safety so opening any in-scope sheet in Print Preview / exporting to PDF doesn't produce a broken layout (columns cut off mid-page). Not a full print redesign (ADR 0027 §2).

Add a small shared helper, called once per in-scope worksheet at the end of its writer function:

```python
def _apply_print_defaults(ws, last_row: int, last_col: int) -> None:
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0  # unlimited pages tall, but never wider than 1 page
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:{get_column_letter(last_col)}{last_row}"
```

Call sites: end of `write_period_sheet` (covers Income Statement / Balance Sheet / Cash Flow / Financial Metrics canonical mode), end of `_write_cover`, end of `_write_raw_statement_sheet`. Each already knows its own last row/column (or it's trivially derivable from existing loop variables), so no new bookkeeping is needed.

**Acceptance check**: Print Preview on every in-scope sheet shows all columns fitting one page-width, with no headers/footers/page-number expectations (explicitly not part of this phase).

## Phase 4 — Deferred (needs a follow-up decision session)

Blocked on resolving which lightweight analytical content to add (ADR 0027 §3). Open questions to bring to that session:

1. Which of: YoY% column per line item, a CAGR summary column, trend sparklines, an Executive Summary sheet — one, several, or a sequenced combination?
2. If YoY% columns: interleaved between period columns, or a single trailing delta column? Sign/color convention for growth vs. decline?
3. Once analytical content is decided, revisit conditional/threshold formatting (ADR 0027 §9) — needs per-KPI, per-industry threshold values supplied by the user (e.g., what debt ratio counts as "high" for a given sector), which wasn't available this session.

Do not start Phase 4 implementation without a resolution to question 1 first — it changes the column/sheet layout that Phases 1–3 style, so sequencing it last avoids re-styling churn.
