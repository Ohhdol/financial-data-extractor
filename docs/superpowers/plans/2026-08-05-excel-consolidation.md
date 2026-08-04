# Excel Sheet Consolidation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Replace `excel_builder.py`'s per-sheet hand-crafted styling and DART/EDGAR dual-path sheet construction with one generic, opaque-column table-writer, and switch the Financial Metrics sheet from live Excel formulas to literal Python-computed values.

**Architecture:** One `write_period_sheet()` function (bold header, thin borders, KRW number format, frozen panes, autofit width) replaces `_write_statement_sheet`, `_write_dart_raw_sheet`, `_dart_map_std_keys`, `_check_attribution_balance`, and `_write_metrics_sheet`. DART and EDGAR both render through the same fixed `IS_LAYOUT`/`BS_LAYOUT`/`CF_LAYOUT` canonical row definitions. The Financial Metrics sheet is built from `financial_metrics.calc_metrics()` output (previously dead code, never called) instead of hand-built Excel formulas. The SAP Value Proposition sheet (`_write_sap_sheet`, `_generate_sap_analysis`) is untouched.

**Tech Stack:** Python, openpyxl, pandas, pytest (openpyxl workbooks are fully testable in-memory without a display — no tkinter dependency for this plan).

## Global Constraints

**REQUIRED CITATION — quote this verbatim wherever this plan's tasks touch column headers, do not paraphrase from memory:**

> ADR 0018: "The generic table-writer takes column headers as pre-formatted, opaque display strings — it does not know or care whether a given period is annual or quarterly. Period-label formatting (`FY2020` vs. `FY2024Q1`) happens upstream, in whichever layer builds the DataFrame passed to the writer."

- This plan only builds annual-mode column labels (`FY2020`, `FY2021`, ...). Quarterly labels (`FY2024Q1`) are Plan 3's concern — the writer must not assume anything about label *shape*, only that labels are opaque strings, so Plan 3 can reuse it unchanged.
- SAP Value Proposition sheet (`_write_sap_sheet`, `_generate_sap_analysis`, `_write_sap_sheet`'s helper closures) is explicitly out of scope — do not modify (ADR 0005).
- `modules/dart_client.py`, `modules/edgar_client.py` are out of scope for this plan (only their existing `year_data` output shape is consumed).
- Existing color/font constants (`C_NAVY`, `FILL_STRIPE`, etc., `excel_builder.py:26-91`) may be reused where they still serve the *simplified* style (e.g. a header fill), but no new per-account-name conditional styling may be added.

---

### Task 1: Generic period-table writer — core rendering, no snapshot column yet

**Files:**
- Modify: `modules/excel_builder.py` (add new function near `_write_statement_sheet`, keep existing helpers `_s`, `_merge_fill`, `_col_width`, `_row_height`, `_no_gridlines`)
- Test: `tests/test_write_period_sheet.py`

**Interfaces:**
- Produces:
  ```python
  def write_period_sheet(
      ws,                                  # openpyxl worksheet
      title: str,
      company: str,
      period_labels: list[str],            # opaque strings, e.g. ["FY2020", "FY2021"]
      row_defs: list[tuple],               # (key: str|None, label: str, row_type: str, fmt: str)
                                            # row_type in {"data","total","subtotal","section","blank"}
                                            # fmt in {"krw","pct","day","ratio","eps"}
      values: dict[str, dict[str, Optional[float]]],   # {period_label: {key: value}}
      extracted_at: str,
      unit_label: str = "단위: 백만원",
  ) -> None
  ```

- [ ] **Step 1: Write the failing test**

```python
# tests/test_write_period_sheet.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook
from modules.excel_builder import write_period_sheet


def test_write_period_sheet_renders_title_and_period_headers():
    wb = Workbook()
    ws = wb.active
    row_defs = [
        ("revenue", "매출액 (Revenue)", "total", "krw"),
        ("cogs", "매출원가 (COGS)", "data", "krw"),
    ]
    values = {
        "FY2020": {"revenue": 1000.0, "cogs": 600.0},
        "FY2021": {"revenue": 1200.0, "cogs": 650.0},
    }
    write_period_sheet(
        ws, "손익계산서 (Income Statement)", "테스트기업",
        ["FY2020", "FY2021"], row_defs, values, "2026-08-05 12:00:00",
    )
    assert "테스트기업" in ws.cell(row=1, column=1).value
    assert "손익계산서" in ws.cell(row=1, column=1).value


def test_write_period_sheet_writes_correct_values_and_labels():
    wb = Workbook()
    ws = wb.active
    row_defs = [("revenue", "매출액 (Revenue)", "total", "krw")]
    values = {"FY2020": {"revenue": 1000.0}, "FY2021": {"revenue": 1200.0}}
    write_period_sheet(
        ws, "IS", "회사", ["FY2020", "FY2021"], row_defs, values, "2026-08-05",
    )
    # Row 2 = period header row, Row 3 = first data row (see Step 3 layout)
    header_row = [c.value for c in ws[2]]
    assert "FY2020" in header_row
    assert "FY2021" in header_row
    data_row = [c.value for c in ws[3]]
    assert 1000.0 in data_row
    assert 1200.0 in data_row


def test_write_period_sheet_blank_row_type_stays_empty():
    wb = Workbook()
    ws = wb.active
    row_defs = [
        ("revenue", "매출액", "total", "krw"),
        (None, "", "blank", "krw"),
        ("cogs", "매출원가", "data", "krw"),
    ]
    values = {"FY2020": {"revenue": 1000.0, "cogs": 600.0}}
    write_period_sheet(ws, "IS", "회사", ["FY2020"], row_defs, values, "2026-08-05")
    # blank row (row 4, since row 3 = revenue) must have no label text
    assert ws.cell(row=4, column=1).value in (None, "")


def test_write_period_sheet_missing_value_renders_dash():
    wb = Workbook()
    ws = wb.active
    row_defs = [("revenue", "매출액", "total", "krw")]
    values = {"FY2020": {}}  # revenue missing for this period
    write_period_sheet(ws, "IS", "회사", ["FY2020"], row_defs, values, "2026-08-05")
    assert ws.cell(row=3, column=2).value == "–"


def test_write_period_sheet_pct_row_uses_pct_number_format():
    wb = Workbook()
    ws = wb.active
    row_defs = [("margin", "영업이익률", "data", "pct")]
    values = {"FY2020": {"margin": 12.5}}
    write_period_sheet(ws, "IS", "회사", ["FY2020"], row_defs, values, "2026-08-05")
    assert "%" in ws.cell(row=3, column=2).number_format
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_write_period_sheet.py -v`
Expected: FAIL with `ImportError: cannot import name 'write_period_sheet'`

- [ ] **Step 3: Write minimal implementation**

Add to `modules/excel_builder.py`, near the existing `_write_statement_sheet` (it will replace it in Task 3 — add alongside for now):

```python
_ROW_FMT = {"krw": FMT_KRW, "pct": FMT_PCT, "day": FMT_DAY,
            "ratio": FMT_RATIO, "eps": FMT_EPS}


def write_period_sheet(
    ws,
    title: str,
    company: str,
    period_labels: list[str],
    row_defs: list[tuple],
    values: dict[str, dict],
    extracted_at: str,
    unit_label: str = "단위: 백만원",
) -> None:
    """Generic table writer: opaque period-label columns, minimal uniform style.

    Layout: row 1 = title, row 2 = period headers, row 3+ = data rows.
    row_defs: (key, label, row_type, fmt). row_type in
    {"data","total","subtotal","section","blank"}; blank rows are skipped
    (no key lookup). fmt selects the number format for that row's cells.
    """
    _no_gridlines(ws)
    n_cols = 1 + len(period_labels)

    _row_height(ws, 1, 22)
    _merge_fill(ws, 1, 1, n_cols, f"{title}  |  {company}  |  {unit_label}",
                F_TITLE, FILL_NAVY, AL)

    _s(ws, 2, 1, "계정과목", font=F_HDR, fill=FILL_NAVY_MID, align=AL, border=B_SECT)
    for j, label in enumerate(period_labels):
        _s(ws, 2, 2 + j, label, font=F_HDR, fill=FILL_NAVY_MID, align=AR, border=B_SECT)

    r = 3
    for (key, label, row_type, fmt) in row_defs:
        if row_type == "blank":
            _row_height(ws, r, 6)
            r += 1
            continue

        is_bold = row_type in ("total", "subtotal", "section")
        label_font = F_BOLD if is_bold else F_LABEL
        border = B_TOTAL if row_type == "total" else B_ROW

        _s(ws, r, 1, label, font=label_font, border=border, align=AL)

        if row_type == "section":
            r += 1
            continue

        for j, period_label in enumerate(period_labels):
            col = 2 + j
            val = values.get(period_label, {}).get(key) if key else None
            if val is None:
                _s(ws, r, col, "–", font=F_SMALL, border=border, align=AC)
            else:
                num_font = F_BOLD if is_bold else \
                    (F_NUM_NEG if val < 0 else F_NUM)
                _s(ws, r, col, val, font=num_font, border=border,
                   align=AR, fmt=_ROW_FMT.get(fmt, FMT_KRW))
        r += 1

    ws.column_dimensions["A"].width = 36
    for j in range(len(period_labels)):
        ws.column_dimensions[get_column_letter(2 + j)].width = 16
    ws.freeze_panes = ws.cell(row=3, column=2)
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_write_period_sheet.py -v`
Expected: PASS (5 passed)

- [ ] **Step 5: Commit**

```bash
git add modules/excel_builder.py tests/test_write_period_sheet.py
git commit -m "feat: add generic period-table writer for Excel sheets"
```

---

### Task 2: Extend the writer with an optional snapshot column (ADR 0024)

**Files:**
- Modify: `modules/excel_builder.py` (`write_period_sheet`)
- Test: `tests/test_write_period_sheet.py` (extend)

**Interfaces:**
- Modifies: `write_period_sheet(..., snapshot_label: Optional[str] = None, snapshot_values: Optional[dict] = None)`

**REQUIRED CITATION — quote verbatim:**

> ADR 0024 (as updated): "The DataFrame passed to the generic table-writer gets one additional column beyond the historical FY/quarter columns, labeled with the snapshot date rather than a period... Only the EV/EBITDA (and market cap, if displayed) rows get a value in that column... If price lookup fails entirely for a company... the writer omits the snapshot column entirely for that company's workbook, rather than emitting an empty trailing column with nothing in it."

- [ ] **Step 1: Write the failing test**

```python
# tests/test_write_period_sheet.py (append)

def test_write_period_sheet_renders_snapshot_column_when_provided():
    wb = Workbook()
    ws = wb.active
    row_defs = [
        ("revenue", "매출액", "total", "krw"),
        ("ev_ebitda", "EV/EBITDA", "data", "ratio"),
    ]
    values = {"FY2020": {"revenue": 1000.0}, "FY2021": {"revenue": 1200.0}}
    write_period_sheet(
        ws, "Metrics", "회사", ["FY2020", "FY2021"], row_defs, values, "2026-08-05",
        snapshot_label="시가총액 산정일: 2026-08-05",
        snapshot_values={"ev_ebitda": 8.4},
    )
    header_row = [c.value for c in ws[2]]
    assert "시가총액 산정일: 2026-08-05" in header_row
    # ev_ebitda is row 4 (row 3 = revenue); snapshot col is last column (4)
    assert ws.cell(row=4, column=4).value == 8.4
    # revenue row's snapshot cell must stay blank — revenue isn't a snapshot metric
    assert ws.cell(row=3, column=4).value in (None, "–")


def test_write_period_sheet_omits_snapshot_column_when_label_is_none():
    wb = Workbook()
    ws = wb.active
    row_defs = [("revenue", "매출액", "total", "krw")]
    values = {"FY2020": {"revenue": 1000.0}}
    write_period_sheet(
        ws, "Metrics", "회사", ["FY2020"], row_defs, values, "2026-08-05",
        snapshot_label=None, snapshot_values=None,
    )
    # only 1 period column + label column = 2 total columns; nothing in column 3
    assert ws.cell(row=2, column=3).value is None
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_write_period_sheet.py -v`
Expected: FAIL — `write_period_sheet()` doesn't accept `snapshot_label`/`snapshot_values` kwargs yet

- [ ] **Step 3: Write minimal implementation**

Modify the `write_period_sheet` signature and body in `modules/excel_builder.py`:

```python
def write_period_sheet(
    ws,
    title: str,
    company: str,
    period_labels: list[str],
    row_defs: list[tuple],
    values: dict[str, dict],
    extracted_at: str,
    unit_label: str = "단위: 백만원",
    snapshot_label: Optional[str] = None,
    snapshot_values: Optional[dict] = None,
) -> None:
    _no_gridlines(ws)
    has_snapshot = snapshot_label is not None
    n_cols = 1 + len(period_labels) + (1 if has_snapshot else 0)

    _row_height(ws, 1, 22)
    _merge_fill(ws, 1, 1, n_cols, f"{title}  |  {company}  |  {unit_label}",
                F_TITLE, FILL_NAVY, AL)

    _s(ws, 2, 1, "계정과목", font=F_HDR, fill=FILL_NAVY_MID, align=AL, border=B_SECT)
    for j, label in enumerate(period_labels):
        _s(ws, 2, 2 + j, label, font=F_HDR, fill=FILL_NAVY_MID, align=AR, border=B_SECT)
    if has_snapshot:
        snap_col = 2 + len(period_labels)
        _s(ws, 2, snap_col, snapshot_label, font=F_HDR, fill=FILL_NAVY_MID,
           align=AR, border=B_SECT)

    r = 3
    for (key, label, row_type, fmt) in row_defs:
        if row_type == "blank":
            _row_height(ws, r, 6)
            r += 1
            continue

        is_bold = row_type in ("total", "subtotal", "section")
        label_font = F_BOLD if is_bold else F_LABEL
        border = B_TOTAL if row_type == "total" else B_ROW

        _s(ws, r, 1, label, font=label_font, border=border, align=AL)

        if row_type == "section":
            r += 1
            continue

        for j, period_label in enumerate(period_labels):
            col = 2 + j
            val = values.get(period_label, {}).get(key) if key else None
            if val is None:
                _s(ws, r, col, "–", font=F_SMALL, border=border, align=AC)
            else:
                num_font = F_BOLD if is_bold else (F_NUM_NEG if val < 0 else F_NUM)
                _s(ws, r, col, val, font=num_font, border=border,
                   align=AR, fmt=_ROW_FMT.get(fmt, FMT_KRW))

        if has_snapshot:
            snap_val = (snapshot_values or {}).get(key) if key else None
            if snap_val is None:
                _s(ws, r, snap_col, "–", font=F_SMALL, border=border, align=AC)
            else:
                _s(ws, r, snap_col, snap_val, font=F_NUM, border=border,
                   align=AR, fmt=_ROW_FMT.get(fmt, FMT_KRW))
        r += 1

    ws.column_dimensions["A"].width = 36
    for j in range(len(period_labels)):
        ws.column_dimensions[get_column_letter(2 + j)].width = 16
    if has_snapshot:
        ws.column_dimensions[get_column_letter(snap_col)].width = 20
    ws.freeze_panes = ws.cell(row=3, column=2)
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_write_period_sheet.py -v`
Expected: PASS (7 passed)

- [ ] **Step 5: Commit**

```bash
git add modules/excel_builder.py tests/test_write_period_sheet.py
git commit -m "feat: support optional snapshot column in generic period-table writer"
```

---

### Task 3: Unify DART and EDGAR onto canonical IS/BS/CF layout, remove dual-path sheet writers

**Files:**
- Modify: `modules/excel_builder.py` (`build_excel`, delete `_write_statement_sheet`, `_write_dart_raw_sheet`, `_dart_map_std_keys`, `_check_attribution_balance`, `_norm_acct_name`, `_LOSS_SUFFIX_RE`)
- Test: `tests/test_build_excel_statements.py`

**Interfaces:**
- Consumes: `write_period_sheet` from Task 2, `IS_LAYOUT`/`BS_LAYOUT`/`CF_LAYOUT` (existing, `excel_builder.py:156-258`, unchanged)
- Modifies: `build_excel(...)` — the `raw_by_year_dart` parameter becomes unused for sheet-writing (may still be accepted for backward compatibility with `main.py`'s call signature until Plan 3/4 revisit it, but no longer read inside `build_excel`)

**REQUIRED CITATION — quote verbatim:**

> ADR 0026: "Unify DART and EDGAR onto the same fixed canonical layout. Both regions produce a `year_data: dict[year, dict[key, value]]`... and render through the same `IS_LAYOUT`/`BS_LAYOUT`/`CF_LAYOUT` + the same generic writer... `_write_dart_raw_sheet`, `_dart_map_std_keys`, and their name-similarity/merge helpers are removed, not preserved as a parallel path."

- [ ] **Step 1: Write the failing test**

```python
# tests/test_build_excel_statements.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
from modules.excel_builder import build_excel


def _sample_year_data():
    return {
        2020: {"revenue": 1_000_000_000.0, "cogs": 600_000_000.0,
               "operating_income": 200_000_000.0, "net_income": 150_000_000.0,
               "total_assets": 5_000_000_000.0},
        2021: {"revenue": 1_200_000_000.0, "cogs": 650_000_000.0,
               "operating_income": 250_000_000.0, "net_income": 180_000_000.0,
               "total_assets": 5_500_000_000.0},
    }


def test_build_excel_dart_and_edgar_produce_identical_sheet_structure(tmp_path):
    year_data = _sample_year_data()
    dart_path = build_excel(
        output_path=str(tmp_path / "dart.xlsx"), company="DART기업", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2020, 2021],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    edgar_path = build_excel(
        output_path=str(tmp_path / "edgar.xlsx"), company="EdgarCo", region="U",
        currency_original="USD", year_data=year_data, valid_years=[2020, 2021],
        raw_by_year_dart=None, krw_rate=1380.0, log=lambda *a, **k: None,
    )
    wb_dart = load_workbook(dart_path)
    wb_edgar = load_workbook(edgar_path)
    assert wb_dart.sheetnames == wb_edgar.sheetnames
    ws_dart = wb_dart["Income Statement"]
    ws_edgar = wb_edgar["Income Statement"]
    # Row labels (column A) must match exactly between DART and EDGAR outputs —
    # proof both now render from the same IS_LAYOUT.
    dart_labels = [ws_dart.cell(row=r, column=1).value for r in range(3, 15)]
    edgar_labels = [ws_edgar.cell(row=r, column=1).value for r in range(3, 15)]
    assert dart_labels == edgar_labels


def test_build_excel_income_statement_has_correct_revenue_value(tmp_path):
    year_data = _sample_year_data()
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2020, 2021],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Income Statement"]
    # revenue is the first data row (row 3); values are in KRW millions (UNIT_DIVISOR)
    assert ws.cell(row=3, column=2).value == 1000.0  # 1_000_000_000 / 1_000_000
    assert ws.cell(row=3, column=3).value == 1200.0
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_build_excel_statements.py -v`
Expected: FAIL — `build_excel` currently produces different sheet structures for DART vs. EDGAR (DART uses `_write_dart_raw_sheet`, dynamic rows)

- [ ] **Step 3: Modify `build_excel`'s IS/BS/CF section**

In `modules/excel_builder.py`, replace the `# ── IS / BS / CF ──` block (currently lines 2267-2314, the `if raw_by_year_dart: ... else: ...` dual-path) with:

```python
    # ── IS / BS / CF (unified canonical layout, both regions) ──
    log("  Excel: 손익계산서...")
    ws_is = wb.create_sheet("Income Statement")
    _write_canonical_statement(ws_is, IS_LAYOUT, year_data, valid_years,
                                "손익계산서 (Income Statement)", company, extracted_at)

    log("  Excel: 재무상태표...")
    ws_bs = wb.create_sheet("Balance Sheet")
    _write_canonical_statement(ws_bs, BS_LAYOUT, year_data, valid_years,
                                "재무상태표 (Balance Sheet)", company, extracted_at)

    log("  Excel: 현금흐름표...")
    ws_cf = wb.create_sheet("Cash Flow")
    _write_canonical_statement(ws_cf, CF_LAYOUT, year_data, valid_years,
                                "현금흐름표 (Cash Flow)", company, extracted_at,
                                fcf_by_year=fcf_by_year)
```

Add the small adapter function `_write_canonical_statement` just above `build_excel`:

```python
def _write_canonical_statement(ws, layout, year_data, valid_years, title,
                                company, extracted_at, fcf_by_year=None):
    """Adapts year_data (int-year keys, raw KRW values) + a fixed *_LAYOUT
    into write_period_sheet's opaque period_labels/values/row_defs shape."""
    period_labels = [f"FY{yr}" for yr in valid_years]
    row_defs = []
    values: dict[str, dict] = {label: {} for label in period_labels}

    for (key, label, row_type) in layout:
        row_defs.append((key, label, row_type, "eps" if key in PER_SHARE_KEYS else "krw"))
        if not key or row_type in ("section", "blank"):
            continue
        for yr, period_label in zip(valid_years, period_labels):
            if key == "__fcf__":
                raw = (fcf_by_year or {}).get(yr)
                values[period_label][key] = raw
                continue
            if key == "gross_profit":
                raw = year_data.get(yr, {}).get("gross_profit")
                if raw is None:
                    rev = year_data.get(yr, {}).get("revenue")
                    cogs = year_data.get(yr, {}).get("cogs")
                    raw = (rev - cogs) if (rev is not None and cogs is not None) else None
                else:
                    raw = raw / UNIT_DIVISOR
                    values[period_label][key] = raw
                    continue
            else:
                raw = year_data.get(yr, {}).get(key)
            if raw is not None:
                values[period_label][key] = raw if key in PER_SHARE_KEYS else raw / UNIT_DIVISOR

    write_period_sheet(ws, title, company, period_labels, row_defs, values, extracted_at)
```

- [ ] **Step 4: Delete dead code**

In `modules/excel_builder.py`, delete these functions and their now-unused supporting code entirely:
- `_write_statement_sheet` (old, formula-row/key_row-returning version)
- `_write_sheet_header`, `_col_widths`, `_freeze_panes` (superseded by `write_period_sheet`'s inline header/width/freeze logic — confirm no other caller references them via `grep -n "_write_sheet_header\|_col_widths\|_freeze_panes" modules/excel_builder.py` before deleting; `_write_cover` does NOT use these per Task 4 of this plan, so they should be dead after this task)
- `_dart_map_std_keys`
- `_norm_acct_name`, `_LOSS_SUFFIX_RE`
- `_check_attribution_balance`
- `_write_dart_raw_sheet` and its nested helpers `_has_val_in_year`, `_coexist_any_year`, `_active_years`, `_name_similarity`

Also remove the now-unused import at `excel_builder.py:19`:
```python
from modules.dart_client import DART_ACCOUNT_MAP, _match as _dart_match
```
(Re-check after Task 4 — `DART_ACCOUNT_MAP` may still be needed there; if not, remove this import too.)

- [ ] **Step 5: Run tests to verify pass**

Run: `pytest tests/test_build_excel_statements.py -v`
Expected: PASS (2 passed)

Run also: `pytest tests/ -v` (full suite) to confirm nothing from Tasks 1-2 broke.
Expected: all PASS

- [ ] **Step 6: Commit**

```bash
git add modules/excel_builder.py tests/test_build_excel_statements.py
git commit -m "feat: unify DART/EDGAR onto canonical statement layout, remove dual-path writers"
```

---

### Task 4: Wire `calc_metrics()` into the Financial Metrics sheet as literal values

**Files:**
- Modify: `modules/excel_builder.py` (`build_excel`'s Financial Metrics section, delete `_write_metrics_sheet`, `METRICS_LAYOUT`, `_safe_div`)
- Modify: `modules/financial_metrics.py` (none needed yet — Plan 4 extends it; this task only wires the *existing* ~11 metrics)
- Test: `tests/test_build_excel_metrics.py`

**Interfaces:**
- Consumes: `financial_metrics.calc_metrics(metrics_raw: pd.DataFrame) -> pd.DataFrame` (existing, unchanged signature)
- Produces: a `_METRICS_ROW_DEFS` list (analogous shape to `row_defs` elsewhere) derived from `calc_metrics()`'s current output rows, for Plan 4 to extend

- [ ] **Step 1: Write the failing test**

```python
# tests/test_build_excel_metrics.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
from modules.excel_builder import build_excel


def test_build_excel_metrics_sheet_has_literal_revenue_growth_value(tmp_path):
    year_data = {
        2020: {"revenue": 1_000_000_000.0, "cogs": 600_000_000.0,
               "operating_income": 200_000_000.0, "net_income": 150_000_000.0,
               "total_assets": 5_000_000_000.0, "operating_cashflow": 220_000_000.0,
               "capex": -50_000_000.0},
        2021: {"revenue": 1_100_000_000.0, "cogs": 650_000_000.0,
               "operating_income": 220_000_000.0, "net_income": 160_000_000.0,
               "total_assets": 5_500_000_000.0, "operating_cashflow": 240_000_000.0,
               "capex": -55_000_000.0},
    }
    path = build_excel(
        output_path=str(tmp_path / "out.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2020, 2021],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
    )
    wb = load_workbook(path)
    ws = wb["Financial Metrics"]
    all_cell_values = [c.value for row in ws.iter_rows() for c in row]
    # Cell must contain a literal float, not a formula string starting with "="
    formula_cells = [v for v in all_cell_values if isinstance(v, str) and v.startswith("=")]
    assert formula_cells == [], f"Found live formulas, expected literal values: {formula_cells}"
    # 매출성장률(%) for 2021 = (1100-1000)/1000 * 100 = 10.0
    row_labels = [ws.cell(row=r, column=1).value for r in range(1, ws.max_row + 1)]
    growth_row = next(r for r in range(1, ws.max_row + 1)
                       if ws.cell(row=r, column=1).value and "매출성장률" in ws.cell(row=r, column=1).value)
    # FY2021 is the second period column (column 3, since column 2 = FY2020)
    assert ws.cell(row=growth_row, column=3).value == 10.0
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_build_excel_metrics.py -v`
Expected: FAIL — current Financial Metrics sheet contains formula strings (`="Income Statement"!...`), and `calc_metrics()` isn't called anywhere

- [ ] **Step 3: Write minimal implementation**

In `modules/excel_builder.py`, add the import at the top:
```python
from modules.financial_metrics import calc_metrics
```

Replace the `# ── Financial Metrics ──` block in `build_excel` (currently lines 2316-2328) with:

```python
    # ── Financial Metrics ──
    log("  Excel: Financial Metrics...")
    ws_m = wb.create_sheet("Financial Metrics")
    metrics_raw = pd.DataFrame(year_data).T
    metrics_raw.index.name = "year"
    metrics_df = calc_metrics(metrics_raw)  # index=지표(한글), columns=year(int)

    period_labels = [f"FY{yr}" for yr in valid_years]
    metrics_values: dict[str, dict] = {label: {} for label in period_labels}
    metrics_row_defs = []
    for metric_name in metrics_df.index:
        fmt = "pct" if "(%)" in metric_name else "day" if "(일)" in metric_name else "krw"
        metrics_row_defs.append((metric_name, metric_name, "data", fmt))
        for yr, period_label in zip(valid_years, period_labels):
            val = metrics_df.loc[metric_name].get(yr)
            if val is not None and not pd.isna(val):
                metrics_values[period_label][metric_name] = float(val)

    write_period_sheet(ws_m, "Financial Metrics", company, period_labels,
                        metrics_row_defs, metrics_values, extracted_at)
```

Note: `calc_metrics()`'s output uses the metric-name string itself as both the `key` used to look up values (`metrics_df.loc[metric_name]`) and the display label — this works because `write_period_sheet`'s `row_defs` format is `(key, label, row_type, fmt)` and here `key == label` for every metrics row (unlike IS/BS/CF, which have separate canonical keys vs. display labels).

- [ ] **Step 4: Delete dead code**

In `modules/excel_builder.py`, delete: `_write_metrics_sheet`, `METRICS_LAYOUT`, `_safe_div` (the module-level one at line 844 — confirm it's not the differently-scoped one already used elsewhere before deleting; `financial_metrics.py` has its own private `_safe_div`, unaffected).

- [ ] **Step 5: Run tests to verify pass**

Run: `pytest tests/test_build_excel_metrics.py -v`
Expected: PASS (1 passed)

Run also: `pytest tests/ -v` (full suite)
Expected: all PASS

- [ ] **Step 6: Commit**

```bash
git add modules/excel_builder.py tests/test_build_excel_metrics.py
git commit -m "feat: wire calc_metrics() into Financial Metrics sheet as literal values"
```

---

### Task 5: Simplify the Cover sheet's styling (keep its key-value shape, not the period-table shape)

**Files:**
- Modify: `modules/excel_builder.py` (`_write_cover`)
- Test: `tests/test_write_cover.py`

**Interfaces:** `_write_cover(ws, company, region, currency_original, krw_rate, valid_years, extracted_at)` — signature unchanged.

Note: Cover is a 2-column key/value listing (company name, region, currency, etc.), not a per-period table — it does not fit `write_period_sheet`'s row-per-metric/column-per-period shape, so it keeps its own small writer. "Simplify" here means: drop the per-row alternating-stripe-fill/conditional-warning-wrap styling detail, keep a single minimal style (bold labels, thin borders), matching ADR 0005's spirit without forcing an ill-fitting shape.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_write_cover.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import Workbook
from modules.excel_builder import _write_cover


def test_write_cover_still_shows_company_and_period():
    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "테스트기업", "K", "KRW", 1.0, [2020, 2021], "2026-08-05 12:00:00")
    all_values = [c.value for row in ws.iter_rows() for c in row if c.value]
    assert any("테스트기업" in str(v) for v in all_values)
    assert any("FY2020" in str(v) and "FY2021" in str(v) for v in all_values)


def test_write_cover_no_yahoo_region_label():
    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "회사", "K", "KRW", 1.0, [2020], "2026-08-05")
    all_values = [str(c.value) for row in ws.iter_rows() for c in row if c.value]
    assert not any("Yahoo" in v for v in all_values)
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_write_cover.py -v`
Expected: FAIL on the second test only — `_write_cover`'s `src_label` dict (`excel_builder.py:2178`) still includes `"F": "기타 (Yahoo Finance)"` and the data-source row still says `"DART OpenAPI / SEC EDGAR XBRL / Yahoo Finance"` (first test should already pass unmodified)

- [ ] **Step 3: Write minimal implementation**

In `modules/excel_builder.py`, in `_write_cover`:
- Change line 2178 from `src_label = {"K": ..., "U": ..., "F": "기타 (Yahoo Finance)"}.get(region, region)` to `src_label = {"K": "국내 (DART)", "U": "미국 (SEC EDGAR)"}.get(region, region)`.
- Change the `("데이터 출처", "DART OpenAPI / SEC EDGAR XBRL / Yahoo Finance")` row to `("데이터 출처", "DART OpenAPI / SEC EDGAR XBRL")`.
- Delete the `if region == "F": rows.insert(8, ...)` block (lines 2196-2199) — region can no longer be `"F"` after Plan 1.
- Simplify per-row styling: remove the `fill = FILL_STRIPE if i % 2 == 0 else FILL_WHITE` alternating logic — use a single flat style (no fill) for all rows, keep `F_BOLD`/`F_LABEL` distinction for header vs. data rows.

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_write_cover.py -v`
Expected: PASS (2 passed)

- [ ] **Step 5: Commit**

```bash
git add modules/excel_builder.py tests/test_write_cover.py
git commit -m "refactor: simplify Cover sheet styling, remove stale Yahoo region label"
```

---

### Task 6: Update `main.py`'s call to `build_excel` and full end-to-end smoke test

**Files:**
- Modify: `main.py:756-767` (the `build_excel(...)` call)
- Test: `tests/test_end_to_end_excel.py`

**Interfaces:** No interface changes — this task verifies the full pipeline (main.py's call shape) still matches `build_excel`'s signature after Tasks 1-5.

- [ ] **Step 1: Write the failing test**

```python
# tests/test_end_to_end_excel.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook
from modules.excel_builder import build_excel


def test_end_to_end_all_sheets_present_no_yahoo_no_formulas(tmp_path):
    year_data = {
        2022: {"revenue": 500_000_000.0, "cogs": 300_000_000.0,
               "operating_income": 100_000_000.0, "net_income": 80_000_000.0,
               "total_assets": 2_000_000_000.0, "stockholders_equity": 1_200_000_000.0},
    }
    path = build_excel(
        output_path=str(tmp_path / "e2e.xlsx"), company="종단테스트", region="K",
        currency_original="KRW", year_data=year_data, valid_years=[2022],
        raw_by_year_dart=None, krw_rate=1.0, log=lambda *a, **k: None,
        include_sap_analysis=False,
    )
    wb = load_workbook(path)
    expected = {"Cover", "Income Statement", "Balance Sheet", "Cash Flow", "Financial Metrics"}
    assert expected.issubset(set(wb.sheetnames))
    assert "SAP Value Proposition" not in wb.sheetnames  # include_sap_analysis=False
    all_values = [str(c.value) for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.value]
    assert not any("Yahoo" in v for v in all_values)
    assert not any(v.startswith("=") for v in all_values if isinstance(v, str))
```

- [ ] **Step 2: Run test to verify it fails or passes**

Run: `pytest tests/test_end_to_end_excel.py -v`
Expected: PASS if Tasks 1-5 were completed correctly — this task is a regression guard, not new functionality. If it fails, re-check Task 3/4's `build_excel` edits.

- [ ] **Step 3: No implementation change expected**

If Step 2 passed, skip to Step 4. If it failed, the failure output identifies which prior task's edit is incomplete — fix that task's code, not this test.

- [ ] **Step 4: Run full test suite**

Run: `pytest tests/ -v`
Expected: all PASS across every test file created in this plan

- [ ] **Step 5: Commit**

```bash
git add tests/test_end_to_end_excel.py
git commit -m "test: add end-to-end smoke test for consolidated Excel output"
```

---

## Self-Review Notes

- **Spec coverage**: ADR 0013/0018 (generic writer, opaque columns) → Tasks 1-2. ADR 0026 (DART/EDGAR unification) → Task 3. ADR 0025 (literal values) → Task 4. ADR 0005 (Cover simplified, SAP untouched) → Task 5 (Cover), SAP explicitly excluded via Global Constraints. ADR 0024 (snapshot column) → Task 2 (mechanism only; Plan 4 supplies real EV/EBITDA data through it).
- **Placeholder scan**: no TBDs; every step has literal code.
- **Type consistency**: `write_period_sheet`'s `row_defs` shape `(key, label, row_type, fmt)` is used identically in Tasks 1, 2, 3 (`_write_canonical_statement`), and 4 (`metrics_row_defs`) — no drift. `values: dict[period_label, dict[key, value]]` shape is consistent throughout.
- **Known follow-up for Plan 3**: `_write_canonical_statement`'s `period_labels = [f"FY{yr}" for yr in valid_years]` line is annual-specific; Plan 3 must generalize this label-construction step for quarterly mode without touching `write_period_sheet` itself (per the Global Constraints citation).
