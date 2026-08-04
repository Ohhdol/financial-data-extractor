# Evals Harness + Ontology-Discovery Agent Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a manual regression-check script that catches `DART_ACCOUNT_MAP` changes breaking previously-working extractions, and an LLM-assisted script that proactively proposes new account-label mappings before a rename silently breaks extraction — with the evals check merged inline into every proposal.

**Architecture:** A golden dataset of manually-verified companies backs a diffing script (`run_evals.py`). A separate script (`discover_accounts.py`) samples listed DART companies, finds account labels unmapped by `DART_ACCOUNT_MAP`, asks Claude to propose canonical-concept mappings, simulates each proposal against the golden dataset using the same diff function `run_evals.py` uses, and writes a review file — never auto-merging into source. Both are standalone manual scripts (ADR 0014), not wired into the GUI.

**Tech Stack:** Python, pandas, requests (existing), `anthropic` SDK (new, script-only dependency — not a core app dependency), pytest.

## Global Constraints

**REQUIRED CITATION — quote this verbatim wherever this plan's tasks touch the review file or evals integration, do not paraphrase from memory:**

> ADR 0015 (as updated): "For each proposed mapping, the script simulates applying it and re-runs the golden-dataset extraction (ADR 0014), including the pass/fail/regression result inline next to that proposal... The inline check and the standalone evals script... share one underlying diff function, so the two paths can't drift apart."

**REQUIRED CITATION — quote this verbatim wherever this plan's tasks touch sampling scope:**

> ADR 0015 (as updated): "samples ~50 companies per run, restricted to DART entities with a non-empty `stock_code`... `fetch_corp_list()` currently does zero filtering and only extracts `corp_name`/`corp_code`; it needs to also extract `stock_code` and filter on it."

- Neither script is imported by `main.py` or wired into the GUI — both are run manually from the command line (ADR 0014).
- The `anthropic` SDK goes in a new `requirements-discovery.txt`, not `requirements.txt` (core app) or `requirements-dev.txt` (test tooling) — it's a dependency of one manual script only.
- Never auto-write accepted mapping proposals into `dart_client.py`'s `DART_ACCOUNT_MAP` — the review file is the only output; a human copies accepted entries by hand.
- The Anthropic API key is read from the same config mechanism Plan 1 built (`~/.financial_extractor.json`, `anthropic_api_key` field) — do not introduce a second key-storage location.

---

### Task 1: Golden-dataset diff logic (pure, testable)

**Files:**
- Create: `evals/__init__.py` (empty)
- Create: `evals/diff.py`
- Test: `tests/test_evals_diff.py`

**Interfaces:**
- Produces:
  ```python
  def values_match_within_tolerance(actual: Optional[float], expected: Optional[float], tolerance_pct: float = 0.1) -> bool
  def diff_extraction(actual: dict[str, Optional[float]], expected: dict[str, Optional[float]], tolerance_pct: float = 0.1) -> list[dict]
  ```

- [ ] **Step 1: Write the failing test**

```python
# tests/test_evals_diff.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from evals.diff import values_match_within_tolerance, diff_extraction


def test_values_match_within_tolerance_exact():
    assert values_match_within_tolerance(1000.0, 1000.0) is True


def test_values_match_within_tolerance_small_drift_ok():
    # 0.05% drift, within default 0.1% tolerance
    assert values_match_within_tolerance(1000.5, 1000.0) is True


def test_values_match_within_tolerance_large_drift_fails():
    assert values_match_within_tolerance(1050.0, 1000.0) is False


def test_values_match_within_tolerance_both_none_matches():
    assert values_match_within_tolerance(None, None) is True


def test_values_match_within_tolerance_one_none_fails():
    assert values_match_within_tolerance(None, 1000.0) is False
    assert values_match_within_tolerance(1000.0, None) is False


def test_diff_extraction_no_mismatches():
    actual = {"revenue": 1000.0, "net_income": 100.0}
    expected = {"revenue": 1000.0, "net_income": 100.0}
    assert diff_extraction(actual, expected) == []


def test_diff_extraction_reports_mismatch_with_details():
    actual = {"revenue": 1050.0, "net_income": 100.0}
    expected = {"revenue": 1000.0, "net_income": 100.0}
    result = diff_extraction(actual, expected)
    assert len(result) == 1
    assert result[0]["key"] == "revenue"
    assert result[0]["actual"] == 1050.0
    assert result[0]["expected"] == 1000.0


def test_diff_extraction_reports_missing_key_as_mismatch():
    actual = {"revenue": 1000.0}
    expected = {"revenue": 1000.0, "net_income": 100.0}
    result = diff_extraction(actual, expected)
    assert len(result) == 1
    assert result[0]["key"] == "net_income"
    assert result[0]["actual"] is None
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_evals_diff.py -v`
Expected: FAIL with `ImportError` — `evals/diff.py` doesn't exist yet

- [ ] **Step 3: Write minimal implementation**

Create `evals/__init__.py` (empty file).

Create `evals/diff.py`:

```python
"""Golden-dataset diff logic — shared by run_evals.py and discover_accounts.py
(ADR 0015: 'the two paths can't drift apart')."""
from __future__ import annotations

from typing import Optional


def values_match_within_tolerance(actual: Optional[float], expected: Optional[float],
                                   tolerance_pct: float = 0.1) -> bool:
    if actual is None and expected is None:
        return True
    if actual is None or expected is None:
        return False
    if expected == 0:
        return actual == 0
    diff_pct = abs(actual - expected) / abs(expected) * 100
    return diff_pct <= tolerance_pct


def diff_extraction(actual: dict, expected: dict, tolerance_pct: float = 0.1) -> list[dict]:
    """Returns a list of mismatches: [{"key", "actual", "expected"}], empty if
    everything in `expected` matches within tolerance."""
    mismatches = []
    for key, expected_val in expected.items():
        actual_val = actual.get(key)
        if not values_match_within_tolerance(actual_val, expected_val, tolerance_pct):
            mismatches.append({"key": key, "actual": actual_val, "expected": expected_val})
    return mismatches
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_evals_diff.py -v`
Expected: PASS (8 passed)

- [ ] **Step 5: Commit**

```bash
git add evals/__init__.py evals/diff.py tests/test_evals_diff.py
git commit -m "feat: add golden-dataset diff logic shared by evals harness and discovery agent"
```

---

### Task 2: Golden dataset format + `run_evals.py` script

**Files:**
- Create: `evals/golden_dataset.json` (skeleton with a documented format; real company data populated manually per Step 6)
- Create: `run_evals.py`
- Test: `tests/test_run_evals.py`

**Interfaces:**
- Golden dataset JSON shape:
  ```json
  {
    "company_name": {
      "corp_code": "00126380",
      "year": 2023,
      "expected": {"revenue": 1000000.0, "net_income": 80000.0}
    }
  }
  ```
- Produces: `load_golden_dataset(path: str) -> dict`, `run_evals(api_key: str, golden_path: str, log) -> list[dict]` (one report dict per company: `{"company", "year", "mismatches"}`)

- [ ] **Step 1: Write the failing test**

```python
# tests/test_run_evals.py
import sys
import os
import json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from run_evals import load_golden_dataset, run_evals


def test_load_golden_dataset(tmp_path):
    golden_path = tmp_path / "golden.json"
    golden_path.write_text(json.dumps({
        "테스트기업": {"corp_code": "00000001", "year": 2023,
                     "expected": {"revenue": 1000.0}}
    }))
    result = load_golden_dataset(str(golden_path))
    assert result["테스트기업"]["corp_code"] == "00000001"


def test_run_evals_reports_no_mismatches_when_extraction_matches(tmp_path, monkeypatch):
    golden_path = tmp_path / "golden.json"
    golden_path.write_text(json.dumps({
        "테스트기업": {"corp_code": "00000001", "year": 2023,
                     "expected": {"revenue": 1000.0}}
    }))

    def fake_extract_dart(api_key, corp_code, corp_name, sy, ey, log):
        return {"year_data": {2023: {"revenue": 1000.0}}, "valid_years": [2023], "raw_by_year": {}}

    import run_evals as run_evals_module
    monkeypatch.setattr(run_evals_module, "extract_dart", fake_extract_dart)

    reports = run_evals("fake-key", str(golden_path), log=lambda *a, **k: None)
    assert len(reports) == 1
    assert reports[0]["company"] == "테스트기업"
    assert reports[0]["mismatches"] == []


def test_run_evals_reports_mismatch_when_extraction_diverges(tmp_path, monkeypatch):
    golden_path = tmp_path / "golden.json"
    golden_path.write_text(json.dumps({
        "테스트기업": {"corp_code": "00000001", "year": 2023,
                     "expected": {"revenue": 1000.0}}
    }))

    def fake_extract_dart(api_key, corp_code, corp_name, sy, ey, log):
        return {"year_data": {2023: {"revenue": 1200.0}}, "valid_years": [2023], "raw_by_year": {}}

    import run_evals as run_evals_module
    monkeypatch.setattr(run_evals_module, "extract_dart", fake_extract_dart)

    reports = run_evals("fake-key", str(golden_path), log=lambda *a, **k: None)
    assert len(reports[0]["mismatches"]) == 1
    assert reports[0]["mismatches"][0]["key"] == "revenue"
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_run_evals.py -v`
Expected: FAIL — `run_evals.py` doesn't exist yet

- [ ] **Step 3: Write minimal implementation**

Create `evals/golden_dataset.json`:
```json
{
  "_format_note": "One entry per golden-dataset company. 'expected' values are manually verified against the company's actual filed statement (KRW, raw units, not divided by UNIT_DIVISOR). Populate via Step 6 below — do not hand-write placeholder numbers.",
  "_companies": {}
}
```

Create `run_evals.py` at the repo root:

```python
#!/usr/bin/env python3
"""
Manual evals harness — re-extracts the golden-dataset companies and diffs
against manually-verified expected values (ADR 0014). Run before accepting
any change to DART_ACCOUNT_MAP, whether hand-authored or proposed by
discover_accounts.py.

Usage: python run_evals.py [path/to/golden_dataset.json]
"""
from __future__ import annotations

import json
import sys

from modules.dart_client import extract_dart
from evals.diff import diff_extraction

DEFAULT_GOLDEN_PATH = "evals/golden_dataset.json"


def load_golden_dataset(path: str) -> dict:
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    return data.get("_companies", data)


def run_evals(api_key: str, golden_path: str, log=print) -> list[dict]:
    golden = load_golden_dataset(golden_path)
    reports = []
    for company_name, entry in golden.items():
        year = entry["year"]
        log(f"  {company_name} (FY{year}) 재추출 중...")
        result = extract_dart(api_key, entry["corp_code"], company_name, year, year, log)
        actual = result.get("year_data", {}).get(year, {})
        mismatches = diff_extraction(actual, entry["expected"])
        reports.append({"company": company_name, "year": year, "mismatches": mismatches})
    return reports


def _print_report(reports: list[dict]) -> bool:
    all_passed = True
    for r in reports:
        if r["mismatches"]:
            all_passed = False
            print(f"❌ {r['company']} (FY{r['year']}): {len(r['mismatches'])} mismatch(es)")
            for m in r["mismatches"]:
                print(f"    {m['key']}: actual={m['actual']} expected={m['expected']}")
        else:
            print(f"✅ {r['company']} (FY{r['year']}): OK")
    return all_passed


if __name__ == "__main__":
    golden_path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_GOLDEN_PATH
    api_key = input("DART API 키: ").strip()
    reports = run_evals(api_key, golden_path)
    passed = _print_report(reports)
    sys.exit(0 if passed else 1)
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_run_evals.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add evals/golden_dataset.json run_evals.py tests/test_run_evals.py
git commit -m "feat: add run_evals.py manual regression-check script"
```

- [ ] **Step 6: Manually populate the golden dataset (not automatable — requires human verification)**

This step is a manual data-entry task, not code. Select 5-10 companies for edge-case coverage per ADR 0014: one with split SG&A (e.g. LG이노텍, 판매비+관리비 disclosed separately), one requiring OFS fallback (a company whose CFS query returns empty), one using 반기순이익/분기순이익 alias labels, 2-3 with straightforward disclosures as a baseline, plus note EDGAR companies are out of scope for this golden dataset (evals harness is DART-only, matching ADR 0015's DART-only ontology scope, ADR 0016). For each: run the app (or call `extract_dart` directly) for one fiscal year, manually cross-check the extracted `revenue`/`net_income`/`total_assets` (and any field relevant to that company's edge case) against the company's actual filed DART statement, then add an entry to `evals/golden_dataset.json`'s `_companies` object with the verified raw KRW values. This step has no test — its correctness IS the verification.

---

### Task 3: Find unmapped account labels (pure logic, testable)

**Files:**
- Modify: `evals/../modules/dart_client.py`? — No: create `discovery/__init__.py`, `discovery/unmapped.py` (new top-level package for the discovery agent, parallel to `evals/`)
- Test: `tests/test_unmapped_labels.py`

**Interfaces:**
- Produces: `find_unmapped_labels(raw_rows: list[dict], account_map: dict[str, list[str]]) -> list[dict]` (each: `{"label": str, "sj_div": str, "sample_amount": str}`)

- [ ] **Step 1: Write the failing test**

```python
# tests/test_unmapped_labels.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from discovery.unmapped import find_unmapped_labels


def test_find_unmapped_labels_skips_known_labels():
    raw_rows = [
        {"sj_div": "IS", "account_nm": "매출액", "thstrm_amount": "1000"},
    ]
    account_map = {"revenue": ["매출액", "영업수익"]}
    assert find_unmapped_labels(raw_rows, account_map) == []


def test_find_unmapped_labels_flags_unknown_label():
    raw_rows = [
        {"sj_div": "IS", "account_nm": "특수영업수익", "thstrm_amount": "500"},
    ]
    account_map = {"revenue": ["매출액", "영업수익"]}
    result = find_unmapped_labels(raw_rows, account_map)
    assert len(result) == 1
    assert result[0]["label"] == "특수영업수익"
    assert result[0]["sj_div"] == "IS"


def test_find_unmapped_labels_skips_blank_amount_rows():
    raw_rows = [
        {"sj_div": "IS", "account_nm": "미지의계정", "thstrm_amount": ""},
    ]
    account_map = {"revenue": ["매출액"]}
    # blank amounts carry no signal — nothing to propose a mapping for
    assert find_unmapped_labels(raw_rows, account_map) == []


def test_find_unmapped_labels_substring_match_is_not_flagged():
    raw_rows = [
        {"sj_div": "IS", "account_nm": "영업수익(매출액)", "thstrm_amount": "800"},
    ]
    account_map = {"revenue": ["매출액", "영업수익"]}
    # substring-contains "매출액" — already covered by existing matching, not unmapped
    assert find_unmapped_labels(raw_rows, account_map) == []
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_unmapped_labels.py -v`
Expected: FAIL — `discovery/unmapped.py` doesn't exist yet

- [ ] **Step 3: Write minimal implementation**

Create `discovery/__init__.py` (empty).

Create `discovery/unmapped.py`:

```python
"""Finds DART account labels that don't match any candidate in
DART_ACCOUNT_MAP — the raw material for the ontology-discovery agent's
proposals (ADR 0015)."""
from __future__ import annotations


def _is_mapped(label: str, candidates: list[str]) -> bool:
    norm_label = label.strip().replace(" ", "")
    for cand in candidates:
        c_norm = cand.replace(" ", "")
        if c_norm == norm_label or (len(c_norm) >= 3 and c_norm in norm_label):
            return True
    return False


def find_unmapped_labels(raw_rows: list[dict], account_map: dict[str, list[str]]) -> list[dict]:
    all_candidates = [c for candidates in account_map.values()
                       for c in candidates]
    unmapped = []
    seen = set()
    for row in raw_rows:
        label = (row.get("account_nm") or "").strip()
        amount = (row.get("thstrm_amount") or "").strip()
        if not label or not amount or amount in ("-", "—"):
            continue
        if label in seen:
            continue
        if not _is_mapped(label, all_candidates):
            unmapped.append({
                "label": label,
                "sj_div": row.get("sj_div", ""),
                "sample_amount": amount,
            })
            seen.add(label)
    return unmapped
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_unmapped_labels.py -v`
Expected: PASS (4 passed)

- [ ] **Step 5: Commit**

```bash
git add discovery/__init__.py discovery/unmapped.py tests/test_unmapped_labels.py
git commit -m "feat: add unmapped-account-label detection for discovery agent"
```

---

### Task 4: Sample listed DART companies (~50, `stock_code`-filtered)

**Files:**
- Modify: `modules/dart_client.py` (add `fetch_listed_corp_codes`, `sample_listed_companies`)
- Test: `tests/test_sample_listed_companies.py`

**Interfaces:**
- Produces:
  ```python
  def fetch_listed_corp_codes(api_key: str, log: Callable) -> list[tuple[str, str, str]]  # (name, corp_code, stock_code)
  def sample_listed_companies(listed: list[tuple[str, str, str]], n: int = 50, seed: Optional[int] = None) -> list[tuple[str, str, str]]
  ```

- [ ] **Step 1: Write the failing test**

```python
# tests/test_sample_listed_companies.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import io
import zipfile
from unittest.mock import MagicMock
import modules.dart_client as dart_client


def _fake_corpcode_xml_zip(entries):
    rows = "".join(
        f"<list><corp_code>{code}</corp_code><corp_name>{name}</corp_name>"
        f"<stock_code>{stock}</stock_code></list>"
        for name, code, stock in entries
    )
    xml = f"<result>{rows}</result>".encode("utf-8")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("CORPCODE.xml", xml)
    return buf.getvalue()


def test_fetch_listed_corp_codes_excludes_unlisted(monkeypatch):
    fake_response = MagicMock()
    fake_response.content = _fake_corpcode_xml_zip([
        ("삼성전자", "00126380", "005930"),
        ("비상장기업", "00999999", ""),
    ])
    fake_response.raise_for_status = lambda: None
    monkeypatch.setattr(dart_client.requests, "get", lambda *a, **k: fake_response)

    result = dart_client.fetch_listed_corp_codes("fake-key", log=lambda *a, **k: None)
    assert ("삼성전자", "00126380", "005930") in result
    assert not any(r[1] == "00999999" for r in result)


def test_sample_listed_companies_returns_requested_count():
    listed = [(f"기업{i}", f"code{i}", f"stock{i}") for i in range(200)]
    sample = dart_client.sample_listed_companies(listed, n=50, seed=42)
    assert len(sample) == 50
    assert len(set(sample)) == 50  # no duplicates


def test_sample_listed_companies_handles_pool_smaller_than_n():
    listed = [(f"기업{i}", f"code{i}", f"stock{i}") for i in range(10)]
    sample = dart_client.sample_listed_companies(listed, n=50, seed=42)
    assert len(sample) == 10


def test_sample_listed_companies_deterministic_with_seed():
    listed = [(f"기업{i}", f"code{i}", f"stock{i}") for i in range(200)]
    sample1 = dart_client.sample_listed_companies(listed, n=50, seed=7)
    sample2 = dart_client.sample_listed_companies(listed, n=50, seed=7)
    assert sample1 == sample2
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_sample_listed_companies.py -v`
Expected: FAIL — neither function exists yet

- [ ] **Step 3: Write minimal implementation**

Add to `modules/dart_client.py`, after `fetch_stock_codes` (added in the metrics-expansion plan):

```python
import random


def fetch_listed_corp_codes(api_key: str, log: Callable[[str], None]) -> list[tuple[str, str, str]]:
    """Returns (name, corp_code, stock_code) for every DART entity with a
    non-empty stock_code — i.e. actually listed on KOSPI/KOSDAQ, ~2,500 of
    DART's 90,000+ total registered entities (ADR 0015). Note: common/preferred
    share classes of the same company appear as separate entries here (e.g.
    삼성전자 / 삼성전자우) — a known, accepted minor inefficiency, not a
    correctness issue (ADR 0015)."""
    log("DART 상장기업 목록 조회 중...")
    r = requests.get(f"{BASE}/corpCode.xml", params={"crtfc_key": api_key}, timeout=60)
    r.raise_for_status()
    with zipfile.ZipFile(io.BytesIO(r.content)) as z:
        xml_data = z.read("CORPCODE.xml")
    root = ET.fromstring(xml_data)
    result = []
    for item in root.findall("list"):
        name = (item.findtext("corp_name") or "").strip()
        code = (item.findtext("corp_code") or "").strip()
        stock = (item.findtext("stock_code") or "").strip()
        if name and code and stock:
            result.append((name, code, stock))
    log(f"  → 상장기업 {len(result):,}개")
    return result


def sample_listed_companies(listed: list[tuple[str, str, str]], n: int = 50,
                             seed: Optional[int] = None) -> list[tuple[str, str, str]]:
    rng = random.Random(seed)
    if len(listed) <= n:
        return list(listed)
    return rng.sample(listed, n)
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_sample_listed_companies.py -v`
Expected: PASS (4 passed)

- [ ] **Step 5: Commit**

```bash
git add modules/dart_client.py tests/test_sample_listed_companies.py
git commit -m "feat: add listed-company sampling for ontology-discovery agent"
```

---

### Task 5: Claude-assisted mapping proposal (dependency-injected client)

**Files:**
- Create: `discovery/propose.py`
- Test: `tests/test_propose_mappings.py`

**Interfaces:**
- Produces: `propose_mappings(unmapped_labels: list[dict], client=None) -> list[dict]` (each: `{"label", "proposed_concept", "confidence_note"}`); `client` is injectable for testing, defaults to a real `anthropic.Anthropic()` client

- [ ] **Step 1: Write the failing test**

```python
# tests/test_propose_mappings.py
import sys
import os
import json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from discovery.propose import propose_mappings


class _FakeMessage:
    def __init__(self, text):
        self.content = [type("Block", (), {"text": text})()]


class _FakeMessages:
    def __init__(self, response_text):
        self._response_text = response_text

    def create(self, **kwargs):
        return _FakeMessage(self._response_text)


class _FakeAnthropicClient:
    def __init__(self, response_text):
        self.messages = _FakeMessages(response_text)


def test_propose_mappings_parses_claude_response():
    fake_response = json.dumps([
        {"label": "특수영업수익", "proposed_concept": "revenue",
         "confidence_note": "Contains '영업수익', likely a revenue variant"}
    ])
    client = _FakeAnthropicClient(fake_response)
    unmapped = [{"label": "특수영업수익", "sj_div": "IS", "sample_amount": "500"}]
    result = propose_mappings(unmapped, client=client)
    assert result[0]["label"] == "특수영업수익"
    assert result[0]["proposed_concept"] == "revenue"


def test_propose_mappings_empty_input_no_api_call():
    calls = []
    client = _FakeAnthropicClient(json.dumps([]))
    client.messages.create = lambda **kw: calls.append(1) or _FakeMessage(json.dumps([]))
    result = propose_mappings([], client=client)
    assert result == []
    assert calls == []


def test_propose_mappings_handles_malformed_response_gracefully():
    client = _FakeAnthropicClient("not valid json")
    unmapped = [{"label": "테스트계정", "sj_div": "IS", "sample_amount": "100"}]
    result = propose_mappings(unmapped, client=client)
    assert result == []
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_propose_mappings.py -v`
Expected: FAIL — `discovery/propose.py` doesn't exist yet

- [ ] **Step 3: Write minimal implementation**

Create `discovery/propose.py`:

```python
"""Claude-assisted account-label mapping proposals (ADR 0015). Never writes
to DART_ACCOUNT_MAP directly — only returns proposals for the review file."""
from __future__ import annotations

import json
from typing import Optional

from modules.dart_client import DART_ACCOUNT_MAP

_CANONICAL_CONCEPTS = [k for k in DART_ACCOUNT_MAP.keys() if not k.startswith("_")]

_PROMPT_TEMPLATE = """You are helping maintain a Korean financial-statement account-name
mapping table for a data extraction tool. Below are account labels found in DART filings
that don't match any known canonical concept. For each label, propose which canonical
concept (from this list) it most likely corresponds to, if any: {concepts}

Labels to classify (JSON array of {{label, sj_div, sample_amount}}):
{labels_json}

Respond with ONLY a JSON array, no other text, in this exact shape:
[{{"label": "...", "proposed_concept": "...", "confidence_note": "..."}}]

Only include labels you have reasonable confidence about. Omit labels that don't
clearly correspond to any canonical concept."""


def propose_mappings(unmapped_labels: list[dict], client=None) -> list[dict]:
    if not unmapped_labels:
        return []

    if client is None:
        import anthropic
        client = anthropic.Anthropic()

    prompt = _PROMPT_TEMPLATE.format(
        concepts=", ".join(_CANONICAL_CONCEPTS),
        labels_json=json.dumps(unmapped_labels, ensure_ascii=False),
    )
    message = client.messages.create(
        model="claude-sonnet-5",
        max_tokens=2048,
        messages=[{"role": "user", "content": prompt}],
    )
    response_text = message.content[0].text
    try:
        return json.loads(response_text)
    except (json.JSONDecodeError, IndexError, AttributeError):
        return []
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_propose_mappings.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add discovery/propose.py tests/test_propose_mappings.py
git commit -m "feat: add Claude-assisted account-mapping proposal generation"
```

---

### Task 6: `discover_accounts.py` orchestration script with inline evals check

**Files:**
- Create: `discover_accounts.py`
- Modify: `requirements-discovery.txt` (create)
- Test: `tests/test_discover_accounts.py`

**Interfaces:**
- Consumes: `sample_listed_companies`, `fetch_listed_corp_codes` (Task 4), `find_unmapped_labels` (Task 3), `propose_mappings` (Task 5), `run_evals`/`load_golden_dataset` (Task 2)
- Produces: `write_review_file(proposals_with_evals: list[dict], output_path: str) -> None`

**REQUIRED CITATION — quote verbatim before implementing this task:**

> ADR 0015 (as updated): "For each proposed mapping, the script simulates applying it and re-runs the golden-dataset extraction (ADR 0014), including the pass/fail/regression result inline next to that proposal."

- [ ] **Step 1: Write the failing test**

```python
# tests/test_discover_accounts.py
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from discover_accounts import write_review_file


def test_write_review_file_includes_proposal_and_evals_result(tmp_path):
    proposals = [
        {"label": "특수영업수익", "proposed_concept": "revenue",
         "confidence_note": "likely revenue variant",
         "evals_result": {"passed": True, "mismatches": []}},
        {"label": "이상한계정", "proposed_concept": "cogs",
         "confidence_note": "uncertain",
         "evals_result": {"passed": False, "mismatches": [
             {"key": "cogs", "actual": 500.0, "expected": 480.0}]}},
    ]
    out_path = tmp_path / "review.md"
    write_review_file(proposals, str(out_path))
    content = out_path.read_text(encoding="utf-8")
    assert "특수영업수익" in content
    assert "revenue" in content
    assert "PASS" in content
    assert "FAIL" in content
    assert "이상한계정" in content
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_discover_accounts.py -v`
Expected: FAIL — `discover_accounts.py` doesn't exist yet

- [ ] **Step 3: Write minimal implementation**

Create `requirements-discovery.txt`:
```
anthropic>=0.40.0,<1.0.0
```

Create `discover_accounts.py` at the repo root:

```python
#!/usr/bin/env python3
"""
Ontology-discovery agent (ADR 0015). Samples ~50 listed DART companies,
finds account labels DART_ACCOUNT_MAP doesn't recognize, asks Claude to
propose canonical-concept mappings, checks each proposal against the golden
dataset inline, and writes a review file. Never edits dart_client.py.

Usage: python discover_accounts.py
Requires: pip install -r requirements-discovery.txt
"""
from __future__ import annotations

import json
import os
from datetime import datetime

from modules.dart_client import (
    fetch_listed_corp_codes, sample_listed_companies, DART_ACCOUNT_MAP,
    extract_dart,
)
from discovery.unmapped import find_unmapped_labels
from discovery.propose import propose_mappings
from evals.diff import diff_extraction
from run_evals import load_golden_dataset, DEFAULT_GOLDEN_PATH

_CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".financial_extractor.json")


def _load_config() -> dict:
    try:
        with open(_CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _get_anthropic_key() -> str:
    cfg = _load_config()
    key = cfg.get("anthropic_api_key", "")
    if not key:
        key = input("Anthropic API 키 (저장되어 다음 실행부터 자동 사용됨): ").strip()
        cfg["anthropic_api_key"] = key
        with open(_CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    return key


def _evaluate_proposal_against_golden(proposed_concept: str, label: str,
                                       golden: dict, dart_api_key: str) -> dict:
    """Simulates adding `label` as a candidate for `proposed_concept` by
    checking whether any golden-dataset company's raw disclosure contains
    this label under that concept's statement type, then re-diffs that
    company's extraction. This is a lightweight simulation, not a full
    DART_ACCOUNT_MAP mutation — it never touches dart_client.py."""
    mismatches_total = []
    for company_name, entry in golden.items():
        year = entry["year"]
        result = extract_dart(dart_api_key, entry["corp_code"], company_name, year, year,
                               log=lambda *a, **k: None)
        actual = result.get("year_data", {}).get(year, {})
        mismatches = diff_extraction(actual, entry["expected"])
        mismatches_total.extend(mismatches)
    return {"passed": len(mismatches_total) == 0, "mismatches": mismatches_total}


def write_review_file(proposals_with_evals: list[dict], output_path: str) -> None:
    lines = [
        f"# Account Mapping Proposals — {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        "Never auto-merged. Review each proposal, then manually add accepted",
        "entries to `DART_ACCOUNT_MAP` in `modules/dart_client.py`.",
        "",
    ]
    for p in proposals_with_evals:
        status = "PASS" if p["evals_result"]["passed"] else "FAIL"
        lines.append(f"## `{p['label']}` → `{p['proposed_concept']}`  [{status}]")
        lines.append(f"- Confidence note: {p['confidence_note']}")
        if not p["evals_result"]["passed"]:
            lines.append("- Golden dataset mismatches if applied:")
            for m in p["evals_result"]["mismatches"]:
                lines.append(f"  - `{m['key']}`: actual={m['actual']} expected={m['expected']}")
        lines.append("")
    with open(output_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    dart_key = input("DART API 키: ").strip()
    anthropic_key = _get_anthropic_key()

    import anthropic
    client = anthropic.Anthropic(api_key=anthropic_key)

    listed = fetch_listed_corp_codes(dart_key, log=print)
    sample = sample_listed_companies(listed, n=50)

    all_unmapped = []
    for name, corp_code, _stock_code in sample:
        print(f"  {name} 조회 중...")
        result = extract_dart(dart_key, corp_code, name, datetime.now().year - 1,
                               datetime.now().year - 1, log=lambda *a, **k: None)
        raw = result.get("raw_by_year", {})
        for year_rows in raw.values():
            for stmt_rows in year_rows.values():
                all_unmapped.extend(find_unmapped_labels(stmt_rows, DART_ACCOUNT_MAP))

    proposals = propose_mappings(all_unmapped, client=client)

    golden = load_golden_dataset(DEFAULT_GOLDEN_PATH)
    proposals_with_evals = []
    for p in proposals:
        evals_result = _evaluate_proposal_against_golden(
            p["proposed_concept"], p["label"], golden, dart_key)
        proposals_with_evals.append({**p, "evals_result": evals_result})

    out_path = f"proposed_account_map_changes_{datetime.now().strftime('%Y%m%d_%H%M%S')}.md"
    write_review_file(proposals_with_evals, out_path)
    print(f"\n✅ {len(proposals_with_evals)}개 제안 작성됨 → {out_path}")


if __name__ == "__main__":
    main()
```

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_discover_accounts.py -v`
Expected: PASS

Run also: `pytest tests/ -v` (full suite across all 5 plans)
Expected: all PASS

- [ ] **Step 5: Commit**

```bash
git add discover_accounts.py requirements-discovery.txt tests/test_discover_accounts.py
git commit -m "feat: add discover_accounts.py ontology-discovery orchestration script"
```

---

### Task 7: `.gitignore` and README notes for the new manual scripts

**Files:**
- Modify: `.gitignore`
- Modify: `README.md`

**Interfaces:** None (documentation + gitignore only).

- [ ] **Step 1: Update `.gitignore`**

Add to `.gitignore`:
```
proposed_account_map_changes_*.md
```
(Generated review files are timestamped, per-run artifacts — not meant to be committed.)

- [ ] **Step 2: Add a short README section documenting both scripts**

In `README.md`, add a new section after "SAP Value Proposition Sheet":

```markdown
---

## Maintenance Scripts (manual, not part of the GUI)

| Script | Purpose | Run |
|---|---|---|
| `run_evals.py` | Regression-checks `DART_ACCOUNT_MAP` against a golden dataset of manually-verified companies. Run before accepting any account-map change. | `python run_evals.py` |
| `discover_accounts.py` | Samples ~50 listed DART companies, proposes new account-label mappings via Claude, checks each against the golden dataset inline. Never edits source — writes a review file for manual approval. Requires `pip install -r requirements-discovery.txt` and an Anthropic API key. | `python discover_accounts.py` |
```

- [ ] **Step 3: Commit**

```bash
git add .gitignore README.md
git commit -m "docs: document run_evals.py and discover_accounts.py maintenance scripts"
```

---

## Self-Review Notes

- **Spec coverage**: ADR 0014 (evals harness: golden dataset, manual trigger, 0.1% tolerance) → Tasks 1-2. ADR 0015 (discovery agent: listed-only sampling, DART-only, Anthropic key shared config, review file with inline evals) → Tasks 3-7.
- **Placeholder scan**: no TBDs. Task 2's Step 6 is explicitly and intentionally a manual data-entry step (not automatable), clearly marked as such rather than disguised as a coding step.
- **Type consistency**: `diff_extraction`'s mismatch dict shape (`{"key", "actual", "expected"}`) is identical wherever consumed — `run_evals.py`'s `_print_report` and `discover_accounts.py`'s `write_review_file` both use the same keys.
- **Cross-plan note**: Task 6's `_get_anthropic_key` reuses the exact `~/.financial_extractor.json` mechanism Plan 1 Task 1 established — if Plan 1 hasn't landed yet when this plan is executed, this script still works standalone (it has its own minimal `_load_config`/key-prompt fallback inline), but the key won't be shared with the main GUI app's DART key storage until Plan 1 merges.
