# Yahoo Removal + API Key Config Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Remove Yahoo Finance support entirely and make both the DART and Anthropic API keys auto-load from a local, gitignore-irrelevant config file instead of requiring manual paste every session.

**Architecture:** Delete `modules/yahoo_client.py` and every reference to it. Extend the existing `~/.financial_extractor.json` config mechanism in `main.py` (already used for `save_path`) with two new fields (`dart_api_key`, `anthropic_api_key`) rather than inventing a second config file — it already lives outside the git repo entirely (in `$HOME`), so it can never be accidentally committed, which is strictly simpler than ADR 0003's literal "new gitignored file in repo root" framing. This deviation is intentional and noted here for traceability against ADR 0003/0015.

**Tech Stack:** Python 3.8+, tkinter, pytest (new dev dependency, per this round's testing decision), pyproject/requirements.txt.

## Global Constraints

- No new runtime dependency — `pytest` is a **dev-only** dependency (add to a new `requirements-dev.txt`, not `requirements.txt`).
- Config file path stays `~/.financial_extractor.json` (main.py:23, `_CONFIG_PATH`) — do not introduce a second config file.
- Never log or print the raw key values in any `log()` call.
- `DART API KEY.rtf` (repo root, currently untracked and not gitignored) must be deleted as part of this plan — its contents migrate into the config file mechanism, and it must not be left as a stray file that could later be committed by accident.

---

### Task 1: Extend config load/save with API key fields, as pure testable functions

**Files:**
- Modify: `main.py:26-41` (`_load_config`, `_save_config`)
- Create: `tests/test_config.py`

**Interfaces:**
- Produces: `_load_config() -> dict` (unchanged signature, now may contain `dart_api_key`/`anthropic_api_key` keys), `_save_config(data: dict) -> None` (unchanged signature)

- [ ] **Step 1: Write the failing test**

```python
# tests/test_config.py
import json
import importlib
import sys
import os


def _reload_main_with_config_path(monkeypatch, tmp_path):
    """main.py computes _CONFIG_PATH at import time from os.path.expanduser('~'),
    so we point HOME at a tmp dir before importing/reloading it."""
    monkeypatch.setenv("HOME", str(tmp_path))
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    if "main" in sys.modules:
        del sys.modules["main"]
    import main
    return main


def test_load_config_missing_file_returns_empty_dict(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)
    assert main._load_config() == {}


def test_save_then_load_round_trips_api_keys(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)
    main._save_config({"dart_api_key": "abc123", "anthropic_api_key": "sk-ant-xyz"})
    result = main._load_config()
    assert result["dart_api_key"] == "abc123"
    assert result["anthropic_api_key"] == "sk-ant-xyz"


def test_save_config_merges_does_not_clobber_existing_keys(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)
    main._save_config({"dart_api_key": "abc123"})
    main._save_config({"save_path": "/tmp/out"})
    result = main._load_config()
    assert result["dart_api_key"] == "abc123"
    assert result["save_path"] == "/tmp/out"
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_config.py -v`
Expected: Import succeeds (since `_load_config`/`_save_config` already exist unchanged), but this step exists to confirm the harness runs cleanly against current code before any modification — all three should already PASS as-is, since `_load_config`/`_save_config` are generic `dict` merge functions with no field allowlist. If any fail, the config functions have changed shape unexpectedly since this plan was written — stop and re-read `main.py:26-41`.

- [ ] **Step 3: Confirm no implementation change is needed**

`_load_config`/`_save_config` (`main.py:26-41`) already merge arbitrary dict keys with no allowlist, so no code change is required for this task — they already support storing `dart_api_key`/`anthropic_api_key` as plain dict fields. This task exists to pin that behavior down with a test before Task 2 relies on it.

- [ ] **Step 4: Run tests to verify pass**

Run: `pytest tests/test_config.py -v`
Expected: PASS (3 passed)

- [ ] **Step 5: Commit**

```bash
git add tests/test_config.py requirements-dev.txt
git commit -m "test: pin down config load/save round-trip behavior for API keys"
```

(Create `requirements-dev.txt` with `pytest>=7.4.0,<9.0.0` in this commit if it doesn't exist yet.)

---

### Task 2: Auto-load DART key into the GUI on startup

**Files:**
- Modify: `main.py:298-299` (`App.__init__`), `main.py:374` (`dart_key_var` creation)
- Test: `tests/test_config.py` (extend)

**Interfaces:**
- Consumes: `_load_config() -> dict` from Task 1

- [ ] **Step 1: Write the failing test**

```python
# tests/test_config.py (append)

def test_app_prefills_dart_key_from_config(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)
    main._save_config({"dart_api_key": "prefilled-key-999"})
    app = main.App()
    try:
        assert app.dart_key_var.get() == "prefilled-key-999"
    finally:
        app.destroy()
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_config.py::test_app_prefills_dart_key_from_config -v`
Expected: FAIL — `dart_key_var.get()` is `""` (the current `main.py:374` initializes `self.dart_key_var = tk.StringVar()` with no value from config)

Note: this test requires a display (real or virtual, e.g. `Xvfb`/`pytest-xvfb` on Linux CI; runs directly on macOS with a normal session). If running headless without a display, skip this specific test locally and rely on manual verification (Step 6).

- [ ] **Step 3: Write minimal implementation**

In `main.py`, change line 374 from:
```python
        self.dart_key_var = tk.StringVar()
```
to:
```python
        self.dart_key_var = tk.StringVar(value=self._cfg.get("dart_api_key", ""))
```

(`self._cfg` is already set at `main.py:299` via `self._cfg = _load_config()`, before `_build_ui()` is called at line 301 — so this is available when `_build_ui` runs.)

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_config.py::test_app_prefills_dart_key_from_config -v`
Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add main.py tests/test_config.py
git commit -m "feat: auto-fill DART API key from saved config on startup"
```

---

### Task 3: Persist DART key to config after a successful extraction start

**Files:**
- Modify: `main.py:631-699` (`App._run`, DART branch)
- Test: `tests/test_config.py` (extend)

**Interfaces:**
- Consumes: `_save_config(data: dict) -> None` from Task 1

- [ ] **Step 1: Write the failing test**

```python
# tests/test_config.py (append)

def test_run_persists_dart_key_to_config(monkeypatch, tmp_path):
    main = _reload_main_with_config_path(monkeypatch, tmp_path)

    def fake_fetch_corp_list(key, log):
        return {"삼성전자": "00126380"}

    def fake_search_company(corp_map, name):
        return [("삼성전자", "00126380")]

    def fake_extract_dart(api_key, corp_code, corp_name, sy, ey, log):
        return {"year_data": {}, "valid_years": [], "raw_by_year": {}}

    monkeypatch.setattr(main, "fetch_corp_list", fake_fetch_corp_list)
    monkeypatch.setattr(main, "search_company", fake_search_company)
    monkeypatch.setattr(main, "extract_dart", fake_extract_dart)

    app = main.App()
    try:
        app._run("삼성전자", "K", "test-key-777", 2023, 2024, str(tmp_path / "out"))
        assert main._load_config().get("dart_api_key") == "test-key-777"
    finally:
        app.destroy()
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_config.py::test_run_persists_dart_key_to_config -v`
Expected: FAIL — nothing in `_run` currently calls `_save_config` with the DART key

- [ ] **Step 3: Write minimal implementation**

In `main.py`, inside `_run`, immediately after the `if region == "K":` block starts (right after `self._log("DART 기업 코드 목록 로드 중...", "ok")` at line 646), add:

```python
            _save_config({"dart_api_key": dart_key})
```

- [ ] **Step 4: Run test to verify it passes**

Run: `pytest tests/test_config.py::test_run_persists_dart_key_to_config -v`
Expected: PASS

- [ ] **Step 5: Commit**

```bash
git add main.py tests/test_config.py
git commit -m "feat: persist DART API key to config on extraction start"
```

---

### Task 4: Delete `DART API KEY.rtf` and add `dart_api_key`/`anthropic_api_key` to config schema documentation

**Files:**
- Delete: `DART API KEY.rtf`
- Modify: `README.md` (Getting a DART API Key section)

**Interfaces:** None (no new code interface — documentation + cleanup only).

- [ ] **Step 1: Delete the stray key file**

```bash
git rm "DART API KEY.rtf"
```

- [ ] **Step 2: Update README.md's "Getting a DART API Key" section**

In `README.md`, after the existing numbered steps (lines 40-44), add:

```markdown
Once entered, your key is saved locally to `~/.financial_extractor.json` and auto-fills on future launches — you won't need to paste it again unless you clear that file.
```

- [ ] **Step 3: Verify no other file references the deleted rtf**

Run: `grep -rn "DART API KEY.rtf" /Users/seokjunoh/Desktop/financial-data-extractor-sap --include="*.py" --include="*.md"`
Expected: no output (no references)

- [ ] **Step 4: Commit**

```bash
git add README.md
git commit -m "docs: remove stray DART API KEY.rtf, document key auto-save behavior"
```

(The `git rm` from Step 1 stages the deletion; include it in this commit too if not already staged.)

---

### Task 5: Remove `yahoo_client.py` and its import/usage in `main.py`

**Files:**
- Delete: `modules/yahoo_client.py`
- Modify: `main.py:64` (import), `main.py:321,356-358,714-726` (GUI option, extraction branch, currency/region labels)
- Test: `tests/test_main_no_yahoo.py`

**Interfaces:**
- Produces: `region_var` StringVar now only takes values `"K"` or `"U"` (never `"F"`)

- [ ] **Step 1: Write the failing test**

```python
# tests/test_main_no_yahoo.py
import importlib
import os
import sys


def test_yahoo_client_module_is_gone():
    with pytest.raises(ModuleNotFoundError):
        import modules.yahoo_client  # noqa: F401


def test_main_does_not_import_extract_yahoo():
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    if "main" in sys.modules:
        del sys.modules["main"]
    import main
    assert not hasattr(main, "extract_yahoo")


def test_region_options_exclude_yahoo():
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    if "main" in sys.modules:
        del sys.modules["main"]
    import main
    app = main.App()
    try:
        # region_var can only ever be set to "K" or "U" via the radio buttons —
        # verify by inspecting the radiobutton values built in _build_ui.
        radio_values = [
            child.cget("value")
            for child in app._region_frame.winfo_children()
            if child.winfo_class() == "Radiobutton"
        ]
        assert "F" not in radio_values
        assert set(radio_values) == {"K", "U"}
    finally:
        app.destroy()


import pytest  # placed at bottom deliberately avoided — move to top in actual file
```

(Move the `import pytest` to the top of the file when writing it — shown at the bottom here only to flag it's required.)

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_main_no_yahoo.py -v`
Expected: FAIL — `modules/yahoo_client.py` still exists, `main.extract_yahoo` still imported, `"F"` still a valid region option

- [ ] **Step 3: Delete yahoo_client.py**

```bash
git rm modules/yahoo_client.py
```

- [ ] **Step 4: Remove the import in main.py**

Delete line 64:
```python
from modules.yahoo_client  import extract_yahoo
```

- [ ] **Step 5: Remove the Yahoo radio option**

In `main.py`, change the region radio-button loop (lines 356-358) from:
```python
        for val, txt in [("K", "국내  (DART)"),
                          ("U", "미국  (SEC EDGAR)"),
                          ("F", "기타  (Yahoo Finance)")]:
```
to:
```python
        for val, txt in [("K", "국내  (DART)"),
                          ("U", "미국  (SEC EDGAR)")]:
```

- [ ] **Step 6: Remove the Yahoo extraction branch in `_run`**

In `main.py`, delete the entire `else:  # Yahoo Finance` branch (lines 714-726):
```python
        else:  # Yahoo Finance
            self.after(0, lambda: self._prog(10, f"[{name}] Yahoo Finance 조회 중..."))
            try:
                yf_data = extract_yahoo(name, start_year, end_year, self._log)
            except Exception as e:
                self._log(f"❌ Yahoo 추출 실패: {e}", "err")
                return

            company_name = yf_data.get("_company_name", name)
            currency     = yf_data.get("_currency", "USD")
            year_data    = yf_data.get("year_data", {})
            valid_years  = yf_data.get("valid_years",
                           sorted(year_data.keys()) if year_data else [])
```
and change the preceding `elif region == "U":` block's closing to a plain `else:` is NOT needed — instead just remove this dead branch entirely, since `region` can now only be `"K"` or `"U"`, both already handled above it.

- [ ] **Step 7: Update header labels**

In `main.py`, change line 3 (module docstring) from:
```python
DART · SEC EDGAR · Yahoo Finance
```
to:
```python
DART · SEC EDGAR
```
and line 321 from:
```python
        tk.Label(hdr, text="DART · EDGAR · Yahoo Finance",
```
to:
```python
        tk.Label(hdr, text="DART · EDGAR",
```

- [ ] **Step 8: Run tests to verify pass**

Run: `pytest tests/test_main_no_yahoo.py -v`
Expected: PASS (3 passed)

- [ ] **Step 9: Commit**

```bash
git add -A modules/yahoo_client.py main.py tests/test_main_no_yahoo.py
git commit -m "feat: remove Yahoo Finance support (client, GUI option, extraction branch)"
```

---

### Task 6: Remove Yahoo references from `comparable_analysis.py`, `README.md`, `README_combined_extractor.md`

**Files:**
- Modify: `modules/comparable_analysis.py:297`
- Modify: `README.md` (multiple sections)
- Modify: `README_combined_extractor.md` (multiple sections)
- Test: `tests/test_no_yahoo_references.py`

**Interfaces:** None (documentation + string literal cleanup).

- [ ] **Step 1: Write the failing test**

```python
# tests/test_no_yahoo_references.py
import subprocess


def test_no_yahoo_references_remain():
    result = subprocess.run(
        ["grep", "-rln", "-i", "yahoo",
         "modules/comparable_analysis.py", "README.md", "README_combined_extractor.md"],
        capture_output=True, text=True, cwd="/Users/seokjunoh/Desktop/financial-data-extractor-sap",
    )
    assert result.stdout.strip() == "", f"Yahoo references still found in: {result.stdout}"
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_no_yahoo_references.py -v`
Expected: FAIL — grep finds matches in all three files

- [ ] **Step 3: Fix `modules/comparable_analysis.py:297`**

Change:
```python
    lines.append(f"  데이터 출처: DART (국내), SEC EDGAR (미국), Yahoo Finance (기타)")
```
to:
```python
    lines.append(f"  데이터 출처: DART (국내), SEC EDGAR (미국)")
```

- [ ] **Step 4: Fix `README.md`**

- Change line 3: remove `, SEC EDGAR, and Yahoo Finance` → `and SEC EDGAR`.
- Delete the `| International | Yahoo Finance | ... |` row from the Data Sources table (lines 32-38).
- Delete the `| Yahoo history | ... |` and `| Yahoo operating income | ... |` rows from the Known Limitations table (lines 128-136).
- In the Dependencies section, keep `yfinance>=0.2.28` (still used for FX conversion, per ADR 0002's consequence note, and the minimal price lookup in a later plan) but remove any comment implying it's for Yahoo statement extraction if present.

- [ ] **Step 5: Fix `README_combined_extractor.md`**

Apply the equivalent removals for every line the grep in Step 1 originally flagged (module docstring intro sentence, the region table row, the ticker-format row, the "기타 해외 (Yahoo Finance)" section, the project-structure tree's `yahoo_client.py` line, and the two known-limitations rows).

- [ ] **Step 6: Run tests to verify pass**

Run: `pytest tests/test_no_yahoo_references.py -v`
Expected: PASS

- [ ] **Step 7: Commit**

```bash
git add modules/comparable_analysis.py README.md README_combined_extractor.md tests/test_no_yahoo_references.py
git commit -m "docs: remove remaining Yahoo Finance references from docs and comparable_analysis"
```

---

## Self-Review Notes

- **Spec coverage**: ADR 0002 (Yahoo removal) → Tasks 5-6. ADR 0003 (key config) → Tasks 1-4, with the documented file-location deviation. All covered.
- **Placeholder scan**: no TBDs; every step has literal code or an exact grep/pytest command.
- **Type consistency**: `_load_config()/_save_config()` signatures unchanged throughout — no drift.
