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

import modules.dart_client as dart_client_module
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
    """Simulates actually applying this proposal: temporarily splices `label`
    into DART_ACCOUNT_MAP[proposed_concept]'s candidate list (mutating the
    module-level dict in `modules.dart_client` in place, since extract_dart()
    reads that global directly — not a local copy), re-runs the golden-dataset
    extraction/diff loop with it applied, then restores the original candidate
    list in a `finally` block so the splice never outlives this call and never
    touches dart_client.py on disk (ADR 0015: never writes to DART_ACCOUNT_MAP
    means never persists a change to the source file — this in-memory
    splice-then-restore is exactly how "simulate applying it" is implemented).

    If `proposed_concept` isn't an existing DART_ACCOUNT_MAP key (a malformed
    or hallucinated LLM proposal), this doesn't crash — it reports a failed
    simulation instead so one bad proposal doesn't abort the whole discovery
    run.

    An empty `golden` is NOT a pass: with no companies to re-extract there is
    nothing to compare, so the loop below would run zero iterations and report
    `passed: True` — labelling every proposal [PASS] and defeating the whole
    point of the inline evals check (ADR 0015). Report `passed: None`
    ("not verified") instead, which write_review_file renders distinctly."""
    if not golden:
        return {
            "passed": None,
            "mismatches": [],
            "note": "no golden dataset — not verified",
        }

    account_map = dart_client_module.DART_ACCOUNT_MAP
    if proposed_concept not in account_map:
        return {
            "passed": False,
            "mismatches": [{
                "key": "proposed_concept",
                "actual": proposed_concept,
                "expected": "a valid DART_ACCOUNT_MAP key",
            }],
        }

    original_candidates = list(account_map[proposed_concept])
    try:
        if label not in account_map[proposed_concept]:
            account_map[proposed_concept] = original_candidates + [label]
        mismatches_total = []
        for company_name, entry in golden.items():
            year = entry["year"]
            result = extract_dart(dart_api_key, entry["corp_code"], company_name, year, year,
                                   log=lambda *a, **k: None)
            actual = result.get("year_data", {}).get(year, {})
            mismatches = diff_extraction(actual, entry["expected"])
            mismatches_total.extend(mismatches)
        return {"passed": len(mismatches_total) == 0, "mismatches": mismatches_total}
    finally:
        account_map[proposed_concept] = original_candidates


def write_review_file(proposals_with_evals: list[dict], output_path: str) -> None:
    lines = [
        f"# Account Mapping Proposals — {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "",
        "Never auto-merged. Review each proposal, then manually add accepted",
        "entries to `DART_ACCOUNT_MAP` in `modules/dart_client.py`.",
        "",
    ]
    for p in proposals_with_evals:
        passed = p["evals_result"]["passed"]
        # Three-state, not two: `None` means the proposal was never checked
        # (empty golden dataset). Rendering that as [PASS] would read as
        # "verified OK" when nothing was verified at all.
        if passed is None:
            status = "NOT VERIFIED"
        elif passed:
            status = "PASS"
        else:
            status = "FAIL"
        lines.append(f"## `{p['label']}` → `{p['proposed_concept']}`  [{status}]")
        lines.append(f"- Confidence note: {p['confidence_note']}")
        if passed is None:
            note = p["evals_result"].get("note", "not verified against any golden dataset")
            lines.append(f"- ⚠ {note} — verify manually before accepting.")
        elif not passed:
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
        # A company with no usable data (preferred-share entities, thinly
        # reporting filers — likely in any ~50-company random sample) makes
        # extract_dart return raw_by_year as an *empty DataFrame*, not a dict.
        # .values() on a DataFrame doesn't raise; it yields numpy arrays, which
        # then blow up on the nested .values() call and abort the whole batch.
        # Skip such companies instead.
        raw = result.get("raw_by_year", {})
        if not isinstance(raw, dict) or not raw:
            print(f"    → {name}: 데이터 없음, 건너뜀")
            continue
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
