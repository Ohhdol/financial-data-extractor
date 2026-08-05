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
    # An empty golden dataset produces zero reports. Printing nothing and
    # exiting 0 reads as "everything passed" when in fact nothing was checked
    # — say so out loud (evals/golden_dataset.json ships empty by design;
    # populating it is a manual task).
    if not reports:
        print("⚠ golden dataset is empty — nothing was verified")
        print("  Populate evals/golden_dataset.json before relying on this check.")
        return False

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
