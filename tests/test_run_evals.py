# tests/test_run_evals.py
import sys
import os
import json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from run_evals import load_golden_dataset, run_evals, _print_report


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


def test_print_report_warns_loudly_when_nothing_was_verified(capsys):
    """An empty golden dataset yields zero reports. Printing nothing and
    exiting 0 reads as "everything passed" when nothing was checked."""
    passed = _print_report([])
    out = capsys.readouterr().out
    assert "empty" in out
    assert "nothing was verified" in out
    assert passed is False, (
        "an unverified run must not exit 0 as though the evals had passed"
    )


def test_print_report_still_passes_for_a_clean_non_empty_run(capsys):
    passed = _print_report([{"company": "테스트기업", "year": 2023, "mismatches": []}])
    out = capsys.readouterr().out
    assert "✅" in out
    assert passed is True


def test_run_evals_returns_no_reports_for_empty_golden_dataset(tmp_path):
    golden_path = tmp_path / "golden.json"
    golden_path.write_text(json.dumps({"_companies": {}}))
    assert run_evals("fake-key", str(golden_path), log=lambda *a, **k: None) == []
