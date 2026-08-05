import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest

import modules.dart_client as dart_client_module
import discover_accounts as discover_accounts_module
from discover_accounts import write_review_file, _evaluate_proposal_against_golden


def _snapshot_account_map():
    return {k: list(v) for k, v in dart_client_module.DART_ACCOUNT_MAP.items()}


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


def test_write_review_file_renders_not_verified_for_passed_none(tmp_path):
    """An unverified proposal (empty golden dataset) must not render as [PASS]
    — "not verified" reading as "verified OK" defeats the inline evals check."""
    proposals = [
        {"label": "특수영업수익", "proposed_concept": "revenue",
         "confidence_note": "likely revenue variant",
         "evals_result": {"passed": None, "mismatches": [],
                          "note": "no golden dataset — not verified"}},
    ]
    out_path = tmp_path / "review.md"
    write_review_file(proposals, str(out_path))
    content = out_path.read_text(encoding="utf-8")
    assert "[NOT VERIFIED]" in content
    assert "[PASS]" not in content
    assert "[FAIL]" not in content
    assert "no golden dataset" in content


def test_evaluate_proposal_returns_not_verified_for_empty_golden():
    """Zero golden companies means zero diff iterations, which used to yield
    len(mismatches_total) == 0 -> passed True. It must report `None` instead."""
    result = _evaluate_proposal_against_golden("revenue", "특수매출", {}, "fake-key")
    assert result["passed"] is None
    assert result["mismatches"] == []
    assert "golden" in result.get("note", "")


def test_evaluate_proposal_empty_golden_checked_before_concept_validity():
    """Even a bogus concept reports 'not verified' rather than a fabricated
    FAIL when there's no dataset to verify against — neither answer is earned,
    but 'not verified' is the honest one."""
    result = _evaluate_proposal_against_golden("no_such_concept", "아무거나", {}, "fake-key")
    assert result["passed"] is None


def _golden_with_unmapped_revenue_row():
    """Golden dataset expecting revenue=1000.0, backed by a fake DART raw row
    whose account_nm ('특수매출') is NOT in the default DART_ACCOUNT_MAP —
    so baseline extraction leaves revenue unmatched (mismatch), and it only
    resolves if '특수매출' gets spliced into the 'revenue' candidate list."""
    return {
        "테스트기업": {"corp_code": "00000001", "year": 2023,
                     "expected": {"revenue": 1000.0}}
    }


def _fake_get_with_unmapped_row(url, params, retries=3):
    return {"status": "000", "list": [
        {"account_nm": "특수매출", "thstrm_amount": "1000", "sj_div": "IS"},
    ]}


def test_evaluate_proposal_genuinely_simulates_different_proposals(monkeypatch):
    """Two different proposals against the same golden dataset must produce
    genuinely different results: splicing the label into the concept that
    actually explains the mismatch fixes it (PASS); splicing the same label
    into an unrelated concept does nothing for the mismatch (FAIL). If the
    function ignored proposed_concept/label (the original bug), both calls
    would return the identical baseline result."""
    monkeypatch.setattr(dart_client_module, "_get", _fake_get_with_unmapped_row)
    golden = _golden_with_unmapped_revenue_row()

    helpful = _evaluate_proposal_against_golden("revenue", "특수매출", golden, "fake-key")
    unrelated = _evaluate_proposal_against_golden("cogs", "특수매출", golden, "fake-key")

    assert helpful["passed"] is True
    assert helpful["mismatches"] == []
    assert unrelated["passed"] is False
    assert any(m["key"] == "revenue" for m in unrelated["mismatches"])


def test_evaluate_proposal_restores_account_map_after_normal_run(monkeypatch):
    monkeypatch.setattr(dart_client_module, "_get", _fake_get_with_unmapped_row)
    golden = _golden_with_unmapped_revenue_row()

    before = _snapshot_account_map()
    result = _evaluate_proposal_against_golden("revenue", "특수매출", golden, "fake-key")
    after = _snapshot_account_map()

    assert result["passed"] is True  # sanity: the splice did take effect during the call
    assert before == after
    assert "특수매출" not in dart_client_module.DART_ACCOUNT_MAP["revenue"]


def test_evaluate_proposal_restores_account_map_even_on_exception(monkeypatch):
    def boom(*args, **kwargs):
        raise RuntimeError("simulated DART API failure")

    monkeypatch.setattr(discover_accounts_module, "extract_dart", boom)
    golden = _golden_with_unmapped_revenue_row()

    before = _snapshot_account_map()
    with pytest.raises(RuntimeError):
        _evaluate_proposal_against_golden("revenue", "특수매출", golden, "fake-key")
    after = _snapshot_account_map()

    assert before == after
    assert "특수매출" not in dart_client_module.DART_ACCOUNT_MAP["revenue"]


def test_evaluate_proposal_invalid_concept_does_not_crash():
    golden = _golden_with_unmapped_revenue_row()
    result = _evaluate_proposal_against_golden(
        "no_such_concept", "아무거나", golden, "fake-key")
    assert result["passed"] is False
    assert any(m["key"] == "proposed_concept" for m in result["mismatches"])
    assert any(m["actual"] == "no_such_concept" for m in result["mismatches"])
