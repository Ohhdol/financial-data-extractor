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
