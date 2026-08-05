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
