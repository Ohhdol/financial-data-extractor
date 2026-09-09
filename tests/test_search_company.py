import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import modules.dart_client as dart_client


CORP_MAP = {
    "NAVER": "00266961",
    "삼성전자": "00126380",
    "LG전자": "00401731",
}


def test_search_company_exact_match_case_insensitive():
    assert dart_client.search_company(CORP_MAP, "naver") == [("NAVER", "00266961")]
    assert dart_client.search_company(CORP_MAP, "Naver") == [("NAVER", "00266961")]
    assert dart_client.search_company(CORP_MAP, "NAVER") == [("NAVER", "00266961")]


def test_search_company_substring_match_case_insensitive():
    assert dart_client.search_company(CORP_MAP, "lg전자") == [("LG전자", "00401731")]


def test_search_company_still_matches_korean_exactly():
    assert dart_client.search_company(CORP_MAP, "삼성전자") == [("삼성전자", "00126380")]


def test_search_company_no_match_returns_empty():
    assert dart_client.search_company(CORP_MAP, "nonexistent") == []
