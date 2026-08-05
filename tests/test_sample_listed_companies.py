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
