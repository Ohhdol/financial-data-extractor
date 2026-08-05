import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import io
import zipfile
from unittest.mock import MagicMock
import modules.dart_client as dart_client


def _fake_corpcode_xml_zip():
    xml = b"""<result>
      <list><corp_code>00126380</corp_code><corp_name>\xec\x82\xbc\xec\x84\xb1\xec\xa0\x84\xec\x9e\x90</corp_name><stock_code>005930</stock_code></list>
      <list><corp_code>00164779</corp_code><corp_name>\xec\x9d\xb4\xea\xb1\xb4\xed\x9d\xa5\xec\x82\xb0\xec\x97\x85</corp_name><stock_code></stock_code></list>
    </result>"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("CORPCODE.xml", xml)
    return buf.getvalue()


def test_fetch_stock_codes_returns_only_requested_and_only_nonempty(monkeypatch):
    fake_response = MagicMock()
    fake_response.content = _fake_corpcode_xml_zip()
    fake_response.raise_for_status = lambda: None
    monkeypatch.setattr(dart_client.requests, "get", lambda *a, **k: fake_response)

    result = dart_client.fetch_stock_codes(
        "fake-key", {"00126380", "00164779"}, log=lambda *a, **k: None)
    assert result == {"00126380": "005930"}  # second entry excluded — empty stock_code
