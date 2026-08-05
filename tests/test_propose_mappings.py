import sys
import os
import json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from discovery.propose import propose_mappings


class _FakeMessage:
    def __init__(self, text):
        self.content = [type("Block", (), {"text": text})()]


class _FakeMessages:
    def __init__(self, response_text):
        self._response_text = response_text

    def create(self, **kwargs):
        return _FakeMessage(self._response_text)


class _FakeAnthropicClient:
    def __init__(self, response_text):
        self.messages = _FakeMessages(response_text)


def test_propose_mappings_parses_claude_response():
    fake_response = json.dumps([
        {"label": "특수영업수익", "proposed_concept": "revenue",
         "confidence_note": "Contains '영업수익', likely a revenue variant"}
    ])
    client = _FakeAnthropicClient(fake_response)
    unmapped = [{"label": "특수영업수익", "sj_div": "IS", "sample_amount": "500"}]
    result = propose_mappings(unmapped, client=client)
    assert result[0]["label"] == "특수영업수익"
    assert result[0]["proposed_concept"] == "revenue"


def test_propose_mappings_empty_input_no_api_call():
    calls = []
    client = _FakeAnthropicClient(json.dumps([]))
    client.messages.create = lambda **kw: calls.append(1) or _FakeMessage(json.dumps([]))
    result = propose_mappings([], client=client)
    assert result == []
    assert calls == []


def test_propose_mappings_handles_malformed_response_gracefully():
    client = _FakeAnthropicClient("not valid json")
    unmapped = [{"label": "테스트계정", "sj_div": "IS", "sample_amount": "100"}]
    result = propose_mappings(unmapped, client=client)
    assert result == []
