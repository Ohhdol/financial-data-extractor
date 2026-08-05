import sys
import os
import json
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from discovery.propose import propose_mappings


class _FakeMessage:
    def __init__(self, text, leading_blocks=()):
        self.content = list(leading_blocks) + [type("Block", (), {"text": text})()]


class _ThinkingBlock:
    """Stands in for a ThinkingBlock: a content block with no `.text`."""
    type = "thinking"

    def __init__(self, thinking="reasoning..."):
        self.thinking = thinking


class _FakeMessages:
    def __init__(self, response_text, leading_blocks=()):
        self._response_text = response_text
        self._leading_blocks = leading_blocks

    def create(self, **kwargs):
        return _FakeMessage(self._response_text, self._leading_blocks)


class _FakeAnthropicClient:
    def __init__(self, response_text, leading_blocks=()):
        self.messages = _FakeMessages(response_text, leading_blocks)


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


def test_propose_mappings_skips_leading_thinking_block():
    """Regression: with extended/adaptive thinking enabled (the default on
    newer models), message.content[0] is a ThinkingBlock with no `.text`, so
    `message.content[0].text` raised AttributeError — swallowed by the broad
    except, silently returning zero proposals on every run."""
    fake_response = json.dumps([
        {"label": "특수영업수익", "proposed_concept": "revenue",
         "confidence_note": "Contains '영업수익', likely a revenue variant"}
    ])
    client = _FakeAnthropicClient(fake_response, leading_blocks=[_ThinkingBlock()])
    unmapped = [{"label": "특수영업수익", "sj_div": "IS", "sample_amount": "500"}]
    result = propose_mappings(unmapped, client=client)
    assert len(result) == 1
    assert result[0]["label"] == "특수영업수익"
    assert result[0]["proposed_concept"] == "revenue"


def test_propose_mappings_returns_empty_when_no_text_block_at_all():
    client = _FakeAnthropicClient(json.dumps([]))
    client.messages.create = lambda **kw: type("M", (), {"content": [_ThinkingBlock()]})()
    unmapped = [{"label": "테스트계정", "sj_div": "IS", "sample_amount": "100"}]
    assert propose_mappings(unmapped, client=client) == []
