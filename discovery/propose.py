"""Claude-assisted account-label mapping proposals (ADR 0015). Never writes
to DART_ACCOUNT_MAP directly — only returns proposals for the review file."""
from __future__ import annotations

import json
from typing import Optional

from modules.dart_client import DART_ACCOUNT_MAP

_CANONICAL_CONCEPTS = [k for k in DART_ACCOUNT_MAP.keys() if not k.startswith("_")]

_PROMPT_TEMPLATE = """You are helping maintain a Korean financial-statement account-name
mapping table for a data extraction tool. Below are account labels found in DART filings
that don't match any known canonical concept. For each label, propose which canonical
concept (from this list) it most likely corresponds to, if any: {concepts}

Labels to classify (JSON array of {{label, sj_div, sample_amount}}):
{labels_json}

Respond with ONLY a JSON array, no other text, in this exact shape:
[{{"label": "...", "proposed_concept": "...", "confidence_note": "..."}}]

Only include labels you have reasonable confidence about. Omit labels that don't
clearly correspond to any canonical concept."""


def propose_mappings(unmapped_labels: list[dict], client=None) -> list[dict]:
    if not unmapped_labels:
        return []

    if client is None:
        import anthropic
        client = anthropic.Anthropic()

    prompt = _PROMPT_TEMPLATE.format(
        concepts=", ".join(_CANONICAL_CONCEPTS),
        labels_json=json.dumps(unmapped_labels, ensure_ascii=False),
    )
    message = client.messages.create(
        model="claude-sonnet-5",
        max_tokens=2048,
        messages=[{"role": "user", "content": prompt}],
    )
    # Don't assume content[0] is the text block: with extended/adaptive thinking
    # the first block can be a ThinkingBlock (no .text), so content[0].text
    # would raise AttributeError and silently yield zero proposals. Take the
    # first block that actually carries text, wherever it sits.
    text_blocks = [b.text for b in message.content if hasattr(b, "text")]
    response_text = text_blocks[0] if text_blocks else ""
    try:
        return json.loads(response_text)
    except (json.JSONDecodeError, IndexError, AttributeError):
        return []
