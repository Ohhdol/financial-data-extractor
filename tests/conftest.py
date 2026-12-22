# tests/conftest.py
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest

from modules import dart_client


@pytest.fixture(autouse=True)
def _no_real_industry_lookup(monkeypatch):
    """ADR 0029's DART company.json lookup must never hit the network from a test
    that doesn't care about it — default every run to "unclassified". Tests that
    exercise the lookup itself bind the real function at import time (before this
    fixture runs) or override main.fetch_industry_code explicitly."""
    monkeypatch.setattr(dart_client, "fetch_industry_code", lambda *a, **k: None)
    main_module = sys.modules.get("main")
    if main_module is not None and hasattr(main_module, "fetch_industry_code"):
        monkeypatch.setattr(main_module, "fetch_industry_code", lambda *a, **k: None)
