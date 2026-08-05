import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from unittest.mock import MagicMock
import modules.price_lookup as price_lookup


def _fake_ticker(fast_info_dict):
    m = MagicMock()
    m.fast_info = fast_info_dict
    return m


def test_resolve_kr_price_tries_ks_first(monkeypatch):
    calls = []

    def fake_ticker_ctor(ticker_str):
        calls.append(ticker_str)
        return _fake_ticker({"lastPrice": 70000.0, "shares": 5_969_782_550})

    monkeypatch.setattr(price_lookup.yf, "Ticker", fake_ticker_ctor)
    result = price_lookup.resolve_kr_price("005930")
    assert calls[0] == "005930.KS"
    assert result["price"] == 70000.0
    assert result["ticker"] == "005930.KS"


def test_resolve_kr_price_falls_back_to_kq_when_ks_has_no_data(monkeypatch):
    calls = []

    def fake_ticker_ctor(ticker_str):
        calls.append(ticker_str)
        if ticker_str.endswith(".KS"):
            return _fake_ticker({})  # no price data
        return _fake_ticker({"lastPrice": 15000.0, "shares": 10_000_000})

    monkeypatch.setattr(price_lookup.yf, "Ticker", fake_ticker_ctor)
    result = price_lookup.resolve_kr_price("999999")
    assert calls == ["999999.KS", "999999.KQ"]
    assert result["ticker"] == "999999.KQ"


def test_resolve_kr_price_returns_none_when_both_fail(monkeypatch):
    monkeypatch.setattr(price_lookup.yf, "Ticker", lambda t: _fake_ticker({}))
    assert price_lookup.resolve_kr_price("000000") is None


def test_resolve_us_price(monkeypatch):
    monkeypatch.setattr(price_lookup.yf, "Ticker",
                         lambda t: _fake_ticker({"lastPrice": 190.0, "shares": 15_000_000_000}))
    result = price_lookup.resolve_us_price("AAPL")
    assert result["price"] == 190.0


def test_get_market_cap_dispatches_by_region(monkeypatch):
    monkeypatch.setattr(price_lookup.yf, "Ticker",
                         lambda t: _fake_ticker({"lastPrice": 100.0, "shares": 1000.0}))
    kr = price_lookup.get_market_cap("K", "005930")
    us = price_lookup.get_market_cap("U", "AAPL")
    assert kr is not None and us is not None


def test_get_market_cap_exception_returns_none(monkeypatch):
    def raising_ticker(t):
        raise RuntimeError("network error")
    monkeypatch.setattr(price_lookup.yf, "Ticker", raising_ticker)
    assert price_lookup.get_market_cap("K", "005930") is None
