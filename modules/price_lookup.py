"""
Minimal price lookup — just enough to compute EV/EBITDA (ADR 0022).
Not a price-history feature. Not a general quote utility.
"""
from __future__ import annotations

from typing import Optional

import yfinance as yf


def _fetch(ticker_str: str) -> Optional[dict]:
    try:
        fast = yf.Ticker(ticker_str).fast_info
        price = fast.get("lastPrice") or fast.get("last_price")
        shares = fast.get("shares") or fast.get("sharesOutstanding")
        if price and shares:
            return {"price": float(price), "shares_outstanding": float(shares),
                    "ticker": ticker_str}
    except Exception:
        pass
    return None


def resolve_kr_price(stock_code: str) -> Optional[dict]:
    """Try KOSPI (.KS) first, fall back to KOSDAQ (.KQ). No static exchange
    reference table — companies occasionally migrate exchanges (ADR 0022)."""
    result = _fetch(f"{stock_code}.KS")
    if result is not None:
        return result
    return _fetch(f"{stock_code}.KQ")


def resolve_us_price(ticker: str) -> Optional[dict]:
    return _fetch(ticker)


def get_market_cap(region: str, identifier: str) -> Optional[dict]:
    """region: 'K' (DART stock_code) or 'U' (EDGAR ticker, already yfinance-compatible)."""
    try:
        if region == "K":
            return resolve_kr_price(identifier)
        return resolve_us_price(identifier)
    except Exception:
        return None
