"""
KRW conversion utility — yfinance 기반 실시간 환율
"""
from __future__ import annotations

import time
from typing import Optional

_CACHE: dict[str, float] = {}
_CACHE_TIME: dict[str, float] = {}
_TTL = 3600  # 1시간 캐시

FALLBACK_RATES = {
    "USD": 1380,
    "EUR": 1500,
    "JPY": 9.2,
    "GBP": 1750,
    "HKD": 177,
    "CNY": 191,
    "AUD": 895,
    "SGD": 1030,
    "TWD": 43,
    "CAD": 1005,
    "SEK": 131,
    "CHF": 1560,
    "DKK": 201,
    "NOK": 129,
}


def get_rate(from_currency: str) -> float:
    """from_currency → KRW 환율 반환"""
    fc = from_currency.upper()
    if fc == "KRW":
        return 1.0

    now = time.time()
    if fc in _CACHE and (now - _CACHE_TIME.get(fc, 0)) < _TTL:
        return _CACHE[fc]

    try:
        import yfinance as yf
        ticker = yf.Ticker(f"{fc}KRW=X")
        hist = ticker.history(period="5d")
        if not hist.empty:
            rate = float(hist["Close"].dropna().iloc[-1])
            if rate > 0:
                _CACHE[fc] = rate
                _CACHE_TIME[fc] = now
                return rate
    except Exception:
        pass

    rate = FALLBACK_RATES.get(fc, 1380)
    _CACHE[fc] = rate
    _CACHE_TIME[fc] = now
    return rate


def convert(value: Optional[float], from_currency: str) -> Optional[float]:
    if value is None:
        return None
    return value * get_rate(from_currency)
