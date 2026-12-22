# tests/test_dart_status_codes.py — ADR 0029 §7: classify DART response statuses
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest
from openpyxl import Workbook

import modules.dart_client as dart_client
from modules.excel_builder import _write_cover, build_excel

_OK_ROWS = [
    {"sj_div": "IS", "account_nm": "영업이익", "thstrm_amount": "900"},
    {"sj_div": "BS", "account_nm": "자산총계", "thstrm_amount": "5000"},
]


class _Resp:
    def __init__(self, payload):
        self._payload = payload

    def raise_for_status(self):
        pass

    def json(self):
        return self._payload


def _http(monkeypatch, payloads):
    """requests.get returns the queued payloads in order; records call count."""
    calls = []
    queue = list(payloads)

    def fake_get(url, params=None, timeout=None):
        calls.append(params)
        return _Resp(queue.pop(0))

    monkeypatch.setattr(dart_client.requests, "get", fake_get)
    monkeypatch.setattr(dart_client.time, "sleep", lambda *_: None)
    return calls


# ── _get: retry on transient status, abort on auth status ──
@pytest.mark.parametrize("status", ["020", "800", "900"])
def test_get_retries_transient_status_then_succeeds(monkeypatch, status):
    calls = _http(monkeypatch, [{"status": status}, {"status": "000", "list": _OK_ROWS}])
    data = dart_client._get("http://x", {})
    assert data["status"] == "000"
    assert len(calls) == 2


def test_get_returns_transient_status_after_retries_exhausted_without_raising(monkeypatch):
    calls = _http(monkeypatch, [{"status": "020"}] * 3)
    assert dart_client._get("http://x", {})["status"] == "020"
    assert len(calls) == 3


@pytest.mark.parametrize("status", ["010", "011", "012", "901"])
def test_get_aborts_immediately_on_auth_status(monkeypatch, status):
    calls = _http(monkeypatch, [{"status": status, "message": "bad key"}] * 3)
    with pytest.raises(dart_client.DartAuthError) as exc:
        dart_client._get("http://x", {"crtfc_key": "SECRET"})
    assert len(calls) == 1
    assert "SECRET" not in str(exc.value)  # message must never echo the API key


def test_get_does_not_retry_no_data_status(monkeypatch):
    calls = _http(monkeypatch, [{"status": "013"}])
    assert dart_client._get("http://x", {})["status"] == "013"
    assert len(calls) == 1


# ── extract_dart: per-year classification ──
def _extract(monkeypatch, by_fs):
    """by_fs: {"CFS": status_or_None, "OFS": ...}; records which fs_div were asked."""
    asked = []

    def fake_get(url, params, retries=3):
        asked.append(params["fs_div"])
        status = by_fs[params["fs_div"]]
        return {"status": status, "list": _OK_ROWS if status == "000" else []}

    monkeypatch.setattr(dart_client, "_get", fake_get)
    result = dart_client.extract_dart("KEY", "0", "테스트", 2024, 2024, lambda *_: None)
    return result, asked


def test_cfs_success_records_cfs_basis(monkeypatch):
    result, asked = _extract(monkeypatch, {"CFS": "000", "OFS": "000"})
    assert result["fs_used_by_year"] == {2024: "CFS"}
    assert asked == ["CFS"]


def test_cfs_no_data_falls_back_to_ofs_and_records_ofs_basis(monkeypatch):
    result, asked = _extract(monkeypatch, {"CFS": "013", "OFS": "000"})
    assert result["fs_used_by_year"] == {2024: "OFS"}
    assert asked == ["CFS", "OFS"]


def test_both_no_data_year_is_genuinely_undisclosed(monkeypatch):
    result, _ = _extract(monkeypatch, {"CFS": "013", "OFS": "013"})
    assert result["failed_years"] == {}
    assert result["valid_years"] == []


@pytest.mark.parametrize("status", ["020", "800", "900"])
def test_transient_cfs_failure_never_falls_through_to_ofs(monkeypatch, status):
    # A rate-limit on CFS must not silently substitute standalone (OFS) figures.
    result, asked = _extract(monkeypatch, {"CFS": status, "OFS": "000"})
    assert asked == ["CFS"]
    assert result["failed_years"] == {2024: status}
    assert result["valid_years"] == []


# ── Cover ──
def _cover(**kw):
    wb = Workbook()
    ws = wb.active
    _write_cover(ws, "테스트", "K", "KRW", 1.0, [2023, 2024], "2026-09-21", **kw)
    return "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)


def test_cover_reports_failed_years_distinctly_from_undisclosed():
    text = _cover(failed_years=[2022], missing_years=[2021])
    assert "조회 실패" in text and "FY2022" in text
    assert "공시된 재무제표 없음" in text and "FY2021" in text


def test_cover_flags_mixed_cfs_ofs_basis():
    text = _cover(fs_basis_by_year={2023: "CFS", 2024: "OFS"})
    assert "재무제표 기준" in text
    assert "별도" in text and "혼재" in text


def test_cover_uniform_cfs_basis_has_no_warning():
    text = _cover(fs_basis_by_year={2023: "CFS", 2024: "CFS"})
    assert "재무제표 기준" in text and "연결" in text
    assert "혼재" not in text


def test_cover_without_basis_info_is_unchanged():
    assert "재무제표 기준" not in _cover()


def test_build_excel_excludes_failed_years_from_missing_years(tmp_path):
    from openpyxl import load_workbook
    path = build_excel(
        output_path=str(tmp_path / "o.xlsx"), company="테스트", region="K",
        currency_original="KRW", year_data={2023: {"operating_income": 1.0}},
        valid_years=[2023], raw_by_year_dart=None, krw_rate=1.0,
        log=lambda *a, **k: None, requested_years=[2022, 2023], failed_years=[2022])
    cover = "\n".join(str(c.value) for row in load_workbook(path)["Cover"].iter_rows()
                      for c in row if c.value)
    assert "조회 실패" in cover
    assert "공시된 재무제표 없음" not in cover
