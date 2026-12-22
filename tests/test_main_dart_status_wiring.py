# tests/test_main_dart_status_wiring.py — ADR 0029 §7 wiring in main._run
import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest

import main
from modules.dart_client import DartAuthError


def _drain_log(app) -> str:
    lines = []
    while not app._log_q.empty():
        msg, _tag = app._log_q.get_nowait()
        lines.append(str(msg))
    return "\n".join(lines)


@pytest.fixture
def app(monkeypatch):
    monkeypatch.setattr(main, "_save_config", lambda data: None)
    monkeypatch.setattr(main._sp, "run", lambda *a, **k: None)
    monkeypatch.setattr(main, "fetch_corp_list", lambda key, log: {"테스트": "00000001"})
    monkeypatch.setattr(main, "search_company", lambda m, n: [("테스트", "00000001")])
    monkeypatch.setattr(main, "fetch_stock_codes", lambda key, codes, log: {})
    a = main.App()
    a._running = True
    try:
        yield a
    finally:
        a.destroy()


def _run(app, tmp_path):
    app._run("테스트", "K", "SECRETKEY", 2022, 2024, str(tmp_path))


def test_run_passes_failed_years_and_basis_to_build_excel(app, monkeypatch, tmp_path):
    captured = {}
    monkeypatch.setattr(main, "extract_dart", lambda *a, **k: {
        "year_data": {2023: {"operating_income": 1.0}, 2024: {"operating_income": 2.0}},
        "valid_years": [2023, 2024], "raw_by_year": {},
        "fs_used_by_year": {2023: "CFS", 2024: "OFS"}, "failed_years": {2022: "020"}})
    monkeypatch.setattr(main, "build_excel", lambda **kw: captured.update(kw) or kw["output_path"])
    _run(app, tmp_path)
    assert captured["failed_years"] == [2022]
    assert captured["fs_basis_by_year"] == {2023: "CFS", 2024: "OFS"}


def test_run_reports_auth_error_clearly_and_builds_nothing(app, monkeypatch, tmp_path):
    def reject(*a, **k):
        raise DartAuthError("010", "등록되지 않은 키입니다.")
    monkeypatch.setattr(main, "extract_dart", reject)
    built = []
    monkeypatch.setattr(main, "build_excel", lambda **kw: built.append(kw))
    _run(app, tmp_path)
    log = _drain_log(app)
    assert "인증" in log and "010" in log
    assert "SECRETKEY" not in log
    assert built == []


def test_run_when_every_year_failed_says_lookup_failed_not_no_data(app, monkeypatch, tmp_path):
    monkeypatch.setattr(main, "extract_dart", lambda *a, **k: {
        "year_data": {}, "valid_years": [], "raw_by_year": {},
        "fs_used_by_year": {}, "failed_years": {2022: "020", 2023: "020", 2024: "020"}})
    built = []
    monkeypatch.setattr(main, "build_excel", lambda **kw: built.append(kw))
    _run(app, tmp_path)
    log = _drain_log(app)
    assert "조회 실패" in log
    assert built == []
