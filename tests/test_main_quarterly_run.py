import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest

import main


@pytest.fixture
def stubs(monkeypatch):
    """Stubs the DART/Excel/OS boundaries _run_quarterly touches and records
    what each was called with."""
    rec = {"saved_config": [], "built": {}, "opened": [], "info_boxes": []}

    monkeypatch.setattr(main, "_save_config", lambda data: rec["saved_config"].append(data))
    monkeypatch.setattr(main.messagebox, "showinfo",
                        lambda *a, **k: rec["info_boxes"].append(a))
    monkeypatch.setattr(main._sp, "run", lambda *a, **k: rec["opened"].append(a))
    monkeypatch.setattr(main, "fetch_corp_list", lambda key, log: {"삼성전자": "00126380"})
    monkeypatch.setattr(main, "search_company", lambda m, n: [("삼성전자", "00126380")])
    monkeypatch.setattr(main, "extract_dart_quarterly", lambda *a, **k: {
        "quarterly_data": {(2024, 1): {"revenue": 1000.0}},
        "valid_periods": [(2024, 1)],
        "_currency": "KRW",
    })
    monkeypatch.setattr(main, "build_excel",
                        lambda **kw: rec["built"].update(kw) or kw["output_path"])
    return rec


@pytest.fixture
def app():
    a = main.App()
    a._running = True
    try:
        yield a
    finally:
        a.destroy()


def test_run_quarterly_mode_calls_extract_dart_quarterly_and_builds_labeled_filename(
        app, stubs, tmp_path):
    app.period_type_var.set("quarterly")
    app._run_quarterly("삼성전자", "test-key", 2024, 1, 2024, 1, str(tmp_path))
    assert stubs["built"]["quarterly_periods"] == [(2024, 1)]
    assert "FY2024Q1" in stubs["built"]["output_path"]


def test_run_quarterly_persists_dart_api_key(app, stubs, tmp_path):
    """_run persisted the key; _run_quarterly didn't, so a user who only ever
    ran in quarterly mode had to re-paste it on every launch."""
    app._run_quarterly("삼성전자", "my-dart-key", 2024, 1, 2024, 1, str(tmp_path))
    assert {"dart_api_key": "my-dart-key"} in stubs["saved_config"]


def test_run_quarterly_updates_progress_and_opens_output_folder(app, stubs, tmp_path):
    app._run_quarterly("삼성전자", "test-key", 2024, 1, 2024, 1, str(tmp_path))
    # progress updates are marshalled onto the Tk main thread via after(0, ...)
    app.update()
    assert app.prog_var.get() == 100
    assert stubs["opened"], "the output folder must be revealed on completion, as in _run"


def test_run_quarterly_shows_completion_messagebox(app, stubs, tmp_path):
    app._run_quarterly("삼성전자", "test-key", 2024, 1, 2024, 1, str(tmp_path))
    # the messagebox is scheduled with after(200, ...); let it come due
    app.after(300, app.quit)
    app.mainloop()
    assert stubs["info_boxes"], "a completion dialog must be shown, as in _run"
    assert any("FY2024Q1" in str(a) for a in stubs["info_boxes"][0])


def test_run_quarterly_shows_selector_dialog_on_multiple_matches(app, stubs, monkeypatch, tmp_path):
    """_run_quarterly silently picked candidates[0] — often the wrong company
    (e.g. a preferred-share entity). It must use the same disambiguation
    dialog _run does."""
    monkeypatch.setattr(main, "search_company", lambda m, n: [
        ("삼성전자", "00126380"), ("삼성전자우", "00126381")])
    shown = []

    def fake_select(candidates):
        shown.append(candidates)
        return candidates[1]

    monkeypatch.setattr(app, "_select_company", fake_select)
    app._run_quarterly("삼성전자", "test-key", 2024, 1, 2024, 1, str(tmp_path))
    assert len(shown) == 1 and len(shown[0]) == 2
    assert stubs["built"]["company"] == "삼성전자우", "the user's pick must be honoured"


def test_run_quarterly_aborts_when_selection_cancelled(app, stubs, monkeypatch, tmp_path):
    monkeypatch.setattr(main, "search_company", lambda m, n: [
        ("삼성전자", "00126380"), ("삼성전자우", "00126381")])
    monkeypatch.setattr(app, "_select_company", lambda candidates: None)
    app._run_quarterly("삼성전자", "test-key", 2024, 1, 2024, 1, str(tmp_path))
    assert stubs["built"] == {}, "no workbook may be built after a cancelled selection"


def test_run_quarterly_honours_cooperative_stop(app, stubs, tmp_path):
    """Pressing 중지 sets _running=False; _run_quarterly had no checks at all,
    so a run could not be cancelled once started."""
    app._running = False
    app._run_quarterly("삼성전자", "test-key", 2024, 1, 2024, 1, str(tmp_path))
    assert stubs["built"] == {}, "a stopped run must not go on to build a workbook"


def test_run_quarterly_reports_no_data_without_building(app, stubs, monkeypatch, tmp_path):
    monkeypatch.setattr(main, "extract_dart_quarterly", lambda *a, **k: {
        "quarterly_data": {}, "valid_periods": []})
    app._run_quarterly("삼성전자", "test-key", 2024, 1, 2024, 1, str(tmp_path))
    assert stubs["built"] == {}


def test_run_quarterly_does_not_leak_api_key_on_dart_failure(app, stubs, monkeypatch, tmp_path):
    import requests
    secret = "SECRETKEY123deadbeefcafe"

    def boom(*a, **k):
        raise requests.exceptions.HTTPError(
            "404 Client Error: Not Found for url: "
            f"https://opendart.fss.or.kr/api/fnlttSinglAcntAll.json?crtfc_key={secret}")

    monkeypatch.setattr(main, "extract_dart_quarterly", boom)
    app._run_quarterly("삼성전자", secret, 2024, 1, 2024, 1, str(tmp_path))

    lines = []
    while not app._log_q.empty():
        lines.append(str(app._log_q.get_nowait()[0]))
    log = "\n".join(lines)
    assert secret not in log, f"DART API key leaked into the GUI log:\n{log}"
    assert "분기 추출 실패" in log
