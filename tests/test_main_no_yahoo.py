import os
import sys

import pytest


def test_yahoo_client_module_is_gone():
    with pytest.raises(ModuleNotFoundError):
        import modules.yahoo_client  # noqa: F401


def test_main_does_not_import_extract_yahoo():
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    if "main" in sys.modules:
        del sys.modules["main"]
    import main
    assert not hasattr(main, "extract_yahoo")


def test_region_options_exclude_yahoo():
    sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    if "main" in sys.modules:
        del sys.modules["main"]
    import main
    app = main.App()
    try:
        # region_var can only ever be set to "K" or "U" via the radio buttons —
        # verify by inspecting the radiobutton values built in _build_ui.
        radio_values = [
            child.cget("value")
            for child in app._region_frame.winfo_children()
            if child.winfo_class() == "Radiobutton"
        ]
        assert "F" not in radio_values
        assert set(radio_values) == {"K", "U"}
    finally:
        app.destroy()
