import sys
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import main


def test_period_type_dropdown_defaults_to_annual():
    app = main.App()
    try:
        assert app.period_type_var.get() == "annual"
    finally:
        app.destroy()


def test_quarterly_mode_hidden_when_region_is_edgar():
    app = main.App()
    try:
        app.region_var.set("U")
        app._on_region_change()
        # period-type dropdown itself should be disabled/hidden for EDGAR
        assert str(app._period_type_menu.cget("state")) == "disabled"
    finally:
        app.destroy()


def test_quarterly_mode_available_when_region_is_dart():
    app = main.App()
    try:
        app.region_var.set("K")
        app._on_region_change()
        assert str(app._period_type_menu.cget("state")) != "disabled"
    finally:
        app.destroy()
