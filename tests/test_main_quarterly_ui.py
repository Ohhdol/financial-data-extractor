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


def test_sap_checkbox_disabled_and_unchecked_in_quarterly_mode():
    """Regression: SAP analysis is annual-only (_generate_sap_analysis indexes
    valid_years[-1]), but the checkbox stayed live in quarterly mode, so the run
    crashed with IndexError after the DART API calls were already spent."""
    app = main.App()
    try:
        app.region_var.set("K")
        app._on_region_change()
        app.sap_var.set(True)
        app.period_type_var.set("quarterly")
        app._on_period_type_change()
        assert app.sap_var.get() is False
        assert str(app._sap_check.cget("state")) == "disabled"
    finally:
        app.destroy()


def test_sap_checkbox_reenabled_when_switching_back_to_annual():
    app = main.App()
    try:
        app.region_var.set("K")
        app._on_region_change()
        app.period_type_var.set("quarterly")
        app._on_period_type_change()
        app.period_type_var.set("annual")
        app._on_period_type_change()
        assert str(app._sap_check.cget("state")) != "disabled"
    finally:
        app.destroy()


def test_sap_checkbox_reenabled_when_switching_region_to_edgar():
    """Switching to EDGAR forces period_type back to annual; the SAP checkbox
    must come back with it."""
    app = main.App()
    try:
        app.region_var.set("K")
        app._on_region_change()
        app.period_type_var.set("quarterly")
        app._on_period_type_change()
        app.region_var.set("U")
        app._on_region_change()
        assert str(app._sap_check.cget("state")) != "disabled"
    finally:
        app.destroy()
