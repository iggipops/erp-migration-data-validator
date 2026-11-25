"""
Validator side of the AI Validation Gateway contract (utils/ai_gateway.py):
readiness check (FS 8.6.4), ai_check boundary check (FS 6.8), run-wide
AI-unavailable flag (FS 6.8).
"""
import datetime as dt
import sys
import types

import numpy as np
import pandas as pd
import pytest

from fake_gateway import FakeGateway
from utils import ai_gateway as g


# --- readiness (FS 8.6.4) --------------------------------------------------

def install(monkeypatch, name, gateway):
    """Make `gateway` importable as package `name`."""
    module = types.ModuleType(name)
    module.ready = gateway.ready
    module.check = gateway.check
    module.__spec__ = types.SimpleNamespace(name=name)
    monkeypatch.setitem(sys.modules, name, module)
    monkeypatch.setattr(g.importlib.util, "find_spec",
                        lambda n: object() if n == name else None)
    return module


def test_not_installed():
    gw, msg = g.check_gateway_ready("surely_not_an_installed_package_xyz")
    assert gw is None
    assert msg == "AI Validation Gateway is not installed"


def test_ready(monkeypatch):
    module = install(monkeypatch, "fake_gw_ready", FakeGateway())
    gw, msg = g.check_gateway_ready("fake_gw_ready")
    assert msg is None and gw is module


def test_not_ready_with_reason(monkeypatch):
    install(monkeypatch, "fake_gw_nr", FakeGateway(ready_ok=False, ready_reason="API key missing"))
    gw, msg = g.check_gateway_ready("fake_gw_nr")
    assert gw is None
    assert msg == "AI Validation Gateway is not ready: API key missing"


def test_ready_raises(monkeypatch):
    install(monkeypatch, "fake_gw_raise", FakeGateway(ready_raises="settings file not found"))
    gw, msg = g.check_gateway_ready("fake_gw_raise")
    assert gw is None
    assert msg == "AI Validation Gateway is not ready: settings file not found"


def test_installed_but_import_fails(monkeypatch):
    monkeypatch.setattr(g.importlib.util, "find_spec", lambda n: object())

    def broken_import(name):
        raise ImportError("No module named 'anthropic'")

    monkeypatch.setattr(g.importlib, "import_module", broken_import)
    gw, msg = g.check_gateway_ready("whatever")
    assert gw is None
    assert msg == "AI Validation Gateway is not ready: No module named 'anthropic'"


def test_unreadable_ready_answer(monkeypatch):
    fake = FakeGateway()
    fake.ready = lambda: "yes"
    install(monkeypatch, "fake_gw_odd", fake)
    gw, msg = g.check_gateway_ready("fake_gw_odd")
    assert gw is None and msg.startswith("AI Validation Gateway is not ready:")


# --- ai_check (FS 6.8) -----------------------------------------------------

def make_check(gateway, rows=(2, 3, 4)):
    return g.AICheck(g.AIRunState(gateway), "R1", rows)


def test_returns_result_per_row_and_records_sent_rows():
    gw = FakeGateway(verdicts={3: ("failed", "bad"), 4: ("not checked", "timeout")})
    check = make_check(gw)
    out = check([(2, {"A": "x"}), (3, {"A": "y"}), (4, {"A": "z"})], "prompt")
    assert out == {2: ("passed", ""), 3: ("failed", "bad"), 4: ("not checked", "timeout")}
    assert check.sent_rows == {2, 3, 4}
    assert gw.calls == [([(2, {"A": "x"}), (3, {"A": "y"}), (4, {"A": "z"})], "prompt")]


def test_empty_rows_do_not_call_gateway():
    gw = FakeGateway()
    check = make_check(gw)
    assert check([], "prompt") == {}
    assert gw.calls == [] and check.sent_rows == set()


@pytest.mark.parametrize("mode,expected", [
    ("missing",      "missing rows 2"),
    ("extra",        "extra rows 99999"),
    ("duplicate",    "repeated rows 2"),
    ("bad_status",   "status 'maybe' is not valid"),
    ("empty_reason", "'not checked' without a reason"),
    ("raise",        "raised an error: connection reset"),
])
def test_contract_violations(mode, expected):
    check = make_check(FakeGateway(mode=mode))
    with pytest.raises(g.GatewayContractError, match=expected):
        check([(2, {"A": "secret value"}), (3, {"A": "y"})], "prompt")
    assert check.error is not None
    assert "secret value" not in check.error   # no echo of column values


def test_unavailable_flag_kept_once_with_reason(caplog):
    state = g.AIRunState(FakeGateway(verdicts={3: ("not checked", "quota")}, unavailable="quota exhausted"))
    check = g.AICheck(state, "R1", [2, 3])
    out = check([(2, {}), (3, {})], "p")
    assert out[2] == ("passed", "")          # verdicts already received are kept
    assert state.unavailable and state.unavailable_reason == "quota exhausted"
    state.mark_unavailable("something else")  # second report changes nothing
    assert state.unavailable_reason == "quota exhausted"
    msgs = [r.getMessage() for r in caplog.records if "AI unavailable" in r.getMessage()]
    assert msgs == ["AI unavailable for the rest of the run: quota exhausted"]


@pytest.mark.parametrize("rows,match", [
    ("not a list",            "must be a list"),
    ([(2,)],                  "row number, values"),
    ([("2", {})],             "not an integer"),
    ([(True, {})],            "not an integer"),
    ([(7, {})],               "not a data row"),
    ([(2, {}), (2, {})],      "more than once"),
    ([(2, ["x"])],            "dictionary"),
])
def test_bad_rows_from_function(rows, match):
    with pytest.raises(ValueError, match=match):
        make_check(FakeGateway())(rows, "p")


def test_called_twice_is_an_error():
    check = make_check(FakeGateway())
    check([(2, {})], "p")
    with pytest.raises(ValueError, match="once per rule"):
        check([(3, {})], "p")


def test_no_gateway_loaded_is_an_error():
    check = g.AICheck(g.AIRunState(None), "R1", [2])
    with pytest.raises(g.GatewayContractError, match="not loaded"):
        check([(2, {})], "p")


def test_values_are_plain_python():
    gw = FakeGateway()
    make_check(gw)([(2, {
        "nan": float("nan"),
        "np_int": np.int64(5),
        "np_float": np.float64(1.5),
        "ts": pd.Timestamp("2026-01-02 03:04:05"),
        "nat": pd.NaT,
        "d": dt.date(2026, 1, 2),
        "s": "text",
        "none": None,
    })], "p")
    values = gw.calls[0][0][0][1]
    assert values["nan"] is None and values["nat"] is None and values["none"] is None
    assert values["np_int"] == 5 and type(values["np_int"]) is int
    assert type(values["np_float"]) is float
    assert type(values["ts"]) is dt.datetime
    assert values["d"] == dt.date(2026, 1, 2) and values["s"] == "text"
