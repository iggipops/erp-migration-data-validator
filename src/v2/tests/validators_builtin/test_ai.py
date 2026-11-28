"""
AI ValidationType dispatcher (FS 6.8): status from rows sent to the AI,
Not-checked issues, contract enforcement. Uses a fake gateway.
"""
import pytest

from utils.ai_gateway import AIRulePartialError, AIRunState
from validators.builtin import ai
from fake_gateway import FakeGateway


def ai_ctx(wb, config, iw, fn_registry, gateway):
    return {"issues_writer": iw, "fn_registry": fn_registry, "config": config,
            "workbook": wb, "ai_state": AIRunState(gateway)}


def base_rule(**overrides):
    rule = {"RuleCode": "R1", "RuleName": "AI check", "Severity": "WARNING", "Color": "YELLOW",
            "CustomFunctionName": "fake_ai_fn"}
    rule.update(overrides)
    return rule


def sending_fn(rows_to_send=None, mapping=True):
    """An AI function that sends the given rows (default: all) and maps the
    answer per the FS 6.8 table. Rows not sent return True."""
    def fn(context):
        ids = context["row_ids"]
        send = ids if rows_to_send is None else rows_to_send
        answer = context["ai_check"]([(r, {"ItemId": "x"}) for r in send], "prompt")
        out = []
        for r in ids:
            if r not in answer:
                out.append(True)
                continue
            status, text = answer[r]
            out.append(True if status == "passed"
                       else (False, text) if status == "failed" else (None, text))
        return out
    return fn


def setup(make_workbook, sheet_factory, fake_config, issues_writer_factory, n=3):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"]] + [[f"A{i}"] for i in range(1, n + 1)])
    iw = issues_writer_factory(wb, fake_config)
    return wb, wb["Items"], iw


def issues(wb):
    ws = wb["Issues"]
    return [[c.value for c in r] for r in ws.iter_rows(min_row=2)]


def test_executed_when_every_sent_row_has_verdict(make_workbook, sheet_factory, fake_config,
                                                    issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory)
    gw = FakeGateway(verdicts={3: ("failed", "bad fit")})
    fn_registry.register("fake_ai_fn", sending_fn(), source="test")
    ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, gw))
    assert iw.issue_counter == 1
    assert issues(wb)[0][3] == 3 and issues(wb)[0][8] == "bad fit"
    assert len(gw.calls) == 1


def test_partial_records_not_checked_rows_as_issues(make_workbook, sheet_factory, fake_config,
                                                     issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory)
    gw = FakeGateway(verdicts={3: ("failed", "bad fit"), 4: ("not checked", "timeout")})
    fn_registry.register("fake_ai_fn", sending_fn(), source="test")
    with pytest.raises(AIRulePartialError) as exc:
        ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, gw))
    assert exc.value.rows_unchecked == 1
    rows = issues(wb)
    assert [(r[3], r[7], r[8]) for r in rows] == [
        (3, "WARNING", "bad fit"),
        (4, "WARNING", "Not checked: timeout"),
    ]
    assert ws.cell(row=4, column=1).fill.start_color.rgb.endswith("FFFF00")


def test_plain_none_reason_is_no_reason_given(make_workbook, sheet_factory, fake_config,
                                               issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory, n=2)

    def fn(context):
        context["ai_check"]([(2, {"a": 1}), (3, {"a": 2})], "p")
        return [True, None]

    fn_registry.register("fake_ai_fn", fn, source="test")
    with pytest.raises(AIRulePartialError):
        ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway()))
    assert issues(wb)[0][8] == "Not checked: no reason given"


def test_failed_when_all_sent_rows_not_checked_even_if_skipped_rows_exist(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry):
    """FS 6.8 (v2_14_r2): status counts only rows sent; rows skipped on
    purpose do not make it partial."""
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory)
    gw = FakeGateway(verdicts={2: ("not checked", "timeout")})
    fn_registry.register("fake_ai_fn", sending_fn(rows_to_send=[2]), source="test")
    with pytest.raises(Exception) as exc:
        ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, gw))
    assert not isinstance(exc.value, AIRulePartialError)
    assert iw.issue_counter == 0


def test_executed_when_nothing_sent_and_gateway_not_called(make_workbook, sheet_factory, fake_config,
                                                             issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory)
    gw = FakeGateway()
    fn_registry.register("fake_ai_fn", sending_fn(rows_to_send=[]), source="test")
    ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, gw))
    assert gw.calls == []
    assert iw.issue_counter == 0


def test_none_for_row_not_sent_fails_rule(make_workbook, sheet_factory, fake_config,
                                          issues_writer_factory, fn_registry):
    """FS 7.2.2: None only for a row that was sent to the AI."""
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory)

    def fn(context):
        context["ai_check"]([(2, {"a": 1})], "p")
        return [(False, "x"), True, None]   # row 4 was not sent

    fn_registry.register("fake_ai_fn", fn, source="test")
    with pytest.raises(ValueError, match="not sent"):
        ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway()))
    assert iw.issue_counter == 0


@pytest.mark.parametrize("mode", ["missing", "extra", "duplicate", "bad_status", "empty_reason", "raise"])
def test_broken_gateway_fails_rule(mode, make_workbook, sheet_factory, fake_config,
                                   issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory)
    fn_registry.register("fake_ai_fn", sending_fn(), source="test")
    with pytest.raises(Exception) as exc:
        ai.validate(ws, 1, "ItemId", base_rule(),
                    ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway(mode=mode)))
    assert not isinstance(exc.value, AIRulePartialError)
    assert iw.issue_counter == 0


def test_broken_gateway_fails_rule_even_if_function_swallows_error(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory)

    def fn(context):
        try:
            context["ai_check"]([(2, {"a": 1})], "p")
        except Exception:
            pass
        return [True, True, True]

    fn_registry.register("fake_ai_fn", fn, source="test")
    with pytest.raises(RuntimeError, match="missing rows 2"):
        ai.validate(ws, 1, "ItemId", base_rule(),
                    ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway(mode="missing")))


def test_second_ai_check_call_fails_rule(make_workbook, sheet_factory, fake_config,
                                         issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory)

    def fn(context):
        context["ai_check"]([(2, {"a": 1})], "p")
        context["ai_check"]([(3, {"a": 1})], "p")
        return [True, True, True]

    fn_registry.register("fake_ai_fn", fn, source="test")
    with pytest.raises(ValueError, match="once per rule"):
        ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway()))


def test_unregistered_function_raises(make_workbook, sheet_factory, fake_config,
                                      issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory)
    with pytest.raises(ValueError):
        ai.validate(ws, 1, "ItemId", base_rule(CustomFunctionName="does_not_exist"),
                    ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway()))


def test_wrong_length_result_fails_rule(make_workbook, sheet_factory, fake_config,
                                        issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory, n=2)
    fn_registry.register("fake_ai_fn", lambda ctx: [(False, "bad")], source="test")
    with pytest.raises(ValueError, match="2 element"):
        ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway()))
    assert iw.issue_counter == 0


def test_ai_check_is_only_in_ai_context(make_workbook, sheet_factory, fake_config,
                                        issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory, n=1)
    seen = {}

    def fn(context):
        seen["has"] = callable(context.get("ai_check"))
        return [True]

    fn_registry.register("fake_ai_fn", fn, source="test")
    ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway()))
    assert seen["has"] is True


# --- Strict result values (FS 7.2.2; audit finding 8) ---

@pytest.mark.parametrize("bad", ["False", 0, (False, "msg", "extra"), (None, "r", "x")])
def test_bad_result_value_fails_ai_rule(bad, make_workbook, sheet_factory, fake_config,
                                        issues_writer_factory, fn_registry):
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory, n=2)
    fn_registry.register("fake_ai_fn", lambda ctx: [True, bad], source="test")
    with pytest.raises(ValueError, match="row 3"):
        ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway()))
    assert iw.issue_counter == 0


def test_numpy_bool_is_accepted_by_ai(make_workbook, sheet_factory, fake_config,
                                      issues_writer_factory, fn_registry):
    import numpy as np
    wb, ws, iw = setup(make_workbook, sheet_factory, fake_config, issues_writer_factory, n=2)
    fn_registry.register("fake_ai_fn", lambda ctx: [np.bool_(True), (np.bool_(False), "c")], source="test")
    ai.validate(ws, 1, "ItemId", base_rule(), ai_ctx(wb, fake_config, iw, fn_registry, FakeGateway()))
    assert iw.issue_counter == 1
