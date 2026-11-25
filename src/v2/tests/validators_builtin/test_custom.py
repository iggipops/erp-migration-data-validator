import pytest
from validators.builtin import custom


def test_delegates_to_registered_function(make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"], ["A2"], ["A1"]])
    ws = wb["Items"]
    iw = issues_writer_factory(wb, fake_config)
    fake_config.custom_functions = {"duplicatemulti": {}}

    # Register a trivial custom function directly for this test
    def fake_fn(context):
        # fail every other row
        return [(i % 2 == 0, "bad" if i % 2 else "") for i in range(len(context["worksheet_data"]))]

    fn_registry.register("fake_fn", fake_fn, source="test")

    rule = {"RuleCode": "R1", "RuleName": "Custom", "Severity": "ERROR", "Color": "RED",
            "CustomFunctionName": "fake_fn"}
    custom.validate(ws, 1, "ItemId", rule, {
        "issues_writer": iw, "fn_registry": fn_registry, "config": fake_config, "workbook": wb,
    })
    assert iw.issue_counter == 1  # only row index 1 (second row) fails


def test_unregistered_function_raises(make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    ws = wb["Items"]
    iw = issues_writer_factory(wb, fake_config)
    rule = {"RuleCode": "R1", "RuleName": "Custom", "Severity": "ERROR", "Color": "RED",
            "CustomFunctionName": "does_not_exist"}
    with pytest.raises(ValueError):
        custom.validate(ws, 1, "ItemId", rule, {
            "issues_writer": iw, "fn_registry": fn_registry, "config": fake_config, "workbook": wb,
        })


def test_bool_return_treated_as_pass_fail(make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"], ["A2"]])
    ws = wb["Items"]
    iw = issues_writer_factory(wb, fake_config)

    def fake_fn(context):
        return [True, False]

    fn_registry.register("fake_fn2", fake_fn, source="test")
    rule = {"RuleCode": "R1", "RuleName": "Custom", "Severity": "ERROR", "Color": "RED",
            "CustomFunctionName": "fake_fn2"}
    custom.validate(ws, 1, "ItemId", rule, {
        "issues_writer": iw, "fn_registry": fn_registry, "config": fake_config, "workbook": wb,
    })
    assert iw.issue_counter == 1


# --- FS v2_11_r0 ---

def test_wrong_length_result_fails_rule_without_issues(
    make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry
):
    """FS 7.2.2 / 8.9.2: a result list of the wrong length fails the rule.
    Before, issues were written for the rows the list covered and the rest
    were silently left unchecked."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"], ["A2"], ["A3"]])
    ws = wb["Items"]
    iw = issues_writer_factory(wb, fake_config)

    fn_registry.register("short_fn", lambda ctx: [False], source="test")
    rule = {"RuleCode": "R1", "RuleName": "Custom", "Severity": "ERROR", "Color": "RED",
            "CustomFunctionName": "short_fn"}
    with pytest.raises(ValueError, match="3 element"):
        custom.validate(ws, 1, "ItemId", rule, {
            "issues_writer": iw, "fn_registry": fn_registry, "config": fake_config, "workbook": wb,
        })
    assert iw.issue_counter == 0


def test_named_columns_include_config_spelling(
    make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry
):
    """FS 7.2.3: every column under its real name, plus the spelling used in
    technical_config, so a case-insensitive lookup by config name works."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId", "WhsId"], ["A1", "W1"]])
    ws = wb["Items"]
    iw = issues_writer_factory(wb, fake_config)
    fake_config.custom_functions = {"cols_fn": {"columns": ["itemid"]}}
    seen = {}

    def cols_fn(ctx):
        seen["named"] = ctx["named_columns"]
        return [True]

    fn_registry.register("cols_fn", cols_fn, source="test")
    rule = {"RuleCode": "R1", "RuleName": "Custom", "Severity": "ERROR", "Color": "RED",
            "CustomFunctionName": "cols_fn"}
    custom.validate(ws, 1, "ItemId", rule, {
        "issues_writer": iw, "fn_registry": fn_registry, "config": fake_config, "workbook": wb,
    })
    assert seen["named"]["ItemId"] == ["A1"]
    assert seen["named"]["WhsId"] == ["W1"]
    assert seen["named"]["itemid"] == ["A1"]


@pytest.mark.parametrize("bad", [None, (None, "no verdict")])
def test_none_result_fails_rule_and_records_nothing(
    bad, make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry
):
    """FS 7.2.2 / 8.8.2 (v2_14_r2): None is allowed only from AI functions.
    Before, a CUSTOM None was silently treated as False."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"], ["A2"]])
    ws = wb["Items"]
    iw = issues_writer_factory(wb, fake_config)
    fn_registry.register("none_fn", lambda ctx: [(False, "x"), bad], source="test")
    rule = {"RuleCode": "R1", "RuleName": "Custom", "Severity": "ERROR", "Color": "RED",
            "CustomFunctionName": "none_fn"}
    with pytest.raises(ValueError, match="None is allowed only from AI"):
        custom.validate(ws, 1, "ItemId", rule, {
            "issues_writer": iw, "fn_registry": fn_registry, "config": fake_config, "workbook": wb,
        })
    assert iw.issue_counter == 0


def test_custom_function_gets_no_ai_check(
    make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry
):
    """FS 7.2.3: ai_check is for AI validation functions only."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    seen = {}

    def fn(ctx):
        seen["has"] = "ai_check" in ctx
        return [True]

    fn_registry.register("plain_fn", fn, source="test")
    rule = {"RuleCode": "R1", "RuleName": "Custom", "Severity": "ERROR", "Color": "RED",
            "CustomFunctionName": "plain_fn"}
    custom.validate(wb["Items"], 1, "ItemId", rule, {
        "issues_writer": issues_writer_factory(wb, fake_config), "fn_registry": fn_registry,
        "config": fake_config, "workbook": wb,
    })
    assert seen["has"] is False

