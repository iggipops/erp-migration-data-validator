from engine.validation_engine import ValidationEngine
from fake_gateway import FakeGateway
from utils.ai_gateway import AIRunState


def make_rule(**overrides):
    rule = {
        "SequenceNum": 1, "RuleCode": "R1", "RuleName": "Rule",
        "SheetName": "Items", "ColumnName": "ItemId",
        "ValidationType": "EMPTY", "Severity": "ERROR", "Color": "RED",
        "Active": "Yes", "ReferenceDataSheet": "", "ReferenceDataColumn": "",
        "CustomFunctionName": "",
    }
    rule.update(overrides)
    return rule


def test_executes_active_rule_and_records_issues(make_workbook, sheet_factory, fake_config,
                                                   issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId", "Other"], ["A1", "x"], [None, "x"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    stats = engine.execute([make_rule()])
    assert stats[0]["status"] == "executed"
    assert stats[0]["issue_count"] == 1


def test_inactive_rule_skipped(make_workbook, sheet_factory, fake_config,
                                issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId", "Other"], [None, "x"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    stats = engine.execute([make_rule(Active="No")])
    assert stats == []


def test_rules_executed_in_sequencenum_order(make_workbook, sheet_factory, fake_config,
                                              issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rules = [make_rule(SequenceNum=2, RuleCode="R2"), make_rule(SequenceNum=1, RuleCode="R1")]
    stats = engine.execute(rules)
    assert [s["RuleCode"] for s in stats] == ["R1", "R2"]


def test_sheet_and_column_resolved_case_insensitively(make_workbook, sheet_factory, fake_config,
                                                        issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId", "Other"], [None, "x"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rule = make_rule(SheetName="items", ColumnName="itemid")
    stats = engine.execute([rule])
    assert stats[0]["status"] == "executed"
    assert stats[0]["issue_count"] == 1


def test_unknown_sheet_marks_rule_failed_not_crash(make_workbook, sheet_factory, fake_config,
                                                     issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    stats = engine.execute([make_rule(SheetName="NoSuchSheet")])
    assert stats[0]["status"] == "failed"


def test_rule_depending_on_failed_import_is_skipped_not_failed(make_workbook, sheet_factory, fake_config,
                                                                 issues_writer_factory, fn_registry, vtype_registry):
    """A rule whose SheetName failed to import must be reported distinctly
    as 'skipped' — not folded into 'failed', which would look like the
    rule itself has a real problem (FS 8.5.4)."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    stats = engine.execute([make_rule(SheetName="Stock")], failed_sheets={"Stock"})
    assert stats[0]["status"] == "skipped"


def test_reference_rule_depending_on_failed_reference_sheet_is_skipped_not_failed(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry, vtype_registry):
    """A REFERENCE rule whose own SheetName imported fine, but whose
    ReferenceDataSheet failed to import, must be reported as 'skipped' —
    not dispatched to the REFERENCE validator (which would error trying to
    open the missing sheet) and not folded into a generic 'failed' status."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rule = make_rule(
        ValidationType="REFERENCE", ReferenceDataSheet="Stock", ReferenceDataColumn="Qty",
    )
    stats = engine.execute([rule], failed_sheets={"Stock"})
    assert stats[0]["status"] == "skipped"


def ai_fn_sending_all(context):
    """AI function: sends every row, maps the answer per FS 6.8."""
    answer = context["ai_check"]([(r, {"ItemId": "x"}) for r in context["row_ids"]], "p")
    return [True if s == "passed" else (False, t) if s == "failed" else (None, t)
            for s, t in (answer[r] for r in context["row_ids"])]


def ai_engine(wb, fake_config, fn_registry, vtype_registry, iw, gateway):
    fn_registry.register("fake_ai_fn", ai_fn_sending_all, source="test")
    return ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw,
                            ai_state=AIRunState(gateway))


def test_ai_rule_partial_status_when_some_rows_not_checked(make_workbook, sheet_factory, fake_config,
                                                           issues_writer_factory, fn_registry, vtype_registry):
    """FS 6.8: some sent rows got no verdict -> partial; issues for the
    failed row and for the not-checked row."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"], ["A2"], ["A3"]])
    iw = issues_writer_factory(wb, fake_config)
    gw = FakeGateway(verdicts={3: ("failed", "mismatch"), 4: ("not checked", "timeout")})
    engine = ai_engine(wb, fake_config, fn_registry, vtype_registry, iw, gw)
    stats = engine.execute([make_rule(ValidationType="AI", CustomFunctionName="fake_ai_fn")])
    assert stats[0]["status"] == "partial"
    assert stats[0]["issue_count"] == 2
    assert stats[0]["rows_unchecked"] == 1


def test_ai_rule_failed_status_when_no_sent_row_checked(make_workbook, sheet_factory, fake_config,
                                                        issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"], ["A2"]])
    iw = issues_writer_factory(wb, fake_config)
    gw = FakeGateway(verdicts={2: ("not checked", "x"), 3: ("not checked", "y")})
    engine = ai_engine(wb, fake_config, fn_registry, vtype_registry, iw, gw)
    stats = engine.execute([make_rule(ValidationType="AI", CustomFunctionName="fake_ai_fn")])
    assert stats[0]["status"] == "failed"
    assert stats[0]["issue_count"] == 0


def test_ai_rule_executed_status_when_all_rows_checked(make_workbook, sheet_factory, fake_config,
                                                       issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"], ["A2"]])
    iw = issues_writer_factory(wb, fake_config)
    gw = FakeGateway(verdicts={3: ("failed", "bad")})
    engine = ai_engine(wb, fake_config, fn_registry, vtype_registry, iw, gw)
    stats = engine.execute([make_rule(ValidationType="AI", CustomFunctionName="fake_ai_fn")])
    assert stats[0]["status"] == "executed"
    assert stats[0]["issue_count"] == 1
    assert stats[0]["rows_unchecked"] == 0


def test_ai_unavailable_fails_later_ai_rules_without_calling_them(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry, vtype_registry):
    """FS 6.8: the rule running when the flag comes keeps its verdicts
    (partial); every later AI rule is failed without calling its function;
    non-AI rules still run."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId", "Other"], ["A1", "x"], ["A2", "x"]])
    iw = issues_writer_factory(wb, fake_config)
    gw = FakeGateway(verdicts={3: ("not checked", "quota exhausted")}, unavailable="quota exhausted")
    engine = ai_engine(wb, fake_config, fn_registry, vtype_registry, iw, gw)
    rules = [
        make_rule(SequenceNum=1, RuleCode="AI1", RuleName="a1", ValidationType="AI", CustomFunctionName="fake_ai_fn"),
        make_rule(SequenceNum=2, RuleCode="AI2", RuleName="a2", ValidationType="AI", CustomFunctionName="fake_ai_fn"),
        make_rule(SequenceNum=3, RuleCode="E1", RuleName="e1", ValidationType="EMPTY"),
    ]
    stats = engine.execute(rules)
    assert [s["status"] for s in stats] == ["partial", "failed", "executed"]
    assert len(gw.calls) == 1


def test_ai_rule_skipped_when_reference_data_sheet_failed_to_import(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry, vtype_registry):
    """FS 6.8 / 8.5.4: ReferenceDataSheet is the AI rule's opt-in
    failed-import protection."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    iw = issues_writer_factory(wb, fake_config)
    gw = FakeGateway()
    engine = ai_engine(wb, fake_config, fn_registry, vtype_registry, iw, gw)
    rule = make_rule(ValidationType="AI", CustomFunctionName="fake_ai_fn", ReferenceDataSheet="Cats")
    stats = engine.execute([rule], failed_sheets={"Cats"})
    assert stats[0]["status"] == "skipped"
    assert gw.calls == []


def test_rule_depending_on_failed_enrichment_column_is_skipped(make_workbook, sheet_factory, fake_config,
                                                                  issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rule = make_rule(SheetName="Items", ColumnName="ItemId")
    stats = engine.execute([rule], failed_enrichment_columns={("items", "itemid")})
    assert stats[0]["status"] == "skipped"


def test_rule_depending_on_failed_enrichment_column_matched_case_insensitively(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rule = make_rule(SheetName="ITEMS", ColumnName="itemID")
    stats = engine.execute([rule], failed_enrichment_columns={("items", "itemid")})
    assert stats[0]["status"] == "skipped"


def test_rule_same_column_name_different_sheet_is_not_skipped(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry, vtype_registry):
    """Regression: the failed-enrichment dependency skip must be scoped per
    worksheet — a column name that only collides with a failed enrichment's
    TargetColumn on a *different* sheet must not cause a false-positive skip."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId", "Other"], [None, "x"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rule = make_rule(SheetName="Items", ColumnName="ItemId")
    # "ItemId" failed on sheet "Other", not on this rule's own sheet "Items"
    stats = engine.execute([rule], failed_enrichment_columns={("other", "itemid")})
    assert stats[0]["status"] == "executed"
    assert stats[0]["issue_count"] == 1


def test_reference_rule_dependency_scoped_to_reference_data_sheet(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    sheet_factory(wb, "CategoryMaster", [["CategoryId"], ["C1"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rule = make_rule(
        ValidationType="REFERENCE", ColumnName="ItemId",
        ReferenceDataSheet="CategoryMaster", ReferenceDataColumn="CategoryId",
    )
    stats = engine.execute([rule], failed_enrichment_columns={("categorymaster", "categoryid")})
    assert stats[0]["status"] == "skipped"


def test_duplicate2_rule_dependency_scoped_to_own_sheet(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry, vtype_registry):
    """DUPLICATE2's ReferenceDataColumn is a second column on the *same*
    sheet (FS 6.4), not on ReferenceDataSheet — the dependency check must
    scope to the rule's own SheetName, not to an unrelated sheet of the
    same column name."""
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId", "WarehouseId"], ["A1", "W1"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rule = make_rule(
        ValidationType="DUPLICATE2", ColumnName="ItemId", ReferenceDataColumn="WarehouseId",
    )
    stats = engine.execute([rule], failed_enrichment_columns={("items", "warehouseid")})
    assert stats[0]["status"] == "skipped"


def test_unrelated_rule_still_executes_when_other_sheet_failed(make_workbook, sheet_factory, fake_config,
                                                                 issues_writer_factory, fn_registry, vtype_registry):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId", "Other"], [None, "x"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rules = [
        make_rule(RuleCode="R1", SheetName="Stock", ColumnName="Qty"),
        make_rule(RuleCode="R2", SheetName="Items", ColumnName="ItemId"),
    ]
    stats = engine.execute(rules, failed_sheets={"Stock"})
    by_code = {s["RuleCode"]: s for s in stats}
    assert by_code["R1"]["status"] == "skipped"
    assert by_code["R2"]["status"] == "executed"
    assert by_code["R2"]["issue_count"] == 1


def test_bad_sequence_num_does_not_crash_the_sort(make_workbook, sheet_factory, fake_config,
                                                  issues_writer_factory, fn_registry, vtype_registry):
    # Audit finding 2: a rule on a failed sheet with an empty SequenceNum is
    # not reported by metadata validation; sorting must not raise on it.
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    iw = issues_writer_factory(wb, fake_config)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    rules = [make_rule(SheetName="Stock", SequenceNum=None, RuleCode="R0"),
             make_rule(SequenceNum=2, RuleCode="R2")]
    stats = engine.execute(rules, failed_sheets={"Stock"})
    assert {s["RuleCode"]: s["status"] for s in stats} == {"R2": "executed", "R0": "skipped"}


def test_rule_that_raises_half_way_leaves_no_issues_and_no_fills(
        make_workbook, sheet_factory, fake_config, issues_writer_factory, fn_registry, vtype_registry):
    # Audit finding 5 / FS 8.8.2
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId", "Other"], [None, "x"], ["A1", "x"]])
    iw = issues_writer_factory(wb, fake_config)
    empty_fn = vtype_registry.get_validate_fn("EMPTY")

    def half_way(sheet, col_idx, col_name, rule, context):
        empty_fn(sheet, col_idx, col_name, rule, context)   # records row 2
        raise TypeError("boom")
    vtype_registry.register("EMPTY", half_way)
    engine = ValidationEngine(wb, fake_config, fn_registry, vtype_registry, iw)
    stats = engine.execute([make_rule()])
    assert stats[0]["status"] == "failed"
    assert stats[0]["issue_count"] == 0
    assert wb["Issues"].max_row == 1
    assert wb["Items"].cell(row=2, column=1).fill.fill_type is None
    assert iw.issue_counter == 0
