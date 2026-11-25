import pytest

from workbook.excel_utils import sheet_to_dataframe
from functions.custom.ai_itemcategoryfit import ai_itemcategoryfit, check_metadata


def build_workbook(make_workbook, sheet_factory):
    wb = make_workbook()
    sheet_factory(wb, "ItemData", [
        ["CategoryId", "Item Name"],
        ["C1", "Steel Bolt"],       # row 2: matched -> sent to AI
        ["C9", "Mystery Widget"],   # row 3: key not found in CategoryMaster -> skipped
        [None, "No Category Item"],  # row 4: empty key -> skipped
    ])
    sheet_factory(wb, "CategoryMaster", [
        ["CategoryId", "Category Description"],
        ["C1", "Widgets"],
        ["C2", "Fasteners"],
    ])
    return wb


BASE_CFG = {
    "prompt": "Evaluate whether the item name is relevant to the category.",
    "source_sheet": "ItemData",
    "source_key_column": "CategoryId",
    "source_text_column": "Item Name",
    "reference_sheet": "CategoryMaster",
    "reference_key_column": "CategoryId",
    "reference_text_column": "Category Description",
}


class FakeAICheck:
    """Stands in for context["ai_check"]: records calls, answers per row."""

    def __init__(self, answers=None):
        self.answers = answers or {}   # row -> (status, text); default passed
        self.calls = []

    def __call__(self, rows, prompt):
        self.calls.append((rows, prompt))
        return {row: self.answers.get(row, ("passed", "")) for row, _ in rows}


def run(make_workbook, sheet_factory, cfg=None, ai_check=None):
    wb = build_workbook(make_workbook, sheet_factory)
    df = sheet_to_dataframe(wb["ItemData"])
    context = {
        "worksheet_data": df,
        "workbook": wb,
        "technical_config": cfg if cfg is not None else BASE_CFG,
        "row_ids": list(range(2, len(df) + 2)),
        "ai_check": ai_check if ai_check is not None else FakeAICheck(),
    }
    return ai_itemcategoryfit(context)


def test_skipped_rows_pass_and_are_not_sent(make_workbook, sheet_factory):
    check = FakeAICheck()
    results = run(make_workbook, sheet_factory, ai_check=check)
    assert results[1] is True   # CategoryId C9 not in CategoryMaster
    assert results[2] is True   # empty CategoryId
    sent_rows = [row for row, _ in check.calls[0][0]]
    assert sent_rows == [2]


def test_one_call_for_all_rows(make_workbook, sheet_factory):
    """C.4 step 6 / FS 6.8: all rows in one ai_check call, no batches."""
    wb = make_workbook()
    sheet_factory(wb, "ItemData", [
        ["CategoryId", "Item Name"],
        ["C1", "Item A"], ["C1", "Item B"], ["C1", "Item C"],
    ])
    sheet_factory(wb, "CategoryMaster", [["CategoryId", "Category Description"], ["C1", "Widgets"]])
    df = sheet_to_dataframe(wb["ItemData"])
    check = FakeAICheck()
    cfg = dict(BASE_CFG, batch_size=2)   # old key: ignored
    results = ai_itemcategoryfit({
        "worksheet_data": df, "workbook": wb, "technical_config": cfg,
        "row_ids": [2, 3, 4], "ai_check": check,
    })
    assert len(check.calls) == 1
    assert [row for row, _ in check.calls[0][0]] == [2, 3, 4]
    assert results == [True, True, True]


def test_row_values_have_column_names(make_workbook, sheet_factory):
    check = FakeAICheck()
    run(make_workbook, sheet_factory, ai_check=check)
    rows, _ = check.calls[0]
    assert rows == [(2, {"Item Name": "Steel Bolt", "Category Description": "Widgets"})]


def test_prompt_has_full_category_list_never_the_key_column(make_workbook, sheet_factory):
    check = FakeAICheck()
    run(make_workbook, sheet_factory, ai_check=check)
    _, prompt = check.calls[0]
    assert prompt.startswith(BASE_CFG["prompt"])
    assert "- Widgets" in prompt and "- Fasteners" in prompt
    assert "C1" not in prompt and "C2" not in prompt


def test_same_column_name_on_both_sheets_keeps_both_values(make_workbook, sheet_factory):
    wb = make_workbook()
    sheet_factory(wb, "ItemData", [["CategoryId", "Description"], ["C1", "Steel Bolt"]])
    sheet_factory(wb, "CategoryMaster", [["CategoryId", "Description"], ["C1", "Widgets"]])
    cfg = dict(BASE_CFG, source_text_column="Description", reference_text_column="Description")
    check = FakeAICheck()
    ai_itemcategoryfit({
        "worksheet_data": sheet_to_dataframe(wb["ItemData"]), "workbook": wb,
        "technical_config": cfg, "row_ids": [2], "ai_check": check,
    })
    rows, _ = check.calls[0]
    assert rows == [(2, {"Description": "Steel Bolt", "CategoryMaster Description": "Widgets"})]


def test_results_map_to_return_values(make_workbook, sheet_factory):
    """FS 6.8 table: passed -> True, failed -> (False, comment),
    not checked -> (None, reason)."""
    comment = "Item name doesn't match Widgets — closer to Fasteners."
    for answer, expected in [
        (("passed", ""), True),
        (("failed", comment), (False, comment)),
        (("not checked", "timeout"), (None, "timeout")),
    ]:
        results = run(make_workbook, sheet_factory, ai_check=FakeAICheck({2: answer}))
        assert results[0] == expected


def test_nothing_to_check_still_calls_ai_check_with_empty_rows(make_workbook, sheet_factory):
    wb = make_workbook()
    sheet_factory(wb, "ItemData", [["CategoryId", "Item Name"], [None, "x"]])
    sheet_factory(wb, "CategoryMaster", [["CategoryId", "Category Description"], ["C1", "Widgets"]])
    check = FakeAICheck()
    results = ai_itemcategoryfit({
        "worksheet_data": sheet_to_dataframe(wb["ItemData"]), "workbook": wb,
        "technical_config": BASE_CFG, "row_ids": [2], "ai_check": check,
    })
    assert results == [True]
    assert check.calls[0][0] == []


def test_missing_required_param_raises(make_workbook, sheet_factory):
    cfg = dict(BASE_CFG)
    del cfg["prompt"]
    with pytest.raises(ValueError):
        run(make_workbook, sheet_factory, cfg=cfg)


def test_unknown_reference_sheet_raises(make_workbook, sheet_factory):
    cfg = dict(BASE_CFG)
    cfg["reference_sheet"] = "NoSuchSheet"
    with pytest.raises(ValueError):
        run(make_workbook, sheet_factory, cfg=cfg)


def test_missing_ai_check_raises(make_workbook, sheet_factory):
    wb = build_workbook(make_workbook, sheet_factory)
    context = {"worksheet_data": sheet_to_dataframe(wb["ItemData"]), "workbook": wb,
               "technical_config": BASE_CFG}
    with pytest.raises(ValueError, match="ai_check"):
        ai_itemcategoryfit(context)


# --- check_metadata (FS section 2.6.2 / Appendix C.3) ---

def make_config(custom_functions):
    class FakeConfig:
        pass
    c = FakeConfig()
    c.custom_functions = {"ai_itemcategoryfit": custom_functions}
    return c


def test_check_metadata_source_sheet_must_match_sheetname(make_workbook, sheet_factory):
    wb = build_workbook(make_workbook, sheet_factory)
    rule = {"SheetName": "ItemData"}
    cfg = dict(BASE_CFG)
    cfg["source_sheet"] = "SomeOtherSheet"
    errors = check_metadata(rule, wb, make_config(cfg))
    assert any("source_sheet" in e and "SheetName" in e for e in errors)


def test_check_metadata_matching_source_sheet_passes(make_workbook, sheet_factory):
    wb = build_workbook(make_workbook, sheet_factory)
    rule = {"SheetName": "ItemData"}
    errors = check_metadata(rule, wb, make_config(BASE_CFG))
    assert errors == []


def test_check_metadata_missing_reference_sheet(make_workbook, sheet_factory):
    wb = build_workbook(make_workbook, sheet_factory)
    rule = {"SheetName": "ItemData"}
    cfg = dict(BASE_CFG)
    cfg["reference_sheet"] = "NoSuchSheet"
    errors = check_metadata(rule, wb, make_config(cfg))
    assert any("NoSuchSheet" in e for e in errors)


def test_check_metadata_missing_reference_text_column(make_workbook, sheet_factory):
    wb = build_workbook(make_workbook, sheet_factory)
    rule = {"SheetName": "ItemData"}
    cfg = dict(BASE_CFG)
    cfg["reference_text_column"] = "NoSuchColumn"
    errors = check_metadata(rule, wb, make_config(cfg))
    assert any("NoSuchColumn" in e for e in errors)


def test_check_metadata_ignores_old_batch_size(make_workbook, sheet_factory):
    """Appendix C (v2_14): batch_size is gone; an old value is simply ignored."""
    wb = build_workbook(make_workbook, sheet_factory)
    rule = {"SheetName": "ItemData"}
    cfg = dict(BASE_CFG)
    cfg["batch_size"] = 0
    assert check_metadata(rule, wb, make_config(cfg)) == []
