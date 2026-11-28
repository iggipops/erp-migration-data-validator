from validators.builtin import reference


def run(wb, sheet_factory, config, issues_writer_factory, item_rows, ref_rows,
        ref_sheet="ItemMaster", ref_col="ItemId"):
    sheet_factory(wb, "Stock", [["ItemId"]] + item_rows)
    sheet_factory(wb, ref_sheet, [["ItemId"]] + ref_rows)
    ws = wb["Stock"]
    iw = issues_writer_factory(wb, config)
    rule = {
        "RuleCode": "R1", "RuleName": "Ref check", "Severity": "ERROR", "Color": "RED",
        "ReferenceDataSheet": ref_sheet, "ReferenceDataColumn": ref_col,
    }
    reference.validate(ws, 1, "ItemId", rule, {"issues_writer": iw, "workbook": wb})
    return iw


def test_flags_value_not_in_reference(make_workbook, sheet_factory, fake_config, issues_writer_factory):
    wb = make_workbook()
    iw = run(wb, sheet_factory, fake_config, issues_writer_factory,
              [["A1"], ["A2"]], [["A1"]])
    assert iw.issue_counter == 1


def test_no_issue_when_all_present(make_workbook, sheet_factory, fake_config, issues_writer_factory):
    wb = make_workbook()
    iw = run(wb, sheet_factory, fake_config, issues_writer_factory,
              [["A1"], ["A2"]], [["A1"], ["A2"], ["A3"]])
    assert iw.issue_counter == 0


def test_empty_cells_excluded(make_workbook, sheet_factory, fake_config, issues_writer_factory):
    wb = make_workbook()
    iw = run(wb, sheet_factory, fake_config, issues_writer_factory,
              [[None], ["A1"]], [["A1"]])
    assert iw.issue_counter == 0


def test_case_insensitive_match(make_workbook, sheet_factory, fake_config, issues_writer_factory):
    wb = make_workbook()
    iw = run(wb, sheet_factory, fake_config, issues_writer_factory,
              [["a1"]], [["A1"]])
    assert iw.issue_counter == 0


def test_reference_sheet_and_column_matched_case_insensitively(
    make_workbook, sheet_factory, fake_config, issues_writer_factory
):
    """FS section 9: ReferenceDataSheet/ReferenceDataColumn should resolve
    even if their case differs from the actual sheet/header."""
    wb = make_workbook()
    # Sheet is created as "ItemMaster" with header "ItemId" (normal case),
    # but the rule references it in a completely different case.
    iw = run(wb, sheet_factory, fake_config, issues_writer_factory,
              [["A1"]], [["A1"]], ref_sheet="ItemMaster", ref_col="ItemId")
    assert iw.issue_counter == 0

    # Now re-run with the rule using different case than the actual sheet/header
    wb2 = make_workbook()
    sheet_factory(wb2, "Stock", [["ItemId"], ["A1"]])
    sheet_factory(wb2, "ItemMaster", [["ItemId"], ["A1"]])
    ws2 = wb2["Stock"]
    iw2 = issues_writer_factory(wb2, fake_config)
    rule = {
        "RuleCode": "R1", "RuleName": "Ref check", "Severity": "ERROR", "Color": "RED",
        "ReferenceDataSheet": "itemmaster", "ReferenceDataColumn": "itemid",
    }
    reference.validate(ws2, 1, "ItemId", rule, {"issues_writer": iw2, "workbook": wb2})
    assert iw2.issue_counter == 0


def test_int_whole_float_and_text_match(make_workbook, sheet_factory, fake_config, issues_writer_factory):
    # Audit finding 3 / FS 9: 1001, 1001.0 and "1001" are the same value
    wb = make_workbook()
    iw = run(wb, sheet_factory, fake_config, issues_writer_factory,
             [[1001], [1002.0], ["1003"], [1004.5]], [[1001.0], ["1002"], [1003], [1004]])
    assert iw.issue_counter == 1   # only 1004.5


def test_import_spec_integer_column_as_reference_data(make_workbook, sheet_factory, fake_config,
                                                       issues_writer_factory, tmp_path):
    from importer.importer import Importer
    f = tmp_path / "items.csv"
    f.write_text("ItemId\n1001\n1002.0\n")
    wb = make_workbook()
    Importer(wb, fake_config).import_external_files(
        [{"SequenceNum": 1, "SheetName": "ItemMaster", "FilePath": str(f), "Format": "csv",
          "Active": "Yes", "CSVDelimiter": ",", "CSVEncoding": "utf-8", "OriginalSheetName": ""}],
        [{"ExternalFileSheetName": "ItemMaster", "ColumnName": "ItemId", "TargetType": "integer",
          "Active": "Yes", "DecimalSeparator": "", "ThousandsSeparator": ""}])
    assert type(wb["ItemMaster"].cell(row=2, column=1).value) is int
    sheet_factory(wb, "Stock", [["ItemId"], [1001], [1002]])
    iw = issues_writer_factory(wb, fake_config)
    rule = {"RuleCode": "R1", "RuleName": "Ref check", "Severity": "ERROR", "Color": "RED",
            "ReferenceDataSheet": "ItemMaster", "ReferenceDataColumn": "ItemId"}
    reference.validate(wb["Stock"], 1, "ItemId", rule, {"issues_writer": iw, "workbook": wb})
    assert iw.issue_counter == 0


def test_nan_text_is_checked_like_any_value(make_workbook, sheet_factory, fake_config, issues_writer_factory):
    # Audit finding 4: "Nan"/"NAN" are values, so REFERENCE checks them
    wb = make_workbook()
    iw = run(wb, sheet_factory, fake_config, issues_writer_factory,
             [["Nan"], ["NAN"], ["A1"]], [["A1"], ["nan"]])
    assert iw.issue_counter == 0
    wb2 = make_workbook()
    iw2 = run(wb2, sheet_factory, fake_config, issues_writer_factory,
              [["Nan"], ["NAN"]], [["A1"]])
    assert iw2.issue_counter == 2
