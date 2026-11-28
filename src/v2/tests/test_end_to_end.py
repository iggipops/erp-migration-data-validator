import sys
import yaml
from openpyxl import Workbook, load_workbook

import erp_migration_data_validator
import types

import utils.ai_gateway as ai_gateway
from fake_gateway import FakeGateway


def build_input_workbook(path):
    wb = Workbook()
    wb.remove(wb.active)

    items = wb.create_sheet("Items")
    items.append(["ItemId", "Qty"])
    items.append(["A1", 5])
    items.append(["A1", 5])   # duplicate ItemId -> should trigger DUPLICATE
    items.append([None, 3])   # empty ItemId -> should trigger EMPTY

    vr = wb.create_sheet("ValidationRules")
    vr.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "ColumnName",
               "ValidationType", "Severity", "Color", "Active",
               "ReferenceDataSheet", "ReferenceDataColumn", "CustomFunctionName"])
    vr.append([1, "R1", "No duplicates", "Items", "ItemId", "DUPLICATE", "ERROR", "RED", "Yes", "", "", ""])
    vr.append([2, "R2", "Not empty", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""])

    er = wb.create_sheet("EnrichmentRules")
    er.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "TargetColumn",
               "CustomFunctionName", "FunctionArguments", "Active", "Color"])
    er.append([1, "E1", "Row number", "Items", "RowNum", "counter", "", "Yes", ""])

    wb.save(path)


def test_full_pipeline_end_to_end(tmp_path, monkeypatch):
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    log_file    = tmp_path / "run.log"
    custom_dir  = tmp_path / "custom_functions"
    custom_dir.mkdir()

    build_input_workbook(input_file)

    config_data = {
        "input_file": str(input_file),
        "output_file": str(output_file),
        "log_file": str(log_file),
        "custom_functions_directory": str(custom_dir),
    }
    config_path = tmp_path / "config.yaml"
    config_path.write_text(yaml.safe_dump(config_data))

    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    exit_code = erp_migration_data_validator.main()

    assert exit_code == 0
    assert output_file.exists()

    result_wb = load_workbook(str(output_file))
    assert "Issues" in result_wb.sheetnames
    assert "Summary" in result_wb.sheetnames

    # Enrichment created the new column
    items = result_wb["Items"]
    header_row = [c.value for c in items[1]]
    assert "RowNum" in header_row

    # Both duplicate ItemId rows AND the empty ItemId row should be flagged
    issues = result_wb["Issues"]
    rule_codes = [
        issues.cell(row=r, column=6).value
        for r in range(2, issues.max_row + 1)
    ]
    assert rule_codes.count("R1") == 2   # both A1 rows
    assert rule_codes.count("R2") == 1   # the empty-ItemId row


def test_pipeline_fails_cleanly_on_bad_config(tmp_path, monkeypatch):
    config_path = tmp_path / "config.yaml"
    config_path.write_text(yaml.safe_dump({"input_file": "", "output_file": "", "log_file": "", "custom_functions_directory": ""}))

    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    exit_code = erp_migration_data_validator.main()
    assert exit_code == 1


def build_input_workbook_with_failed_import(path, external_csv_path):
    """
    Workbook with one ExternalFiles rule whose target SheetName ("Bad/Sheet")
    contains a character openpyxl rejects as a sheet title — this makes the
    file itself load fine (so FS 8.2 preflight passes) but fails when the
    Importer tries to create the destination worksheet at Step 5, which is
    a realistic import-time-only failure (preflight doesn't validate
    SheetName's Excel-safety, only emptiness/uniqueness/collision).

    One ValidationRules row targets the sheet that will fail to import;
    an unrelated row targets "Items", which must still run normally.
    """
    wb = Workbook()
    wb.remove(wb.active)

    items = wb.create_sheet("Items")
    items.append(["ItemId", "Qty"])
    items.append(["A1", 5])
    items.append([None, 3])  # empty ItemId -> should trigger EMPTY
    # (a second non-empty column keeps this row from being dropped as a
    # blank trailing row when openpyxl saves/reloads the workbook)

    ef = wb.create_sheet("ExternalFiles")
    ef.append(["SequenceNum", "SheetName", "FilePath", "Format", "Active",
               "OriginalSheetName", "CSVDelimiter", "CSVEncoding"])
    ef.append([1, "Bad/Sheet", str(external_csv_path), "csv", "Yes", "", ",", "utf-8"])

    vr = wb.create_sheet("ValidationRules")
    vr.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "ColumnName",
               "ValidationType", "Severity", "Color", "Active",
               "ReferenceDataSheet", "ReferenceDataColumn", "CustomFunctionName"])
    vr.append([1, "R1", "Not empty", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""])
    vr.append([2, "R2", "Stock check", "Bad/Sheet", "Qty", "EMPTY", "ERROR", "RED", "Yes", "", "", ""])

    er = wb.create_sheet("EnrichmentRules")
    er.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "TargetColumn",
               "CustomFunctionName", "FunctionArguments", "Active", "Color"])

    wb.save(path)


def test_one_failed_import_does_not_kill_the_whole_run(tmp_path, monkeypatch):
    """Regression for FS 8.5.4: one bad external file import used to make
    MetadataValidator raise a hard error for every rule referencing that
    SheetName, terminating the ENTIRE run — including unrelated rules on
    other sheets. Now only the dependent rule is skipped."""
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    log_file    = tmp_path / "run.log"
    custom_dir  = tmp_path / "custom_functions"
    custom_dir.mkdir()

    external_csv = tmp_path / "stock.csv"
    external_csv.write_text("Qty\n5\n")

    build_input_workbook_with_failed_import(input_file, external_csv)

    config_data = {
        "input_file": str(input_file),
        "output_file": str(output_file),
        "log_file": str(log_file),
        "custom_functions_directory": str(custom_dir),
    }
    config_path = tmp_path / "config.yaml"
    config_path.write_text(yaml.safe_dump(config_data))

    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    exit_code = erp_migration_data_validator.main()

    # The whole run must NOT be killed by one bad import.
    assert exit_code == 0
    assert output_file.exists()

    result_wb = load_workbook(str(output_file))

    # The unrelated rule on "Items" still ran and produced the correct result.
    issues = result_wb["Issues"]
    rule_codes = [
        issues.cell(row=r, column=6).value
        for r in range(2, issues.max_row + 1)
    ]
    assert rule_codes.count("R1") == 1
    assert "R2" not in rule_codes  # R2 depends on the failed sheet — skipped, never dispatched

    # Summary worksheet distinguishes the failed import and the skipped
    # dependent rule from a genuine runtime failure.
    summary_values = [
        c.value for row in result_wb["Summary"].iter_rows() for c in row if c.value is not None
    ]
    assert any("failed" in str(v) for v in summary_values)
    assert any("skipped" in str(v) for v in summary_values)


def build_input_workbook_with_reference_and_sheetname_dependency(path, external_csv_path):
    """
    Same failed-import trick as build_input_workbook_with_failed_import, but
    exercises BOTH ways a ValidationRules row can depend on a failed sheet:

      R1 — unrelated, on the healthy "Items" sheet — must execute normally.
      R2 — depends on the failed sheet via SheetName — must be skipped.
      R3 — SheetName is the healthy "Items" sheet, but it's a REFERENCE rule
           whose ReferenceDataSheet is the failed sheet — must also be
           skipped, not raise a metadata error and not fall through to a
           runtime failure at Step 8.
    """
    wb = Workbook()
    wb.remove(wb.active)

    items = wb.create_sheet("Items")
    items.append(["ItemId", "Qty"])
    items.append(["A1", 5])
    items.append([None, 3])  # empty ItemId -> should trigger EMPTY (R1)

    ef = wb.create_sheet("ExternalFiles")
    ef.append(["SequenceNum", "SheetName", "FilePath", "Format", "Active",
               "OriginalSheetName", "CSVDelimiter", "CSVEncoding"])
    ef.append([1, "Bad/Sheet", str(external_csv_path), "csv", "Yes", "", ",", "utf-8"])

    vr = wb.create_sheet("ValidationRules")
    vr.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "ColumnName",
               "ValidationType", "Severity", "Color", "Active",
               "ReferenceDataSheet", "ReferenceDataColumn", "CustomFunctionName"])
    vr.append([1, "R1", "Not empty", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""])
    vr.append([2, "R2", "Stock check", "Bad/Sheet", "Qty", "EMPTY", "ERROR", "RED", "Yes", "", "", ""])
    vr.append([3, "R3", "Item in stock", "Items", "ItemId", "REFERENCE", "ERROR", "RED", "Yes",
               "Bad/Sheet", "Qty", ""])

    er = wb.create_sheet("EnrichmentRules")
    er.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "TargetColumn",
               "CustomFunctionName", "FunctionArguments", "Active", "Color"])

    wb.save(path)


def test_reference_data_sheet_dependency_isolated_same_as_sheetname_dependency(tmp_path, monkeypatch):
    """
    Follow-up to FS 8.5.4 / test_one_failed_import_does_not_kill_the_whole_run:
    a ValidationRules row can depend on a failed import via SheetName OR via
    ReferenceDataSheet (REFERENCE type). Both must be isolated the same way —
    Step 6 must pass cleanly (zero metadata errors) and Step 8 must skip both
    rows individually — so the whole run still completes normally and the
    unrelated rule produces its normal, correct result.
    """
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    log_file    = tmp_path / "run.log"
    custom_dir  = tmp_path / "custom_functions"
    custom_dir.mkdir()

    external_csv = tmp_path / "stock.csv"
    external_csv.write_text("Qty\n5\n")

    build_input_workbook_with_reference_and_sheetname_dependency(input_file, external_csv)

    config_data = {
        "input_file": str(input_file),
        "output_file": str(output_file),
        "log_file": str(log_file),
        "custom_functions_directory": str(custom_dir),
    }
    config_path = tmp_path / "config.yaml"
    config_path.write_text(yaml.safe_dump(config_data))

    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    exit_code = erp_migration_data_validator.main()

    # The run must complete normally — NOT terminated at Step 6.
    assert exit_code == 0
    assert output_file.exists()

    result_wb = load_workbook(str(output_file))

    # R1 (unrelated, on the healthy "Items" sheet) produced its real result;
    # neither dependent rule was ever dispatched.
    issues = result_wb["Issues"]
    rule_codes = [
        issues.cell(row=r, column=6).value
        for r in range(2, issues.max_row + 1)
    ]
    assert rule_codes.count("R1") == 1
    assert "R2" not in rule_codes
    assert "R3" not in rule_codes

    # Summary's Validation Rules Statistics table (written via the normal
    # write() path, since the run completed) shows the correct status per
    # rule: both dependent rules "skipped", the unrelated rule "executed".
    ws = result_wb["Summary"]

    def status_for(rule_code):
        for row in ws.iter_rows():
            if row[1].value == rule_code:
                return row[5].value
        return None

    assert status_for("R1") == "executed"
    assert status_for("R2") == "skipped"
    assert status_for("R3") == "skipped"


def test_step6_metadata_failure_still_writes_summary_and_saves_output(tmp_path, monkeypatch):
    """FS 8.6: on a Step 6 metadata error, the output workbook (already
    copied at Step 3) must be saved with a Summary worksheet explaining
    the failure — not left as an unlabeled copy."""
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    log_file    = tmp_path / "run.log"
    custom_dir  = tmp_path / "custom_functions"
    custom_dir.mkdir()

    wb = Workbook()
    wb.remove(wb.active)
    items = wb.create_sheet("Items")
    items.append(["ItemId"])
    items.append(["A1"])

    vr = wb.create_sheet("ValidationRules")
    vr.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "ColumnName",
               "ValidationType", "Severity", "Color", "Active",
               "ReferenceDataSheet", "ReferenceDataColumn", "CustomFunctionName"])
    vr.append([1, "R1", "Bad rule", "Items", "NoSuchColumn", "EMPTY", "ERROR", "RED", "Yes", "", "", ""])

    er = wb.create_sheet("EnrichmentRules")
    er.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "TargetColumn",
               "CustomFunctionName", "FunctionArguments", "Active", "Color"])

    wb.save(input_file)

    config_data = {
        "input_file": str(input_file),
        "output_file": str(output_file),
        "log_file": str(log_file),
        "custom_functions_directory": str(custom_dir),
    }
    config_path = tmp_path / "config.yaml"
    config_path.write_text(yaml.safe_dump(config_data))

    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    exit_code = erp_migration_data_validator.main()

    assert exit_code == 1
    # Unlike a preflight failure, a Step 6 failure happens AFTER the
    # workbook was copied — the output file must exist and explain why.
    assert output_file.exists()

    result_wb = load_workbook(str(output_file))
    assert "Summary" in result_wb.sheetnames
    values = [
        c.value for row in result_wb["Summary"].iter_rows() for c in row if c.value is not None
    ]
    assert any("NoSuchColumn" in str(v) for v in values)
    assert any("TERMINATED" in str(v) for v in values)


# --- AI Validation Gateway (FS 2.6.3, 6.8, 8.6.4) --------------------------

AI_FUNCTION_FILE = '''
def ai_demo(context):
    rows = [(r, {"ItemId": v}) for r, v in zip(context["row_ids"], context["named_columns"]["ItemId"])]
    answer = context["ai_check"](rows, "Is this a good item id?")
    out = []
    for r in context["row_ids"]:
        status, text = answer[r]
        out.append(True if status == "passed" else (False, text) if status == "failed" else (None, text))
    return out
'''


def build_ai_run(tmp_path, monkeypatch, active="Yes"):
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    custom_dir  = tmp_path / "custom_functions"
    custom_dir.mkdir()
    (custom_dir / "ai_demo.py").write_text(AI_FUNCTION_FILE)

    wb = Workbook()
    wb.remove(wb.active)
    items = wb.create_sheet("Items")
    items.append(["ItemId"])
    for v in ("A1", "A2", "A3"):
        items.append([v])
    vr = wb.create_sheet("ValidationRules")
    vr.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "ColumnName",
               "ValidationType", "Severity", "Color", "Active",
               "ReferenceDataSheet", "ReferenceDataColumn", "CustomFunctionName"])
    vr.append([1, "AI1", "AI check", "Items", "ItemId", "AI", "WARNING", "YELLOW", active, "", "", "ai_demo"])
    vr.append([2, "E1", "Not empty", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""])
    er = wb.create_sheet("EnrichmentRules")
    er.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "TargetColumn",
               "CustomFunctionName", "FunctionArguments", "Active", "Color"])
    wb.save(input_file)

    config_data = {
        "input_file": str(input_file),
        "output_file": str(output_file),
        "log_file": str(tmp_path / "run.log"),
        "custom_functions_directory": str(custom_dir),
        "ai_enabled": True,              # old key: must be ignored (FS 3.4)
        "ai_api_key": "not-a-real-key",  # old key: must be ignored (FS 3.4)
    }
    config_path = tmp_path / "config.yaml"
    config_path.write_text(yaml.safe_dump(config_data))
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])
    return output_file


def use_gateway(monkeypatch, fake):
    """Install `fake` as the gateway package for this test."""
    name = "fake_ai_validation_gateway_for_tests"
    module = types.ModuleType(name)
    module.ready = fake.ready
    module.check = fake.check
    module.__spec__ = types.SimpleNamespace(name=name)
    monkeypatch.setitem(sys.modules, name, module)
    monkeypatch.setattr(ai_gateway, "GATEWAY_PACKAGE", name)


def summary_values(output_file):
    ws = load_workbook(str(output_file))["Summary"]
    return [str(c.value) for row in ws.iter_rows() for c in row if c.value is not None]


def summary_status(output_file, rule_code):
    ws = load_workbook(str(output_file))["Summary"]
    for row in ws.iter_rows():
        if row[1].value == rule_code:
            return row[5].value
    return None


def test_active_ai_rule_without_gateway_terminates_at_step6(tmp_path, monkeypatch):
    output_file = build_ai_run(tmp_path, monkeypatch)
    monkeypatch.setattr(ai_gateway, "GATEWAY_PACKAGE", "surely_not_an_installed_package_xyz")

    assert erp_migration_data_validator.main() == 1
    assert output_file.exists()
    values = summary_values(output_file)
    assert "AI Validation Gateway is not installed" in values
    assert any("TERMINATED" in v for v in values)


def test_gateway_not_ready_terminates_at_step6(tmp_path, monkeypatch):
    output_file = build_ai_run(tmp_path, monkeypatch)
    use_gateway(monkeypatch, FakeGateway(ready_ok=False, ready_reason="API key missing"))

    assert erp_migration_data_validator.main() == 1
    assert "AI Validation Gateway is not ready: API key missing" in summary_values(output_file)


def test_no_active_ai_rule_runs_without_gateway(tmp_path, monkeypatch):
    output_file = build_ai_run(tmp_path, monkeypatch, active="No")
    monkeypatch.setattr(ai_gateway, "GATEWAY_PACKAGE", "surely_not_an_installed_package_xyz")

    assert erp_migration_data_validator.main() == 0
    assert summary_status(output_file, "E1") == "executed"


def test_ready_gateway_runs_ai_rule_partial(tmp_path, monkeypatch):
    output_file = build_ai_run(tmp_path, monkeypatch)
    fake = FakeGateway(verdicts={3: ("failed", "looks odd"), 4: ("not checked", "timeout")})
    use_gateway(monkeypatch, fake)

    assert erp_migration_data_validator.main() == 0
    assert fake.ready_calls == 1
    assert len(fake.calls) == 1
    assert summary_status(output_file, "AI1") == "partial"

    issues = load_workbook(str(output_file))["Issues"]
    ai_rows = [[c.value for c in r] for r in issues.iter_rows(min_row=2) if r[5].value == "AI1"]
    assert [(r[3], r[8]) for r in ai_rows] == [(3, "looks odd"), (4, "Not checked: timeout")]


def test_pipeline_fails_cleanly_on_preflight_error(tmp_path, monkeypatch):
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    log_file    = tmp_path / "run.log"
    custom_dir  = tmp_path / "custom_functions"
    custom_dir.mkdir()

    wb = Workbook()
    wb.remove(wb.active)
    wb.create_sheet("Items").append(["ItemId"])
    ef = wb.create_sheet("ExternalFiles")
    ef.append(["SequenceNum", "SheetName", "FilePath", "Format", "Active",
               "OriginalSheetName", "CSVDelimiter", "CSVEncoding"])
    ef.append([1, "Stock", "/does/not/exist.csv", "csv", "Yes", "", ",", "utf-8"])
    wb.save(input_file)

    config_data = {
        "input_file": str(input_file),
        "output_file": str(output_file),
        "log_file": str(log_file),
        "custom_functions_directory": str(custom_dir),
    }
    config_path = tmp_path / "config.yaml"
    config_path.write_text(yaml.safe_dump(config_data))

    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    exit_code = erp_migration_data_validator.main()

    assert exit_code == 1
    # Output file must NOT be created — preflight errors must block copy (FS 8.2)
    assert not output_file.exists()


# --- Crash or early stop never leaves a file that looks like a result
#     (FS 8.1, 8.3, 8.12; audit findings 2, 31) ---

def _write_run_config(tmp_path, input_file, output_file, log_file):
    custom_dir = tmp_path / "custom_functions"
    custom_dir.mkdir(exist_ok=True)
    config_path = tmp_path / "config.yaml"
    config_path.write_text(yaml.safe_dump({
        "input_file": str(input_file),
        "output_file": str(output_file),
        "log_file": str(log_file),
        "custom_functions_directory": str(custom_dir),
    }))
    return config_path


def test_unexpected_error_writes_run_failed_summary_and_traceback(tmp_path, monkeypatch):
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    log_file    = tmp_path / "run.log"
    build_input_workbook(input_file)
    config_path = _write_run_config(tmp_path, input_file, output_file, log_file)

    from engine.validation_engine import ValidationEngine

    def boom(self, *args, **kwargs):
        raise RuntimeError("injected failure")
    monkeypatch.setattr(ValidationEngine, "execute", boom)
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    assert erp_migration_data_validator.main() == 1

    log_text = log_file.read_text(encoding="utf-8")
    assert "Traceback" in log_text
    assert "injected failure" in log_text
    values = summary_values(output_file)
    assert any(v.startswith("RUN FAILED at Step 8:") and "injected failure" in v for v in values)


def test_old_summary_from_input_is_gone_after_step3(tmp_path, monkeypatch):
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    log_file    = tmp_path / "run.log"
    build_input_workbook(input_file)
    wb = load_workbook(str(input_file))
    wb.create_sheet("Summary").append(["Result", "0 errors - old run"])
    wb.create_sheet("Issues").append(["IssueNum", "old"])
    wb.save(input_file)
    config_path = _write_run_config(tmp_path, input_file, output_file, log_file)

    # Stop right after Step 3, in Step 4.
    from registry.function_registry import FunctionRegistry

    def boom(self):
        raise RuntimeError("stop in step 4")
    monkeypatch.setattr(FunctionRegistry, "register_builtins", boom)
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    assert erp_migration_data_validator.main() == 1

    result = load_workbook(str(output_file))
    assert "Issues" not in result.sheetnames
    values = summary_values(output_file)
    assert not any("old run" in v for v in values)
    assert any(v.startswith("RUN FAILED at Step 4:") for v in values)


def test_existing_output_renamed_to_previous_on_preflight_error(tmp_path, monkeypatch):
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    previous    = tmp_path / "output.previous.xlsx"
    log_file    = tmp_path / "run.log"

    wb = Workbook()
    wb.remove(wb.active)
    wb.create_sheet("Items").append(["ItemId"])
    ef = wb.create_sheet("ExternalFiles")
    ef.append(["SequenceNum", "SheetName", "FilePath", "Format", "Active",
               "OriginalSheetName", "CSVDelimiter", "CSVEncoding"])
    ef.append([1, "Stock", "/does/not/exist.csv", "csv", "Yes", "", ",", "utf-8"])
    wb.save(input_file)
    output_file.write_bytes(b"yesterday")
    previous.write_bytes(b"day before")
    config_path = _write_run_config(tmp_path, input_file, output_file, log_file)

    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    assert erp_migration_data_validator.main() == 1
    assert not output_file.exists()
    assert previous.read_bytes() == b"yesterday"
    assert "output.previous.xlsx" in log_file.read_text(encoding="utf-8")


# --- All issue totals agree (FS 8.10; audit findings 5, 26, 27) ---

def test_issue_totals_agree_with_failed_rule_and_other_case_names(tmp_path, monkeypatch, capsys):
    input_file  = tmp_path / "input.xlsx"
    output_file = tmp_path / "output.xlsx"
    log_file    = tmp_path / "run.log"

    wb = Workbook()
    wb.remove(wb.active)
    items = wb.create_sheet("Items")
    items.append(["ItemId", "Qty"])
    items.append([None, 5])
    items.append(["A1", 7])
    items.append([None, 9])
    vr = wb.create_sheet("ValidationRules")
    vr.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "ColumnName",
               "ValidationType", "Severity", "Color", "Active",
               "ReferenceDataSheet", "ReferenceDataColumn", "CustomFunctionName"])
    # sheet and column written in another case (FS 9)
    vr.append([1, "R1", "Not empty", "items", "itemid", "EMPTY", "ERROR", "RED", "Yes", "", "", ""])
    vr.append([2, "R2", "Breaks half-way", "Items", "Qty", "NULL", "ERROR", "RED", "Yes", "", "", ""])
    er = wb.create_sheet("EnrichmentRules")
    er.append(["SequenceNum", "RuleCode", "RuleName", "SheetName", "TargetColumn",
               "CustomFunctionName", "FunctionArguments", "Active", "Color"])
    wb.save(input_file)
    config_path = _write_run_config(tmp_path, input_file, output_file, log_file)

    from validators.builtin import null

    def half_way(sheet, col_idx, col_name, rule, context):
        # records an issue on Items.Qty row 2, then fails
        cell = sheet.cell(row=2, column=col_idx)
        context["issues_writer"].record(
            cell=cell, rule=rule, sheet_name=sheet.title, column_name=col_name,
            row_number=2, cell_content=cell.value)
        raise TypeError("boom")
    monkeypatch.setattr(null, "validate", half_way)
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(sys, "argv", ["erp_migration_data_validator.py", "--config", str(config_path)])

    assert erp_migration_data_validator.main() == 0

    result = load_workbook(str(output_file))
    issue_rows = result["Issues"].max_row - 1
    assert issue_rows == 2                      # only R1's two empty cells
    assert result["Items"].cell(row=2, column=2).fill.fill_type is None   # R2 left no fill
    assert "2 error(s) and 0 warning(s)" in capsys.readouterr().out
    totals = [v for v in summary_values(output_file) if "Issues found:" in v]
    assert len(totals) == 2
    assert all("Issues found: 2 " in v for v in totals), totals
