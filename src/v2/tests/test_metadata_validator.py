import pytest
from metadata.metadata_validator import MetadataValidator


BUILTIN_FNS = {"concatenate", "counter", "counter4group"}


class FakeRegistry:
    def __init__(self, known_fns=None, required_params=None, check_fns=None):
        self.known_fns = known_fns or set()
        self.required_params = required_params or {}
        self.check_fns = check_fns or {}

    def has(self, name):
        return name in self.known_fns

    def is_builtin(self, name):
        return name.strip().lower() in BUILTIN_FNS

    def get_required_params(self, name):
        return self.required_params.get(name)

    def get_metadata_check_fn(self, name):
        return self.check_fns.get(name)


class FakeVType:
    def __init__(self, known_types=("EMPTY", "NULL", "DUPLICATE", "DUPLICATE2",
                                     "FORMAT", "REFERENCE", "CUSTOM", "AI",
                                     "DATE", "NUMERIC", "INTEGER")):
        self.known_types = set(known_types)

    def has(self, t):
        return t in self.known_types

    def get_metadata_check_fn(self, t):
        return None


VR_HEADERS = ["SequenceNum", "RuleCode", "RuleName", "SheetName", "ColumnName",
              "ValidationType", "Severity", "Color", "Active",
              "ReferenceDataSheet", "ReferenceDataColumn", "CustomFunctionName"]

ER_HEADERS = ["SequenceNum", "RuleCode", "RuleName", "SheetName", "TargetColumn",
              "CustomFunctionName", "FunctionArguments", "Active", "Color"]


def build_wb(make_workbook, sheet_factory, items_rows=None, vr_rows=None, er_rows=None,
             vr_headers=None, er_headers=None):
    wb = make_workbook()
    sheet_factory(wb, "Items", items_rows or [["ItemId"], ["A1"]])
    if vr_rows is not None:
        sheet_factory(wb, "ValidationRules", [vr_headers or VR_HEADERS] + vr_rows)
    if er_rows is not None:
        sheet_factory(wb, "EnrichmentRules", [er_headers or ER_HEADERS] + er_rows)
    return wb


def mv(wb, config=None, failed_sheets=None):
    return MetadataValidator(
        wb, config=config or FakeConfig(), registry=FakeRegistry(),
        vtype_registry=FakeVType(), failed_sheets=failed_sheets,
    )


class FakeConfig:
    color_map = {"RED": "FF0000"}
    custom_functions = {}


def test_missing_validationrules_sheet_is_error(make_workbook, sheet_factory):
    wb = make_workbook()
    sheet_factory(wb, "Items", [["ItemId"], ["A1"]])
    errors = mv(wb).validate()
    assert any("ValidationRules" in e and "not found" in e for e in errors)


def test_valid_rule_passes(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert errors == []


def test_unknown_validation_type(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "BOGUS", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert any("ValidationType" in e for e in errors)


def test_unknown_severity(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "EMPTY", "CRITICAL", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert any("Severity" in e for e in errors)


def test_invalid_color(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "EMPTY", "ERROR", "NOTACOLOR", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert any("Color" in e for e in errors)


def test_empty_color_is_error_for_validation_rules(make_workbook, sheet_factory):
    """FS 8.7.3: ValidationRules.Color is required."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "EMPTY", "ERROR", "", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert errors == ["ValidationRules row 2: Color is empty"]


def test_empty_color_on_inactive_validation_rule_is_not_checked(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "EMPTY", "ERROR", "", "No", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert errors == []


@pytest.mark.parametrize("color", ["RED", "red", "00FF00", "00ff00", "PURPLE"])
def test_valid_color_formats_for_validation_rules(make_workbook, sheet_factory, color):
    config = FakeConfig()
    config.color_map = {"RED": "FF0000", "PURPLE": "7030A0"}
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "EMPTY", "ERROR", color, "Yes", "", "", ""],
    ])
    errors = mv(wb, config=config).validate()
    assert errors == []


@pytest.mark.parametrize("color", ["#00FF00", "0F0", "#0F0", "00FF0", "00FF000", "GG0000"])
def test_invalid_color_formats_for_validation_rules(make_workbook, sheet_factory, color):
    """FS 8.7.3: '#' prefix and 3-digit shorthand are no longer accepted."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "EMPTY", "ERROR", color, "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert len(errors) == 1
    assert errors[0].startswith("ValidationRules row 2: Color ")


def test_empty_color_is_valid_for_enrichment_rules(make_workbook, sheet_factory):
    """FS 8.7.2: EnrichmentRules.Color is optional."""
    wb = build_wb(
        make_workbook, sheet_factory, vr_rows=[],
        er_rows=[[1, "E1", "Enrich", "Items", "NewCol", "counter", "", "Yes", ""]],
    )
    wb_mv = mv(wb)
    wb_mv.registry = FakeRegistry(known_fns={"counter"})
    assert wb_mv.validate() == []


@pytest.mark.parametrize("color", ["RED", "00FF00"])
def test_valid_color_formats_for_enrichment_rules(make_workbook, sheet_factory, color):
    wb = build_wb(
        make_workbook, sheet_factory, vr_rows=[],
        er_rows=[[1, "E1", "Enrich", "Items", "NewCol", "counter", "", "Yes", color]],
    )
    wb_mv = mv(wb)
    wb_mv.registry = FakeRegistry(known_fns={"counter"})
    assert wb_mv.validate() == []


@pytest.mark.parametrize("color", ["NOTACOLOR", "#00FF00", "0F0", "#0F0"])
def test_invalid_color_formats_for_enrichment_rules(make_workbook, sheet_factory, color):
    """FS 8.7.2: when non-empty, EnrichmentRules.Color has the same format
    rule as ValidationRules.Color."""
    wb = build_wb(
        make_workbook, sheet_factory, vr_rows=[],
        er_rows=[[1, "E1", "Enrich", "Items", "NewCol", "counter", "", "Yes", color]],
    )
    wb_mv = mv(wb)
    wb_mv.registry = FakeRegistry(known_fns={"counter"})
    errors = wb_mv.validate()
    assert len(errors) == 1
    assert errors[0].startswith("EnrichmentRules row 2: Color ")


def test_sheetname_not_in_workbook(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "NoSuchSheet", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert any("NoSuchSheet" in e for e in errors)


def test_columnname_not_in_sheet(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "NoSuchColumn", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert any("NoSuchColumn" in e for e in errors)


def test_column_matched_case_insensitively(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "items", "itemid", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert errors == []


def test_custom_type_requires_known_function(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "CUSTOM", "ERROR", "RED", "Yes", "", "", "unknown_fn"],
    ])
    errors = mv(wb).validate()
    assert any("unknown_fn" in e for e in errors)


def test_reference_type_requires_ref_sheet_and_column(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "REFERENCE", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert any("ReferenceDataSheet" in e or "ReferenceDataColumn" in e for e in errors)


def test_reference_type_requires_ref_sheet_and_column_blank_cell(make_workbook, sheet_factory):
    """Regression: a truly blank ReferenceDataSheet/ReferenceDataColumn
    cell reads as None from openpyxl (not ""). It must still produce the
    "required for REFERENCE type" message, not get stringified into the
    literal text "None" and reported as "not found in workbook"."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "REFERENCE", "ERROR", "RED", "Yes", None, None, None],
    ])
    errors = mv(wb).validate()
    assert any("ReferenceDataSheet is required" in e for e in errors)
    assert any("ReferenceDataColumn is required" in e for e in errors)
    assert not any('"None"' in e for e in errors)


def test_reference_data_sheet_must_differ_from_sheet_name(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "REFERENCE", "ERROR", "RED", "Yes",
         "Items", "ItemId", ""],
    ])
    errors = mv(wb).validate()
    assert any("ReferenceDataSheet" in e and "differ" in e for e in errors)


def test_reference_data_sheet_different_from_sheet_name_passes(make_workbook, sheet_factory):
    wb = build_wb(
        make_workbook, sheet_factory,
        items_rows=[["ItemId"], ["A1"]],
        vr_rows=[
            [1, "R1", "Rule", "Items", "ItemId", "REFERENCE", "ERROR", "RED", "Yes",
             "Other", "OtherId", ""],
        ],
    )
    sheet_factory(wb, "Other", [["OtherId"], ["A1"]])
    errors = mv(wb).validate()
    assert errors == []


def test_duplicate_rulecode(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule A", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
        [2, "R1", "Rule B", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert any("RuleCode" in e for e in errors)


def test_mandatory_header_missing(make_workbook, sheet_factory):
    headers = [h for h in VR_HEADERS if h != "Active"]
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[[1, "R1", "Rule"]], vr_headers=headers)
    errors = mv(wb).validate()
    assert any('mandatory column "Active" not found' in e for e in errors)


# --- Import failure isolation (FS 8.5.4) ---

def test_row_depending_on_failed_sheet_is_skipped_not_errored(make_workbook, sheet_factory):
    """A row referencing a SheetName that failed to import must not raise
    a hard metadata error (which used to kill the entire run) — it's
    skipped, and the unrelated valid row still validates cleanly."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule A", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
        [2, "R2", "Rule B", "Stock", "Qty", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb, failed_sheets={"Stock"}).validate()
    assert errors == []


def test_row_depending_on_failed_sheet_matched_case_insensitively(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "stock", "Qty", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb, failed_sheets={"Stock"}).validate()
    assert errors == []


def test_row_not_depending_on_failed_sheet_still_errors(make_workbook, sheet_factory):
    """Only rows tied to the failed SheetName are spared — an unrelated
    row with its own genuine problem must still be reported."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "NoSuchSheet", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb, failed_sheets={"Stock"}).validate()
    assert any("NoSuchSheet" in e for e in errors)


def test_reference_row_depending_on_failed_reference_sheet_is_skipped(make_workbook, sheet_factory):
    """A REFERENCE-type row whose ReferenceDataSheet (not SheetName) failed
    to import must not raise a hard 'ReferenceDataSheet not found' error —
    it's skipped, same as the SheetName case."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "REFERENCE", "ERROR", "RED", "Yes",
         "Stock", "Qty", ""],
    ])
    errors = mv(wb, failed_sheets={"Stock"}).validate()
    assert errors == []


def test_reference_row_depending_on_failed_reference_sheet_matched_case_insensitively(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "REFERENCE", "ERROR", "RED", "Yes",
         "stock", "Qty", ""],
    ])
    errors = mv(wb, failed_sheets={"Stock"}).validate()
    assert errors == []


def test_reference_row_with_unrelated_reference_sheet_still_errors(make_workbook, sheet_factory):
    """Only rows tied to the failed ReferenceDataSheet are spared — a
    REFERENCE row whose ReferenceDataSheet is a genuinely missing sheet
    (unrelated to any failed import) must still be reported."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "REFERENCE", "ERROR", "RED", "Yes",
         "NoSuchSheet", "Qty", ""],
    ])
    errors = mv(wb, failed_sheets={"Stock"}).validate()
    assert any("NoSuchSheet" in e for e in errors)


def test_enrichment_row_depending_on_failed_sheet_is_skipped(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Stock", "NewCol", "counter", "", "Yes", ""],
    ])
    errors = mv(wb, failed_sheets={"Stock"}).validate()
    assert errors == []


# --- EnrichmentRules ---

def test_enrichment_target_column_must_not_already_exist(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, er_rows=[
        [1, "E1", "Enrich", "Items", "ItemId", "counter", "", "Yes", ""],
    ])
    errors = mv(wb).validate()
    assert any("ItemId" in e for e in errors)


def test_enrichment_valid_new_column(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, er_rows=[
        [1, "E1", "Enrich", "Items", "NewCol", "counter", "", "Yes", ""],
    ])
    errors = mv(wb, config=FakeConfig()).validate()
    # counter is not in FakeRegistry's known_fns by default -> CustomFunctionName error expected
    assert any("counter" in e for e in errors)


def test_enrichment_valid_new_column_known_function(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Items", "NewCol", "counter", "", "Yes", ""],
    ])
    m = MetadataValidator(wb, config=FakeConfig(), registry=FakeRegistry(known_fns={"counter"}), vtype_registry=FakeVType())
    errors = m.validate()
    assert errors == []


# --- AI type (FS section 6.8/8.6.3) ---

def ai_mv(wb, failed_sheets=None):
    return MetadataValidator(
        wb, config=FakeConfig(), registry=FakeRegistry(known_fns={"ai_fn", "counter"}),
        vtype_registry=FakeVType(), failed_sheets=failed_sheets,
    )


def test_ai_type_customfunctionname_required(make_workbook, sheet_factory):
    """FS 8.6.3 (v2_14): CustomFunctionName is always required for AI —
    there is no ai_enabled switch any more."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes", "", "", ""],
    ])
    errors = ai_mv(wb).validate()
    assert any("CustomFunctionName is required for AI type" in e for e in errors)


def test_ai_type_customfunctionname_must_be_known_function(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes", "", "", "unknown_fn"],
    ])
    errors = ai_mv(wb).validate()
    assert any("unknown_fn" in e for e in errors)


def test_ai_type_known_function_passes(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes", "", "", "ai_fn"],
    ])
    assert ai_mv(wb).validate() == []


def test_ai_type_reference_data_sheet_optional_when_absent(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes", "", "", "ai_fn"],
    ])
    errors = ai_mv(wb).validate()
    assert errors == []


def test_ai_type_reference_data_sheet_optional_when_blank_cell(make_workbook, sheet_factory):
    """Regression: a truly blank Excel cell reads as None (not ""), which
    must still be recognized as empty rather than stringified into the
    literal text "None"."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes", None, None, "ai_fn"],
    ])
    errors = ai_mv(wb).validate()
    assert errors == []


def test_ai_type_reference_data_sheet_must_exist_if_provided(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes",
         "NoSuchSheet", "", "ai_fn"],
    ])
    errors = ai_mv(wb).validate()
    assert any("NoSuchSheet" in e for e in errors)


def test_ai_type_reference_data_sheet_must_differ_from_sheet_name(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes",
         "Items", "", "ai_fn"],
    ])
    errors = ai_mv(wb).validate()
    assert any("ReferenceDataSheet" in e and "differ" in e for e in errors)


def test_ai_type_reference_data_sheet_different_from_sheet_name_passes(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes",
         "Other", "", "ai_fn"],
    ])
    sheet_factory(wb, "Other", [["OtherId"], ["A1"]])
    errors = ai_mv(wb).validate()
    assert errors == []


def test_ai_type_reference_data_column_requires_reference_data_sheet(make_workbook, sheet_factory):
    """FS section 6.8/8.6.3 consistency rule: ReferenceDataColumn must be
    empty when ReferenceDataSheet is empty for AI type."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes",
         "", "SomeColumn", "ai_fn"],
    ])
    errors = ai_mv(wb).validate()
    assert any("ReferenceDataColumn" in e and "ReferenceDataSheet" in e for e in errors)


def test_ai_type_reference_data_column_requires_reference_data_sheet_blank_cell(make_workbook, sheet_factory):
    """Same consistency rule as above, but with a truly blank
    ReferenceDataSheet cell (None) rather than an explicit empty string —
    must still be flagged, not silently accepted."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes",
         None, "SomeColumn", "ai_fn"],
    ])
    errors = ai_mv(wb).validate()
    assert any("ReferenceDataColumn" in e and "ReferenceDataSheet" in e for e in errors)


def test_ai_type_reference_data_column_must_exist_on_reference_data_sheet(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes",
         "Other", "NoSuchColumn", "ai_fn"],
    ])
    sheet_factory(wb, "Other", [["OtherId"], ["A1"]])
    errors = ai_mv(wb).validate()
    assert any("NoSuchColumn" in e for e in errors)


def test_ai_type_reference_data_column_existing_on_reference_data_sheet_passes(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes",
         "Other", "OtherId", "ai_fn"],
    ])
    sheet_factory(wb, "Other", [["OtherId"], ["A1"]])
    errors = ai_mv(wb).validate()
    assert errors == []


def test_ai_type_reference_data_column_pending_enrichment_target_passes(make_workbook, sheet_factory):
    """FS section 2.5.3 forward-reference exception: ReferenceDataColumn
    may name a column not yet created, pending an active EnrichmentRules
    row targeting ReferenceDataSheet."""
    wb = build_wb(
        make_workbook, sheet_factory,
        vr_rows=[
            [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes",
             "Other", "PendingCol", "ai_fn"],
        ],
        er_rows=[
            [1, "E1", "Enrich", "Other", "PendingCol", "counter", "", "Yes", ""],
        ],
    )
    sheet_factory(wb, "Other", [["OtherId"], ["A1"]])
    assert ai_mv(wb).validate() == []


def test_ai_row_depending_on_failed_reference_sheet_is_skipped(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", "ItemId", "AI", "WARNING", "RED", "Yes",
         "Stock", "Qty", "ai_fn"],
    ])
    errors = ai_mv(wb, failed_sheets={"Stock"}).validate()
    assert errors == []


def test_shared_error_list_regression(make_workbook, sheet_factory):
    """Regression: a ValidationRules row-level error must not suppress
    EnrichmentRules' own errors (previously both checked `if self.errors`
    against a list shared across both sheets)."""
    wb = build_wb(
        make_workbook, sheet_factory,
        vr_rows=[[1, "R1", "Rule", "Items", "ItemId", "EMPTY", "ERROR", "NOTACOLOR", "Yes", "", "", ""]],
        er_rows=[[1, "E1", "Enrich", "Items", "NewCol", "unknown_fn", "", "Yes", ""]],
    )
    errors = mv(wb).validate()
    assert any("Color" in e for e in errors)
    assert any("unknown_fn" in e for e in errors)


# ---------------------------------------------------------------------------
# FS v2_11_r0 (Batch 5 / F-10)
# ---------------------------------------------------------------------------

class CustomFnConfig(FakeConfig):
    def __init__(self, custom_functions):
        self.custom_functions = custom_functions


def test_vr_empty_sheetname_is_error(make_workbook, sheet_factory):
    """FS 8.7.1: SheetName must not be empty (was reported as 'SheetName "None" not found')."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", None, "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert "ValidationRules row 2: SheetName is empty" in errors
    assert not any('"None"' in e for e in errors)


def test_vr_empty_columnname_is_error(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule", "Items", None, "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
    ])
    errors = mv(wb).validate()
    assert "ValidationRules row 2: ColumnName is empty" in errors
    assert not any('"None"' in e for e in errors)


def test_er_empty_sheetname_and_targetcolumn_are_errors(make_workbook, sheet_factory):
    """FS 8.7.1: an empty TargetColumn used to create a column literally named 'None'."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", None, "Seq", "counter", "", "Yes", ""],
        [2, "E2", "Enrich2", "Items", None, "counter", "", "Yes", ""],
    ])
    m = MetadataValidator(wb, config=FakeConfig(), registry=FakeRegistry(known_fns={"counter"}),
                          vtype_registry=FakeVType())
    errors = m.validate()
    assert "EnrichmentRules row 2: SheetName is empty" in errors
    assert "EnrichmentRules row 3: TargetColumn is empty" in errors


def test_er_duplicate_target_is_error(make_workbook, sheet_factory):
    """FS 8.7.2: no two active rows may target the same SheetName + TargetColumn
    (case-insensitive, FS 9). The second used to overwrite the first silently."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Items", "Seq", "counter", "", "Yes", ""],
        [2, "E2", "Enrich2", "items", "SEQ", "counter", "", "Yes", ""],
    ])
    m = MetadataValidator(wb, config=FakeConfig(), registry=FakeRegistry(known_fns={"counter"}),
                          vtype_registry=FakeVType())
    errors = m.validate()
    assert any(e.startswith("EnrichmentRules rows 2, 3: duplicate enrichment target") for e in errors)


def test_er_same_target_on_different_sheets_passes(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Items", "Seq", "counter", "", "Yes", ""],
        [2, "E2", "Enrich2", "Other", "Seq", "counter", "", "Yes", ""],
    ])
    sheet_factory(wb, "Other", [["OtherId"], ["X"]])
    m = MetadataValidator(wb, config=FakeConfig(), registry=FakeRegistry(known_fns={"counter"}),
                          vtype_registry=FakeVType())
    assert m.validate() == []


def test_er_inactive_duplicate_target_is_ignored(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Items", "Seq", "counter", "", "Yes", ""],
        [2, "E2", "Enrich2", "Items", "Seq", "counter", "", "No", ""],
    ])
    m = MetadataValidator(wb, config=FakeConfig(), registry=FakeRegistry(known_fns={"counter"}),
                          vtype_registry=FakeVType())
    assert m.validate() == []


def test_vr_identical_rules_are_duplicates(make_workbook, sheet_factory):
    """FS 8.7.3: same SheetName + ColumnName + ValidationType + CustomFunctionName
    + ReferenceDataSheet + ReferenceDataColumn. Empty and None count as equal."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule1", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
        [2, "R2", "Rule2", "ITEMS", "itemid", "EMPTY", "WARNING", "RED", "Yes", None, None, None],
    ])
    errors = mv(wb).validate()
    assert any(e.startswith("ValidationRules rows 2, 3: duplicate validation rule") for e in errors)


def test_vr_duplicate2_with_different_second_columns_is_not_duplicate(make_workbook, sheet_factory):
    """The reason the key was widened: two DUPLICATE2 checks on one column,
    each paired with a different second column, are both legitimate."""
    wb = build_wb(make_workbook, sheet_factory,
        items_rows=[["ItemId", "WhsId", "SiteId"], ["A1", "W1", "S1"]],
        vr_rows=[
            [1, "R1", "Rule1", "Items", "ItemId", "DUPLICATE2", "ERROR", "RED", "Yes", "", "WhsId", ""],
            [2, "R2", "Rule2", "Items", "ItemId", "DUPLICATE2", "ERROR", "RED", "Yes", "", "SiteId", ""],
        ])
    assert mv(wb).validate() == []


def test_vr_same_column_different_type_is_not_duplicate(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[
        [1, "R1", "Rule1", "Items", "ItemId", "EMPTY", "ERROR", "RED", "Yes", "", "", ""],
        [2, "R2", "Rule2", "Items", "ItemId", "DUPLICATE", "ERROR", "RED", "Yes", "", "", ""],
    ])
    assert mv(wb).validate() == []


def test_er_custom_function_ignores_filled_functionarguments(make_workbook, sheet_factory):
    """FS 8.7.2: for a custom function, FunctionArguments is ignored and not
    checked; REQUIRED_PARAMS is checked against config.yaml instead."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Items", "NewCol", "myfn", "just a note", "Yes", ""],
    ])
    m = MetadataValidator(
        wb, config=CustomFnConfig({"myfn": {"pattern": "X"}}),
        registry=FakeRegistry(known_fns={"myfn"}, required_params={"myfn": ["pattern"]}),
        vtype_registry=FakeVType(),
    )
    assert m.validate() == []


def test_er_custom_function_required_params_checked_against_config(make_workbook, sheet_factory):
    """Before v2_11_r0 the validator demanded FunctionArguments for a custom
    function; now the missing parameter is reported against config.yaml."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Items", "NewCol", "myfn", "pattern=X", "Yes", ""],
    ])
    m = MetadataValidator(
        wb, config=CustomFnConfig({}),
        registry=FakeRegistry(known_fns={"myfn"}, required_params={"myfn": ["pattern"]}),
        vtype_registry=FakeVType(),
    )
    errors = m.validate()
    assert errors == [
        "EnrichmentRules row 2: config.yaml custom_functions.myfn "
        "is missing required parameter(s): pattern"
    ]


def test_er_custom_function_metadata_hook_is_called(make_workbook, sheet_factory):
    """FS 2.6.2: the hook now runs for EnrichmentRules rows too, receives the
    row including FunctionArguments, and its messages get the row prefix."""
    seen = {}

    def hook(rule, workbook, config):
        seen["rule"] = rule
        return ["bad pattern"]

    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Items", "NewCol", "myfn", "pattern=X", "Yes", ""],
    ])
    m = MetadataValidator(
        wb, config=CustomFnConfig({}),
        registry=FakeRegistry(known_fns={"myfn"}, check_fns={"myfn": hook}),
        vtype_registry=FakeVType(),
    )
    errors = m.validate()
    assert errors == ["EnrichmentRules row 2: bad pattern"]
    assert seen["rule"]["FunctionArguments"] == "pattern=X"


def test_er_builtin_without_required_params_takes_empty_arguments(make_workbook, sheet_factory):
    """FS 7.1.2: COUNTER has no parameters, so an empty FunctionArguments is fine."""
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Items", "Seq", "counter", "", "Yes", ""],
    ])
    m = MetadataValidator(wb, config=FakeConfig(),
                          registry=FakeRegistry(known_fns={"counter"}, required_params={"counter": []}),
                          vtype_registry=FakeVType())
    assert m.validate() == []


def test_er_builtin_missing_functionarguments_is_error(make_workbook, sheet_factory):
    wb = build_wb(make_workbook, sheet_factory, vr_rows=[], er_rows=[
        [1, "E1", "Enrich", "Items", "Full", "concatenate", "", "Yes", ""],
    ])
    m = MetadataValidator(wb, config=FakeConfig(),
                          registry=FakeRegistry(known_fns={"concatenate"},
                                                required_params={"concatenate": ["columns"]}),
                          vtype_registry=FakeVType())
    errors = m.validate()
    assert any("FunctionArguments is required" in e for e in errors)
