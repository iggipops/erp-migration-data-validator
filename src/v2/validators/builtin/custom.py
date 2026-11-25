from workbook.excel_utils import sheet_to_dataframe, cell_value
from utils.function_context import build_context


def validate(sheet, col_idx, col_name, rule, context):
    """
    Delegates to a registered custom function (FS section 2.6.2).
    CustomFunctionName must reference a function in the Function Registry.
    Custom functions are exempt from the empty-exclusion principle and
    handle their own empty-value logic internally (FS section 2.5.4).
    """
    issues_writer = context["issues_writer"]
    fn_registry   = context["fn_registry"]
    config        = context["config"]
    workbook      = context["workbook"]

    fn_name = str(rule.get("CustomFunctionName", "")).strip()
    func    = fn_registry.get(fn_name)
    if func is None:
        raise ValueError(f"Function '{fn_name}' not found in function registry")

    df = sheet_to_dataframe(sheet)

    technical_config = config.custom_functions.get(fn_name.lower(), {})
    fn_context = build_context(df, technical_config, workbook, config, all_columns=True)

    results = func(fn_context)

    if not isinstance(results, (list, tuple)) or len(results) != len(df):
        # FS 7.2.2 / 8.8.2: one result per data row, or the rule fails —
        # never a silent partial check of only the rows the list covers.
        got = len(results) if isinstance(results, (list, tuple)) else type(results).__name__
        raise ValueError(
            f"Function '{fn_name}' must return a list with {len(df)} "
            f"element(s), one per data row, got {got}"
        )

    # FS 7.2.2 / 8.8.2: None is allowed only from AI functions. Checked for
    # every row before any issue is written, so a failed rule records none.
    verdicts = []
    for i, result in enumerate(results):
        if isinstance(result, (list, tuple)) and len(result) == 2:
            passed, comment = result
        else:
            passed, comment = result, ""
        if passed is None:
            raise ValueError(
                f"Function '{fn_name}' returned None for row {i + 2}; "
                f"None is allowed only from AI validation functions"
            )
        verdicts.append((bool(passed), comment))

    for i, (passed, comment) in enumerate(verdicts):
        row = i + 2
        if not passed:
            cell = sheet.cell(row=row, column=col_idx)
            issues_writer.record(
                cell=cell, rule=rule,
                sheet_name=sheet.title, column_name=col_name,
                row_number=row, cell_content=cell_value(cell),
                comment=comment,
            )
