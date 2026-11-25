"""
AI ValidationType dispatcher (FS section 6.8).

Like CUSTOM (section 6.7), CustomFunctionName is looked up in the Function
Registry and called with the same context, and its results map back onto
SheetName's rows by position. The differences from CUSTOM:

- The function also gets `context["ai_check"]` (FS 7.2.3): the validator's
  wrapper around the AI Validation Gateway's check(). The function never
  imports the gateway. See utils/ai_gateway.py.

- Per row the function may return True / (True, c), False / (False, c), or,
  for a row it sent to the AI and got no verdict for, None / (None, reason).
  None for a row that was not sent is a runtime failure (FS 7.2.2).

- The rule status is set from the rows sent to the AI only (FS 6.8):
    no sent row is None            -> executed (also when nothing was sent)
    some sent rows are None        -> partial: issues for False rows and for
                                      None rows ("Not checked: <reason>")
    all sent rows are None         -> failed, no issues
  A broken gateway answer (ai_check.error) fails the rule, even if the
  function caught the error itself.

`partial` is reported to the engine by raising AIRulePartialError after all
issues are recorded; `failed` by raising any other exception before any
issue is recorded.
"""
from utils.ai_gateway import AICheck, AIRulePartialError, AIRunState
from utils.function_context import build_context
from utils.logger import get_logger
from workbook.excel_utils import sheet_to_dataframe, cell_value

NO_REASON = "no reason given"


def validate(sheet, col_idx, col_name, rule, context):
    issues_writer = context["issues_writer"]
    fn_registry   = context["fn_registry"]
    config        = context["config"]
    workbook      = context["workbook"]
    ai_state      = context.get("ai_state") or AIRunState()
    rule_code     = str(rule.get("RuleCode", "")).strip()

    fn_name = str(rule.get("CustomFunctionName", "")).strip()
    func    = fn_registry.get(fn_name)
    if func is None:
        raise ValueError(f"Function '{fn_name}' not found in function registry")

    df = sheet_to_dataframe(sheet)

    technical_config = config.custom_functions.get(fn_name.lower(), {})
    fn_context = build_context(df, technical_config, workbook, config, all_columns=True)
    ai_check = AICheck(ai_state, rule_code, fn_context["row_ids"])
    fn_context["ai_check"] = ai_check

    results = func(fn_context)

    # A broken gateway answer fails the rule even if the function swallowed
    # the exception (FS 6.8).
    if ai_check.error is not None:
        raise RuntimeError(ai_check.error)

    if not isinstance(results, (list, tuple)) or len(results) != len(df):
        # FS 7.2.2 / 8.8.2: one result per data row, or the rule fails.
        got = len(results) if isinstance(results, (list, tuple)) else type(results).__name__
        raise ValueError(
            f"Function '{fn_name}' must return a list with {len(df)} "
            f"element(s), one per data row, got {got}"
        )

    # --- First pass: read every result, decide the status. No writes yet,
    # so a failed rule records no issues (FS 8.8.2). ---
    row_ids  = fn_context["row_ids"]
    verdicts = []        # (row, passed: bool|None, text)
    not_checked = 0
    for row, result in zip(row_ids, results):
        passed, text = _split(result)
        if passed is None:
            if row not in ai_check.sent_rows:
                raise ValueError(
                    f"Function '{fn_name}' returned None for row {row}, "
                    f"which was not sent to the AI"
                )
            not_checked += 1
            text = text.strip() or NO_REASON
        verdicts.append((row, passed, text))

    sent = len(ai_check.sent_rows)
    if not_checked and not_checked == sent:
        raise RuntimeError(
            f"AI rule [{rule_code}]: none of the {sent} row(s) sent to the AI "
            f"got a verdict"
        )

    # --- Second pass: record issues (FS 8.8.1). ---
    for row, passed, text in verdicts:
        if passed is True:
            continue
        comment = text if passed is False else f"Not checked: {text}"
        cell = sheet.cell(row=row, column=col_idx)
        issues_writer.record(
            cell=cell, rule=rule,
            sheet_name=sheet.title, column_name=col_name,
            row_number=row, cell_content=cell_value(cell),
            comment=comment,
        )

    if not_checked:
        # FS 8.11: the log lists the rows not checked and their reasons.
        logger = get_logger()
        for row, passed, text in verdicts:
            if passed is None:
                logger.warning(f"  [{rule_code}] row {row} not checked: {text}")
        raise AIRulePartialError(
            f"AI rule [{rule_code}]: {not_checked} of {sent} row(s) sent to "
            f"the AI were not checked",
            rows_unchecked=not_checked,
        )


def _split(result):
    """-> (True | False | None, text)."""
    if isinstance(result, (list, tuple)) and len(result) == 2:
        verdict, text = result
        text = "" if text is None else str(text)
    else:
        verdict, text = result, ""
    if verdict is None:
        return None, text
    return bool(verdict), text
