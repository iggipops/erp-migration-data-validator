"""
ai_itemcategoryfit — AI Item/Category Fit Validation (FS Appendix C).

Judges whether an item's name is semantically relevant to the category
it's assigned to, using an AI model. Reference example for AI-flavored
validation functions (ValidationType = AI).

The function never talks to the AI service: it prepares the rows and the
prompt and calls context["ai_check"] once (FS 6.8). The validator passes
them to the AI Validation Gateway and checks the answer.

Logic chain (FS section C.4), for each row on SheetName (source_sheet,
which must equal SheetName exactly — FS section C.3):
1. If source_key_column's value is empty, the row is skipped (passes,
   no issue, not sent).
2. The key is looked up in reference_sheet via reference_key_column. If
   not found, the row is skipped (passes, no issue, not sent) — this
   function's only concern is relevance, not existence.
3-4. For every other row: its row number and two values, each with its
   column name — the item text (source_text_column) and the assigned
   category text (reference_text_column).
5. The prompt is the `prompt` parameter followed by the full list of
   reference_text_column values across every row of reference_sheet
   (never the key/ID column).
6. All rows go to ai_check in one call.
7-8. passed -> True; failed -> (False, comment) with the AI's comment as
   returned; not checked -> (None, reason). The rule status is set by the
   validator (FS 6.8).

Returns a list of results, one per row of context["worksheet_data"].
"""
import math

import pandas as pd

from workbook.excel_utils import sheet_exists
from utils.ai_gateway import PASSED, FAILED


REQUIRED_PARAMS = [
    "prompt",
    "source_sheet",
    "source_key_column",
    "source_text_column",
    "reference_sheet",
    "reference_key_column",
    "reference_text_column",
]

CATEGORY_LIST_HEADING = "List of categories:"


def check_metadata(rule: dict, workbook, config) -> list[str]:
    """
    Optional metadata-check hook (FS section 2.6.2), called during
    metadata validation (step 8.6) for any active AI ValidationRules row
    referencing ai_itemcategoryfit.
    """
    errors: list[str] = []

    fn_name = "ai_itemcategoryfit"
    cfg = config.custom_functions.get(fn_name, {})

    rule_sheet_name        = str(rule.get("SheetName", "")).strip()
    source_sheet           = str(cfg.get("source_sheet", "")).strip()
    source_key_column      = str(cfg.get("source_key_column", "")).strip()
    source_text_column     = str(cfg.get("source_text_column", "")).strip()
    reference_sheet        = str(cfg.get("reference_sheet", "")).strip()
    reference_key_column   = str(cfg.get("reference_key_column", "")).strip()
    reference_text_column  = str(cfg.get("reference_text_column", "")).strip()

    # --- Hard constraint (FS section C.3): source_sheet must equal SheetName ---
    if source_sheet and rule_sheet_name and \
            source_sheet.strip().lower() != rule_sheet_name.strip().lower():
        errors.append(
            f"ai_itemcategoryfit: source_sheet '{source_sheet}' must match "
            f"the ValidationRules row's SheetName '{rule_sheet_name}' exactly "
            f"(FS Appendix C.3 — required for the positional row mapping "
            f"back onto SheetName's data)"
        )

    if rule_sheet_name and sheet_exists(workbook, rule_sheet_name):
        source_cols = _columns_of(workbook, rule_sheet_name)
        if source_key_column and _resolve_column_name(source_cols, source_key_column) is None:
            errors.append(
                f"ai_itemcategoryfit: source_key_column '{source_key_column}' "
                f"not found in sheet '{rule_sheet_name}'"
            )
        if source_text_column and _resolve_column_name(source_cols, source_text_column) is None:
            errors.append(
                f"ai_itemcategoryfit: source_text_column '{source_text_column}' "
                f"not found in sheet '{rule_sheet_name}'"
            )

    if reference_sheet and not sheet_exists(workbook, reference_sheet):
        errors.append(
            f"ai_itemcategoryfit: reference_sheet '{reference_sheet}' not "
            f"found in workbook"
        )
    elif reference_sheet:
        ref_cols = _columns_of(workbook, reference_sheet)
        if reference_key_column and _resolve_column_name(ref_cols, reference_key_column) is None:
            errors.append(
                f"ai_itemcategoryfit: reference_key_column "
                f"'{reference_key_column}' not found in sheet '{reference_sheet}'"
            )
        if reference_text_column and _resolve_column_name(ref_cols, reference_text_column) is None:
            errors.append(
                f"ai_itemcategoryfit: reference_text_column "
                f"'{reference_text_column}' not found in sheet '{reference_sheet}'"
            )

    return errors


def ai_itemcategoryfit(context: dict) -> list:
    cfg      = context.get("technical_config", {})
    workbook = context.get("workbook")
    df       = context.get("worksheet_data")  # SheetName's data == source_sheet (C.3)
    ai_check = context.get("ai_check")
    row_ids  = context.get("row_ids")

    if df is None or workbook is None or ai_check is None:
        raise ValueError(
            "ai_itemcategoryfit: worksheet_data, workbook and ai_check are required"
        )
    if row_ids is None:
        row_ids = list(range(2, len(df) + 2))

    prompt                 = cfg.get("prompt", "")
    source_key_column      = cfg.get("source_key_column", "")
    source_text_column     = cfg.get("source_text_column", "")
    reference_sheet        = cfg.get("reference_sheet", "")
    reference_key_column   = cfg.get("reference_key_column", "")
    reference_text_column  = cfg.get("reference_text_column", "")

    _require(prompt, "prompt")
    _require(source_key_column, "source_key_column")
    _require(source_text_column, "source_text_column")
    _require(reference_sheet, "reference_sheet")
    _require(reference_key_column, "reference_key_column")
    _require(reference_text_column, "reference_text_column")

    resolved_source_key_col = _resolve_column_name(df.columns, source_key_column)
    if resolved_source_key_col is None:
        raise ValueError(
            f"ai_itemcategoryfit: source_key_column '{source_key_column}' "
            f"does not exist on the source worksheet"
        )
    resolved_source_text_col = _resolve_column_name(df.columns, source_text_column)
    if resolved_source_text_col is None:
        raise ValueError(
            f"ai_itemcategoryfit: source_text_column '{source_text_column}' "
            f"does not exist on the source worksheet"
        )

    ref_df = _sheet_to_df(workbook, reference_sheet)

    resolved_ref_key_col = _resolve_column_name(ref_df.columns, reference_key_column)
    if resolved_ref_key_col is None:
        raise ValueError(
            f"ai_itemcategoryfit: reference_key_column '{reference_key_column}' "
            f"does not exist on sheet '{reference_sheet}'"
        )
    resolved_ref_text_col = _resolve_column_name(ref_df.columns, reference_text_column)
    if resolved_ref_text_col is None:
        raise ValueError(
            f"ai_itemcategoryfit: reference_text_column '{reference_text_column}' "
            f"does not exist on sheet '{reference_sheet}'"
        )

    reference_lookup = _build_lookup(ref_df, resolved_ref_key_col)

    # Step 5: full category-description list across every reference row —
    # Category Description only, never the key/ID column — added to the prompt.
    full_reference_text_list = [
        _str(v) for v in ref_df[resolved_ref_text_col].tolist() if not _is_empty(v)
    ]
    full_prompt = _build_prompt(prompt, full_reference_text_list)

    # The two values go to the AI each under its column name. If both
    # columns happen to have the same name, the reference one gets its
    # sheet name in front, so neither value is lost.
    item_key     = str(resolved_source_text_col)
    category_key = str(resolved_ref_text_col)
    if item_key.strip().lower() == category_key.strip().lower():
        category_key = f"{reference_sheet} {category_key}"

    # Default: rows not sent to the AI (steps 1-2) pass without an issue.
    results: list = [True] * len(df)

    # --- Steps 1-4: decide which rows have something to check ---
    rows_to_check: list[tuple[int, dict]] = []
    position_of: dict[int, int] = {}

    for pos, (_, row_data) in enumerate(df.iterrows()):
        key_value = _str(row_data.get(resolved_source_key_col)).strip()

        if _is_empty(key_value):
            continue  # step 1: empty key -> pass, no issue

        ref_row = reference_lookup.get(_normalize_key(key_value))
        if ref_row is None:
            continue  # step 2: key not found in reference -> pass, no issue

        row_number = row_ids[pos]
        position_of[row_number] = pos
        rows_to_check.append((row_number, {
            item_key:     _str(row_data.get(resolved_source_text_col)),
            category_key: _str(ref_row.get(resolved_ref_text_col)),
        }))

    # --- Step 6: one call for all rows (FS 6.8) ---
    answer = ai_check(rows_to_check, full_prompt)

    # --- Steps 7-8: result -> return value (FS 6.8 table) ---
    for row_number, (status, text) in answer.items():
        pos = position_of[row_number]
        if status == PASSED:
            results[pos] = True
        elif status == FAILED:
            results[pos] = (False, text)
        else:
            results[pos] = (None, text)

    return results


def _build_prompt(prompt: str, categories: list[str]) -> str:
    lines = [str(prompt).strip(), "", CATEGORY_LIST_HEADING]
    lines.extend(f"- {c}" for c in categories)
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _sheet_to_df(workbook, sheet_name: str) -> pd.DataFrame:
    if not sheet_exists(workbook, sheet_name):
        raise ValueError(f"ai_itemcategoryfit: sheet '{sheet_name}' not found in workbook")
    from workbook.excel_utils import sheet_to_dataframe, get_sheet
    df = sheet_to_dataframe(get_sheet(workbook, sheet_name))
    df.columns = [str(c).strip() for c in df.columns]
    return df


def _columns_of(workbook, sheet_name: str) -> set[str]:
    if not sheet_exists(workbook, sheet_name):
        return set()
    from workbook.excel_utils import get_headers, get_sheet
    return set(get_headers(get_sheet(workbook, sheet_name)).keys())


def _build_lookup(df: pd.DataFrame, key_column: str) -> dict[str, dict]:
    """Case-insensitive lookup: normalized key value -> row dict (FS section 9)."""
    lookup = {}
    for _, row in df.iterrows():
        key = _normalize_key(row.get(key_column, ""))
        if key:
            lookup[key] = row.to_dict()
    return lookup


def _normalize_key(value) -> str:
    return _str(value).strip().lower()


def _str(value) -> str:
    if value is None:
        return ""
    return str(value)


def _is_empty(value) -> bool:
    if value is None:
        return True
    if isinstance(value, float) and math.isnan(value):
        return True
    s = str(value).strip()
    return s == "" or s.lower() == "nan"


def _resolve_column_name(available_columns, wanted_name: str):
    """Case-insensitive column name resolution (FS section 9)."""
    target = str(wanted_name).strip().lower()
    for actual in available_columns:
        if str(actual).strip().lower() == target:
            return actual
    return None


def _require(value, param_name: str) -> None:
    if not value or str(value).strip() == "":
        raise ValueError(f"ai_itemcategoryfit: '{param_name}' is required in config")
