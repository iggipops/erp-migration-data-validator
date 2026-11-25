"""
Builds the context object passed to enrichment and CUSTOM/AI validation
functions (FS 7.2.3). One place, so both callers stay in step.
"""

import pandas as pd


def collect_strings(obj) -> list[str]:
    """Recursively collect every string value in a config dict/list."""
    names = []
    if isinstance(obj, str):
        names.append(obj)
    elif isinstance(obj, list):
        for item in obj:
            names.extend(collect_strings(item))
    elif isinstance(obj, dict):
        for v in obj.values():
            names.extend(collect_strings(v))
    return names


def build_named_columns(
    df: pd.DataFrame, technical_config: dict, all_columns: bool
) -> dict[str, list]:
    """
    Dictionary of column name -> list of values (FS 7.2.3).

    all_columns=False (enrichment): only the columns whose names appear in
    technical_config. all_columns=True (CUSTOM/AI validation): every column
    of the worksheet.

    In both cases a column is stored under its real name and also under the
    spelling used in technical_config, matched case-insensitively (FS 9),
    so a function can look a column up the way its config writes it.
    """
    named: dict[str, list] = {}
    if all_columns:
        for col in df.columns:
            named[col] = df[col].tolist()

    lower_to_actual = {str(col).strip().lower(): col for col in df.columns}
    for name in collect_strings(technical_config):
        actual = lower_to_actual.get(name.strip().lower())
        if actual is None:
            continue
        if actual not in named:
            named[actual] = df[actual].tolist()
        if name != actual and name not in named:
            named[name] = df[actual].tolist()
    return named


def build_context(
    df: pd.DataFrame, technical_config: dict, workbook, config, all_columns: bool
) -> dict:
    return {
        "worksheet_data":   df,
        "named_columns":    build_named_columns(df, technical_config, all_columns),
        "technical_config": technical_config,
        "workbook":         workbook,
        "config":           config,
        "row_ids":          list(range(2, len(df) + 2)),
    }
