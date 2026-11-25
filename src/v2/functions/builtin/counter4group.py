import pandas as pd

from workbook.excel_utils import is_empty


REQUIRED_PARAMS = ["grouping_columns"]


def counter4group(context: dict) -> list:
    """
    Generate a counter that resets within each group, sorted within the group.

    Expected context keys:
        worksheet_data  : pd.DataFrame
        technical_config: dict
            grouping_columns : list[str]  — columns that define group boundaries
            sort_columns     : list[str]  — columns to sort by within each group
                                            (ascending, applied before counting)

    Rows with an empty value (FS 6.1 / 2.5.2) in at least one grouping
    column get an empty counter cell (None) and are left out of numbering;
    all other rows are numbered as if those rows were not there (FS 7.1.3).
    Empty values in sort columns don't exclude a row — it sorts last
    within its group.
    """
    params           = context.get("technical_config", {})
    grouping_columns = params.get("grouping_columns", [])
    sort_columns     = params.get("sort_columns", [])

    # Handle both string (single value) and list (multiple values)
    if isinstance(grouping_columns, str):
        grouping_columns = [grouping_columns] if grouping_columns else []
    if isinstance(sort_columns, str):
        sort_columns = [sort_columns] if sort_columns else []

    df = context.get("worksheet_data")
    if df is None:
        raise ValueError("COUNTER4GROUP: worksheet_data not available in context")

    if not grouping_columns:
        raise ValueError("COUNTER4GROUP: 'grouping_columns' parameter is required")

    # Validate columns exist
    for col in grouping_columns + sort_columns:
        if col not in df.columns:
            raise ValueError(f"COUNTER4GROUP: column '{col}' not found in worksheet")

    # Rows with an empty value in any grouping column get no counter (FS 7.1.3)
    has_empty_key = df[grouping_columns].apply(lambda col: col.map(_is_empty_key)).any(axis=1)

    # Work on a copy of the rows to number, with their position in df
    working = df.loc[~has_empty_key.to_numpy()].copy()
    working["_position"] = [i for i, empty in enumerate(has_empty_key) if not empty]

    if sort_columns:
        # Empty sort values (FS 6.1: also blank text and "nan") sort last
        working = working.sort_values(
            by=grouping_columns + sort_columns,
            kind="stable",
            key=lambda col: col.mask(col.map(_is_empty_key)) if col.name in sort_columns else col,
        )

    # Generate cumcount within each group (0-based → +1 for 1-based)
    counters = working.groupby(grouping_columns, sort=False).cumcount() + 1

    result = [None] * len(df)
    for position, counter in zip(working["_position"], counters):
        result[position] = int(counter)
    return result


def _is_empty_key(value) -> bool:
    """Empty per FS 6.1 / 2.5.2, plus pandas missing markers (NaN, NA, NaT)."""
    try:
        if pd.isna(value):
            return True
    except (TypeError, ValueError):
        pass
    return is_empty(value)
