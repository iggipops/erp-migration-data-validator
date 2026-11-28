import pandas as pd
import pytest
from functions.builtin.counter4group import counter4group


def test_counter_resets_per_group():
    df = pd.DataFrame({"Warehouse": ["WH1", "WH1", "WH2", "WH1"], "Item": ["A", "B", "C", "D"]})
    ctx = {"worksheet_data": df, "technical_config": {"grouping_columns": ["Warehouse"]}}
    result = counter4group(ctx)
    assert result == [1, 2, 1, 3]


def test_sort_columns_applied_within_group():
    df = pd.DataFrame({
        "Warehouse": ["WH1", "WH1", "WH1"],
        "Priority":  [3, 1, 2],
    })
    ctx = {
        "worksheet_data": df,
        "technical_config": {"grouping_columns": ["Warehouse"], "sort_columns": ["Priority"]},
    }
    result = counter4group(ctx)
    # Original row order preserved in output, but counter reflects sorted-by-Priority rank
    # row0 (Priority=3) -> rank 3, row1 (Priority=1) -> rank 1, row2 (Priority=2) -> rank 2
    assert result == [3, 1, 2]


def test_missing_grouping_columns_raises():
    df = pd.DataFrame({"A": [1]})
    with pytest.raises(ValueError):
        counter4group({"worksheet_data": df, "technical_config": {}})


def test_unknown_column_raises():
    df = pd.DataFrame({"A": [1]})
    with pytest.raises(ValueError):
        counter4group({"worksheet_data": df, "technical_config": {"grouping_columns": ["NoSuchColumn"]}})


def test_string_param_normalized_to_list():
    df = pd.DataFrame({"Warehouse": ["WH1", "WH1"]})
    ctx = {"worksheet_data": df, "technical_config": {"grouping_columns": "Warehouse"}}
    assert counter4group(ctx) == [1, 2]


def test_counter_values_are_python_ints_not_floats():
    """Regression: cumcount() can promote the result to float64 (e.g. when
    pandas needs a common dtype); the returned counters must always be
    plain ints, matching the documented 1-based integer counter (FS 7.1.3)."""
    df = pd.DataFrame({"Warehouse": ["WH1", "WH1", "WH2", "WH1"], "Item": ["A", "B", "C", "D"]})
    ctx = {"worksheet_data": df, "technical_config": {"grouping_columns": ["Warehouse"]}}
    result = counter4group(ctx)
    assert all(isinstance(v, int) for v in result)
    assert not any(isinstance(v, float) for v in result)


# --- Empty values in grouping / sort columns (FS 7.1.3) ---------------------

def _ctx(df, grouping, sort=None):
    params = {"grouping_columns": grouping}
    if sort is not None:
        params["sort_columns"] = sort
    return {"worksheet_data": df, "technical_config": params}


def test_empty_in_first_grouping_column_leaves_counter_empty():
    """Regression: an empty grouping value made the whole rule fail with
    pandas IntCastingNaNError. Now only that row's counter is empty; the
    other rows are numbered as if it were not there."""
    df = pd.DataFrame({
        "ItemId":    ["A", None, "A", "", "B", "  ", "A", float("nan"), "nan"],
        "Warehouse": ["W1"] * 9,
    })
    result = counter4group(_ctx(df, ["ItemId", "Warehouse"]))
    # the text "nan" is a value (FS 6.1, audit finding 4): its own group
    assert result == [1, None, 2, None, 1, None, 3, None, 1]


def test_empty_in_second_grouping_column_leaves_counter_empty():
    df = pd.DataFrame({
        "ItemId":    ["A", "A", "A", "A", "B"],
        "Warehouse": ["W1", None, "W1", "", "W1"],
        "Date":      [3, 1, 2, 4, 1],
    })
    result = counter4group(_ctx(df, ["ItemId", "Warehouse"], ["Date"]))
    # Rows 1 and 3 excluded; rows 0 and 2 form group (A, W1), sorted by Date: row2=1, row0=2
    assert result == [2, None, 1, None, 1]


def test_empty_only_in_sort_column_still_numbered_and_sorted_last():
    df = pd.DataFrame({
        "ItemId": ["A", "A", "A", "B"],
        "Date":   [2, None, 1, None],
    })
    result = counter4group(_ctx(df, ["ItemId"], ["Date"]))
    # Every row has a counter; within A the empty Date sorts last
    assert result == [2, 3, 1, 1]
    assert all(isinstance(v, int) for v in result)


def test_blank_text_in_sort_column_sorts_last_nan_text_is_a_value():
    """FS 7.1.3: an empty value (6.1) in a sort column sorts after the
    non-empty values. Blank text and spaces only are empty; the text "nan"
    is a value and sorts as text (audit finding 4)."""
    df = pd.DataFrame({
        "ItemId": ["A", "A", "A", "A", "A"],
        "Date":   ["b", "", "a", "nan", "  "],
    })
    result = counter4group(_ctx(df, ["ItemId"], ["Date"]))
    # a=1, b=2, nan=3, then the two empty values in their original order
    assert result == [2, 4, 1, 3, 5]


def test_no_empty_values_unchanged_behaviour():
    df = pd.DataFrame({
        "ItemId":    ["A", "B", "A", "A", "B"],
        "Warehouse": ["W1", "W1", "W2", "W1", "W1"],
        "Date":      [5, 2, 1, 3, 1],
    })
    result = counter4group(_ctx(df, ["ItemId", "Warehouse"], ["Date"]))
    assert result == [2, 2, 1, 1, 1]
    assert all(type(v) is int for v in result)


def test_all_grouping_values_empty_gives_all_empty_counters():
    df = pd.DataFrame({"ItemId": [None, "", "  "]})
    assert counter4group(_ctx(df, ["ItemId"])) == [None, None, None]
