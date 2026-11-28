"""
Small shared value-parsing helpers used across config loading and
function/validator parameter handling.
"""
from typing import Any

_TRUE_STRINGS  = {"true", "yes", "1"}
_FALSE_STRINGS = {"false", "no", "0"}


def parse_bool(value: Any, *, field_name: str = "value") -> bool:
    """
    Coerce a config/parameter value to bool.

    A plain Python bool is returned as-is. A string is matched
    case-insensitively (after stripping whitespace) against
    true/false, yes/no, 1/0 — this covers values that arrive as text,
    e.g. a quoted YAML scalar ("false") or a FunctionArguments cell
    ("trim=false"), where Python's own bool("false") would otherwise
    evaluate to True. Any other value falls back to bool(value).

    Raises ValueError with `field_name` in the message if a string
    value doesn't match any recognized boolean spelling.
    """
    if isinstance(value, bool):
        return value
    if isinstance(value, str):
        normalized = value.strip().lower()
        if normalized in _TRUE_STRINGS:
            return True
        if normalized in _FALSE_STRINGS:
            return False
        raise ValueError(
            f"{field_name}: cannot interpret '{value}' as a boolean "
            f"(expected one of: true/false, yes/no, 1/0)"
        )
    return bool(value)

# ExternalFiles.CSVDelimiter (FS 5.1, 8.3.1): visible symbols, or words.
# Space and tab are accepted only as words — they are invisible in a cell,
# and the cell value is trimmed, so a lone space or tab reads as empty.
CSV_DELIMITER_SYMBOLS = {",", ";", "|", ":"}
CSV_DELIMITER_WORDS = {
    "comma": ",", "semicolon": ";", "pipe": "|",
    "colon": ":", "space": " ", "tab": "\t",
}


def resolve_csv_delimiter(value: Any) -> str | None:
    """
    Map a CSVDelimiter cell value to the actual delimiter character, or
    None if the value is empty or not supported. Words are case-insensitive.
    """
    if value is None:
        return None
    text = str(value).strip()
    if text in CSV_DELIMITER_SYMBOLS:
        return text
    return CSV_DELIMITER_WORDS.get(text.lower())


def sequence_sort_key(rule: dict) -> tuple:
    """
    Sort key for rules by SequenceNum that never raises. A missing or
    non-numeric SequenceNum sorts last; metadata validation reports the
    real problem where it applies (FS 8.6.1).
    """
    try:
        return (0, float(rule.get("SequenceNum")))
    except (TypeError, ValueError):
        return (1, 0.0)
