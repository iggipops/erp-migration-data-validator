"""
Validator side of the AI Validation Gateway contract (FS 2.6.3, 6.8, 8.6.4).

The validator never talks to an AI service. It uses an installed Python
package named `ai_validation_gateway` with two functions:

    ready() -> ReadyResult        ReadyResult.ok: bool, ReadyResult.reason: str
    check(rows, prompt) -> CheckResult
        rows:   list of (Excel row number, {column name: cell value})
        prompt: full instruction text, including any reference data
        CheckResult.results:               list of RowResult(row, status, text)
        CheckResult.ai_unavailable:        bool
        CheckResult.ai_unavailable_reason: str

    RowResult.status is one of PASSED / FAILED / NOT_CHECKED (below);
    RowResult.text is the comment for FAILED, the reason for NOT_CHECKED,
    and "" for PASSED.

This module holds everything the validator does around that contract:

- `check_gateway_ready()` — the Step 6 readiness check (FS 8.6.4).
- `AIRunState` — keeps the loaded gateway and the run-wide
  "AI unavailable for the rest of the run" flag (FS 6.8). One per run.
- `AICheck` — the `context["ai_check"]` callable given to an AI validation
  function (FS 7.2.3). One per AI rule. It sends the rows in one gateway
  call, checks the answer against the rows sent (the boundary check, FS 6.8)
  and records which rows were sent, so the AI dispatcher can set the rule
  status from these rows only.

The gateway is only duck-typed: any object with `ready()` and `check()`
returning objects with the attributes above will do (tests use fakes).
"""

import datetime as _dt
import importlib
import importlib.util
import math

from utils.logger import get_logger


GATEWAY_PACKAGE = "ai_validation_gateway"

# Row statuses, as worded in the FS (2.6.3) and exported by the gateway.
PASSED      = "passed"
FAILED      = "failed"
NOT_CHECKED = "not checked"
VALID_STATUSES = (PASSED, FAILED, NOT_CHECKED)


class GatewayContractError(Exception):
    """The gateway broke the contract (FS 6.8): the AI rule is failed."""


class AIRulePartialError(Exception):
    """
    Raised by the AI dispatcher after it has recorded all issues of a rule
    that ends `partial` (FS 6.8). The validation engine catches it to set
    the rule status. Carries rows_unchecked and (set by the engine)
    issue_count.
    """

    def __init__(self, message: str, rows_unchecked: int):
        super().__init__(message)
        self.rows_unchecked = rows_unchecked
        self.issue_count = 0


# ---------------------------------------------------------------------------
# Step 6 readiness check (FS 8.6.4)
# ---------------------------------------------------------------------------

def check_gateway_ready(package_name: str | None = None):
    """
    Find, import and ask the gateway whether it is ready.

    Returns (gateway, None) when ready, or (None, message) with the exact
    FS 8.6.4 message when not installed / not ready / ready() raised.
    `package_name` defaults to GATEWAY_PACKAGE (read at call time, so
    tests can point it at a fake).
    """
    package_name = package_name or GATEWAY_PACKAGE
    try:
        spec = importlib.util.find_spec(package_name)
    except (ImportError, ValueError):
        spec = None
    if spec is None:
        return None, "AI Validation Gateway is not installed"

    try:
        gateway = importlib.import_module(package_name)
    except Exception as exc:
        # Installed but cannot even be imported (for example a missing
        # dependency of the gateway) — reported as "not ready".
        return None, f"AI Validation Gateway is not ready: {_error_text(exc)}"

    try:
        answer = gateway.ready()
    except Exception as exc:
        return None, f"AI Validation Gateway is not ready: {_error_text(exc)}"

    ok = getattr(answer, "ok", None)
    if ok is True:
        return gateway, None
    if ok is False:
        reason = str(getattr(answer, "reason", "") or "").strip() or "no reason given"
        return None, f"AI Validation Gateway is not ready: {reason}"
    return None, (
        "AI Validation Gateway is not ready: ready() returned an answer "
        "the validator cannot read"
    )


def _error_text(exc: Exception) -> str:
    text = str(exc).strip()
    return text or type(exc).__name__


# ---------------------------------------------------------------------------
# Run-wide state (FS 6.8)
# ---------------------------------------------------------------------------

class AIRunState:
    """
    Kept by the validator for the whole run: the loaded gateway (None when
    no active AI rule exists, FS 3.4) and the "AI unavailable for the rest
    of the run" flag with the gateway's reason.
    """

    def __init__(self, gateway=None):
        self.gateway = gateway
        self.unavailable_reason: str | None = None

    @property
    def unavailable(self) -> bool:
        return self.unavailable_reason is not None

    def mark_unavailable(self, reason: str) -> None:
        if self.unavailable:
            return
        self.unavailable_reason = str(reason or "").strip() or "no reason given"
        # FS 6.8: one message, to console and log, at the moment it happens.
        get_logger().warning(
            f"AI unavailable for the rest of the run: {self.unavailable_reason}"
        )


# ---------------------------------------------------------------------------
# ai_check — one per AI rule (FS 6.8, 7.2.3)
# ---------------------------------------------------------------------------

class AICheck:
    """
    `context["ai_check"](rows, prompt)` for one AI rule.

    Returns {row number: (status, text)} for every row sent, after the
    boundary check. Raises GatewayContractError if the gateway breaks the
    contract, ValueError if the function passes bad rows or calls it twice.
    Whatever happens, the dispatcher reads `sent_rows` and `error`
    afterwards, so a function that catches the exception still cannot turn
    a broken answer into a passed rule.
    """

    def __init__(self, state: AIRunState, rule_code: str, allowed_rows):
        self.state        = state
        self.rule_code    = rule_code
        self.allowed_rows = set(allowed_rows)
        self.called       = False
        self.sent_rows: set[int] = set()
        self.error: str | None = None

    def __call__(self, rows, prompt):
        try:
            return self._run(rows, prompt)
        except Exception as exc:
            if self.error is None:
                self.error = _error_text(exc)
            raise

    def _run(self, rows, prompt):
        if self.called:
            raise ValueError("ai_check may be called only once per rule")
        self.called = True

        prepared = self._prepare_rows(rows)
        if not prepared:
            return {}  # FS 6.8: nothing to check, no gateway call

        if self.state.gateway is None:
            raise GatewayContractError("AI Validation Gateway is not loaded")
        if self.state.unavailable:
            raise GatewayContractError(
                f"AI unavailable for the rest of the run: {self.state.unavailable_reason}"
            )

        self.sent_rows = {row for row, _ in prepared}

        try:
            answer = self.state.gateway.check(prepared, str(prompt))
        except Exception as exc:
            raise GatewayContractError(
                f"AI Validation Gateway raised an error: {_error_text(exc)}"
            ) from exc

        # The flag is read first: even if the row results turn out to be
        # broken, a gateway that says "AI is gone" should stop later rules.
        if getattr(answer, "ai_unavailable", False) is True:
            self.state.mark_unavailable(getattr(answer, "ai_unavailable_reason", ""))

        return self._check_answer(answer)

    def _prepare_rows(self, rows) -> list[tuple[int, dict]]:
        """Check what the function passes and turn values into plain Python."""
        if not isinstance(rows, (list, tuple)):
            raise ValueError("ai_check: rows must be a list of (row number, values)")
        prepared: list[tuple[int, dict]] = []
        seen: set[int] = set()
        for item in rows:
            if not (isinstance(item, (list, tuple)) and len(item) == 2):
                raise ValueError("ai_check: each row must be (row number, values)")
            row, values = item
            if isinstance(row, bool) or not isinstance(row, int):
                raise ValueError(f"ai_check: row number {row!r} is not an integer")
            if row not in self.allowed_rows:
                raise ValueError(f"ai_check: row {row} is not a data row of the sheet")
            if row in seen:
                raise ValueError(f"ai_check: row {row} is given more than once")
            if not isinstance(values, dict):
                raise ValueError(f"ai_check: values of row {row} must be a dictionary")
            seen.add(row)
            prepared.append((row, {str(k): _plain(v) for k, v in values.items()}))
        return prepared

    def _check_answer(self, answer) -> dict[int, tuple[str, str]]:
        """Boundary check (FS 6.8). Never logs column values."""
        logger = get_logger()
        results = getattr(answer, "results", None)
        if not isinstance(results, (list, tuple)):
            raise GatewayContractError(
                "AI Validation Gateway returned no list of row results"
            )

        out: dict[int, tuple[str, str]] = {}
        repeated: set[int] = set()
        extra: set[int] = set()
        bad: list[str] = []

        for res in results:
            row    = getattr(res, "row", None)
            status = getattr(res, "status", None)
            text   = getattr(res, "text", "")
            text   = "" if text is None else str(text)

            if isinstance(row, bool) or not isinstance(row, int):
                bad.append(f"row number {row!r} is not an integer")
                continue
            if row not in self.sent_rows:
                extra.add(row)
                continue
            if row in out:
                repeated.add(row)
                continue
            if status not in VALID_STATUSES:
                bad.append(f"row {row}: status {status!r} is not valid")
            elif status == NOT_CHECKED and not text.strip():
                bad.append(f"row {row}: 'not checked' without a reason")
            out[row] = (status, text)

        missing = self.sent_rows - set(out)

        if missing or extra or repeated or bad:
            parts = []
            if missing:
                parts.append(f"missing rows {_rows(missing)}")
            if extra:
                parts.append(f"extra rows {_rows(extra)}")
            if repeated:
                parts.append(f"repeated rows {_rows(repeated)}")
            parts.extend(bad)
            message = "AI Validation Gateway broke the contract: " + "; ".join(parts)
            logger.error(f"  [{self.rule_code}] {message}")
            raise GatewayContractError(message)

        return out


def _rows(rows: set[int]) -> str:
    return ", ".join(str(r) for r in sorted(rows))


def _plain(value):
    """
    Plain Python values for the gateway (str, int, float, date/datetime,
    None): pandas/numpy types and NaN are converted.
    """
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return None
    # pandas Timestamp / NaT
    if type(value).__name__ == "NaTType":
        return None
    to_py = getattr(value, "to_pydatetime", None)
    if callable(to_py):
        return to_py()
    item = getattr(value, "item", None)  # numpy scalars (np.float64 is also a float)
    if type(value).__module__ == "numpy" and callable(item):
        try:
            v = item()
            if isinstance(v, float) and math.isnan(v):
                return None
            return v
        except Exception:
            pass
    if isinstance(value, (str, bool, int, float, _dt.date, _dt.datetime, _dt.time)):
        return value
    return str(value)
