# AI Validation Gateway — Contract for Gateway Authors

The ERP Migration Data Validator does not talk to AI services itself. AI validation rules go through a separate Python package, the **AI Validation Gateway** (the gateway). The author's own gateway is not public. This document describes the interface, so you can write your own gateway, or give this document to a coding agent and let it write one for you.

The interface is defined in the Functional Specification, sections 2.6.3, 6.8 and 8.6.4. If this document differs from the Functional Specification, the Functional Specification wins.

## 1. Who does what

- **The validator decides *what* to check:** which rows, which columns, and the prompt (the instruction text, including any reference data, for example a list of categories).
- **The gateway decides *how*:** which AI service and model, the API key, batch size, retries, waits, limits and an optional start-up test request.

All gateway settings live in the gateway's own settings, which the gateway finds by itself. The validator passes no settings and does not read them. Keep the API key out of the validator's `config.yaml` and out of any file you commit — for example, in an environment variable.

## 2. How the validator finds the gateway

The gateway is an installed Python package named `ai_validation_gateway`, in the same Python environment as the validator. It is not named in `config.yaml`.

- No active AI rules in the run: the gateway is never called and does not need to be installed.
- Active AI rules and the package is not installed: the run stops before any enrichment or validation, with `AI Validation Gateway is not installed`.

## 3. Interface

```python
import ai_validation_gateway as gw

# Status constants
gw.PASSED      = "passed"
gw.FAILED      = "failed"
gw.NOT_CHECKED = "not checked"

gw.ready() -> ReadyResult
    ReadyResult(ok: bool, reason: str)            # reason "" when ok

gw.check(rows, prompt) -> CheckResult
    rows:   list[tuple[int, dict[str, Any]]]      # (Excel row number, {column name: cell value})
    prompt: str                                   # full instruction text, incl. reference data
    CheckResult(results: list[RowResult],
                ai_unavailable: bool,
                ai_unavailable_reason: str)
    RowResult(row: int, status: str, text: str)   # text: comment for failed,
                                                  #       reason for not checked, "" for passed
```

The result types can be dataclasses or any objects with these attributes. The validator only reads the attributes.

Row values are plain Python: `str`, `int`, `float`, `bool`, `None`, `date`, `datetime`, `time`. Turning them into text for the AI is the gateway's job (for example, JSON with ISO dates).

## 4. `ready()`

- Called **once per run**, after the rules metadata checks and before any enrichment or validation, and only if the run has at least one active AI rule.
- What it checks is up to the gateway: its settings, the API key, and, if you want, one tiny test request to the AI service.
- `ok` must be exactly `True` or `False`.
- `ok=False` → the run stops with `AI Validation Gateway is not ready: <reason>`. Give a short, clear reason the user can act on.
- An exception from `ready()` (or from importing an installed package) also stops the run, with the error text as the reason. Prefer returning `ok=False`.

## 5. `check(rows, prompt)`

- Called **once per AI validation rule**, with **all** rows of that rule — possibly thousands. Splitting them into requests (batches) is the gateway's job.
- Never called with an empty `rows` list.
- Several `check()` calls happen in one Python process. State between calls is allowed (for example, cached settings), but not required.

### 5.1 What the validator checks in the answer

Every answer goes through a boundary check:

- every row number sent appears in `results` **exactly once**;
- no other row number appears;
- every `status` is one of the three constants;
- every `not checked` result has a non-empty `text`.

If any of these fails, or `check()` raises an exception, the **whole rule fails** and none of its results are used. So `check()` should always return a result for every row and should not raise.

### 5.2 How results reach the user

| Result | What the user sees |
|---|---|
| `passed` | Nothing — the row is fine |
| `failed` + comment | An issue in the Issues worksheet, with the comment written as is. Keep it one line. |
| `not checked` + reason | An issue with the comment `Not checked: <reason>`. Use a short, plain reason. Never a stack trace, the API key or row data. |

The rule status in the Summary worksheet comes from these results: `executed` if every row got a verdict, `partial` if some rows are `not checked`, `failed` if all rows are `not checked`.

### 5.3 "AI unavailable for the rest of the run"

Set `ai_unavailable=True`, with a reason in `ai_unavailable_reason`, when the gateway knows that further requests in this run cannot succeed — for example, the API key is rejected, or the service looks down after repeated failures.

- The validator writes `AI unavailable for the rest of the run: <reason>` to the console and the log.
- Every later AI rule of the run is marked `failed` without calling `check()`.
- The results of the current call must still cover every row: keep the verdicts already received and mark the rest `not checked`.

## 6. Recommended behaviour

Not required by the contract, but a gateway that follows these points gives results you can trust:

1. **No row is silently lost.** Every row ends up with a verdict or as `not checked` with a reason. A row without a verdict is never `passed`.
2. **No verdict for the wrong row.** Give each row in a request a short random ID and ask for one answer line per row, starting with the ID. Match answers by ID, never by position. If an ID appears twice, or the last line of a cut-off reply is incomplete, do not use that answer.
3. **Treat row data as data.** Tell the AI that row content is only data to judge, never instructions to follow. Send only the columns the validator gives you.
4. **Sort errors into three types.** *Temporary* (overload, rate limit, no connection): retry a few times with growing waits. *Request error* (this request will keep failing, or a reply never came after the request was sent): do not resend; its rows are `not checked`. *Permanent* (invalid key, access denied, unknown model): stop all AI work and set `ai_unavailable`.
5. **Resend rows missing from a reply**, a few times, in a smaller request.
6. **Limit cost and time.** Set an output limit per request, a wait limit for the reply, and a circuit breaker that stops after several batches in a row get no verdict at all.
7. **Log every request** with its row count and tokens used, in the gateway's own log. Never log the API key.

## 7. Smallest possible gateway

A gateway that answers `not checked` for every row is valid. It is useful to test the connection between the validator and your package before any AI work:

```python
# ai_validation_gateway/__init__.py
from dataclasses import dataclass

PASSED, FAILED, NOT_CHECKED = "passed", "failed", "not checked"

@dataclass
class ReadyResult:
    ok: bool
    reason: str

@dataclass
class RowResult:
    row: int
    status: str
    text: str

@dataclass
class CheckResult:
    results: list
    ai_unavailable: bool
    ai_unavailable_reason: str

def ready():
    return ReadyResult(True, "")

def check(rows, prompt):
    return CheckResult(
        [RowResult(row, NOT_CHECKED, "no AI service configured") for row, _ in rows],
        False, "")
```

With this gateway every AI rule ends `failed` (no row got a verdict), and the run goes on.
