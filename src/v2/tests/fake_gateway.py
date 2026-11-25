"""
Fake AI Validation Gateways for tests (FS 2.6.3).

FakeGateway answers like a real gateway would: it has ready() and
check(rows, prompt), and returns objects with the contract's attributes.
Its behaviour is set per test:

    FakeGateway()                                  every row passed
    FakeGateway(verdicts={26: ("failed", "x")})    given rows get given results
    FakeGateway(mode="missing")                    drops the first row
    FakeGateway(mode="extra")                      adds an unknown row
    FakeGateway(mode="duplicate")                  repeats the first row
    FakeGateway(mode="bad_status")                 status not in the contract
    FakeGateway(mode="empty_reason")               'not checked' with no reason
    FakeGateway(mode="raise")                      check() raises
    FakeGateway(unavailable="quota exhausted")     sets the run-wide flag
    FakeGateway(ready_ok=False, ready_reason="x")  ready() says not ready
    FakeGateway(ready_raises="boom")               ready() raises

It records every check() call in `calls` as (rows, prompt).
"""
from dataclasses import dataclass, field

PASSED      = "passed"
FAILED      = "failed"
NOT_CHECKED = "not checked"


@dataclass
class ReadyResult:
    ok: bool
    reason: str = ""


@dataclass
class RowResult:
    row: int
    status: str
    text: str = ""


@dataclass
class CheckResult:
    results: list = field(default_factory=list)
    ai_unavailable: bool = False
    ai_unavailable_reason: str = ""


class FakeGateway:

    def __init__(self, verdicts=None, mode=None, unavailable=None,
                 ready_ok=True, ready_reason="", ready_raises=None):
        self.verdicts     = verdicts or {}
        self.mode         = mode
        self.unavailable  = unavailable
        self.ready_ok     = ready_ok
        self.ready_reason = ready_reason
        self.ready_raises = ready_raises
        self.calls: list = []
        self.ready_calls = 0

    def ready(self):
        self.ready_calls += 1
        if self.ready_raises:
            raise RuntimeError(self.ready_raises)
        return ReadyResult(ok=self.ready_ok, reason=self.ready_reason)

    def check(self, rows, prompt):
        self.calls.append((rows, prompt))
        if self.mode == "raise":
            raise RuntimeError("connection reset")

        results = []
        for row, _values in rows:
            status, text = self.verdicts.get(row, (PASSED, ""))
            results.append(RowResult(row=row, status=status, text=text))

        if self.mode == "missing" and results:
            results = results[1:]
        elif self.mode == "extra":
            results.append(RowResult(row=99999, status=PASSED))
        elif self.mode == "duplicate" and results:
            results.append(results[0])
        elif self.mode == "bad_status" and results:
            results[0] = RowResult(row=results[0].row, status="maybe")
        elif self.mode == "empty_reason" and results:
            results[0] = RowResult(row=results[0].row, status=NOT_CHECKED, text="  ")

        return CheckResult(
            results=results,
            ai_unavailable=self.unavailable is not None,
            ai_unavailable_reason=self.unavailable or "",
        )
