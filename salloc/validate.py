"""Reconciliation checks -- the part that used to be done by eye.

Each check returns ``Finding`` objects at one of three levels:

``error``    the month is not reconciled; do not submit.
``warning``  the numbers add up but something needs a human decision.
``info``     worth knowing, no action implied.

The checks are grouped by the question they answer:

* did every dollar of payroll get allocated?  (``check_pay_placed``)
* does each grant column settle to zero?      (``check_grant_residuals``)
* did Clockify data reach the grid intact?    (``check_unmapped``, ``check_hours``)
* is the workbook's own wiring still sound?   (``check_row_ranges``,
  ``check_duplicate_grants``)
"""

from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass
from typing import Iterable, Sequence

from openpyxl.utils import column_index_from_string, get_column_letter

from .engine import normalise_grant
from .layout import BreakdownLayout
from .model import AllocationResult, AllocationRow, Employee, TimesheetGrid

ERROR = "error"
WARNING = "warning"
INFO = "info"


@dataclass(frozen=True)
class Finding:
    level: str
    check: str
    message: str
    amount: float | None = None

    def __str__(self) -> str:
        money = f"  [{self.amount:,.2f}]" if self.amount is not None else ""
        return f"{self.level.upper():<7} {self.check:<22} {self.message}{money}"


def check_pay_placed(
    employees: Sequence[Employee],
    rows: Sequence[AllocationRow],
    result: AllocationResult,
    tolerance: float = 0.01,
) -> list[Finding]:
    """Every dollar in the GL must land on a billable study line.

    A gap here is almost always someone with payroll but no Clockify hours --
    the single most common reason a grant column will not settle.
    """

    by_row = {r.row: r for r in rows}
    findings: list[Finding] = []
    for emp in employees:
        if emp.is_placeholder or not emp.total_pay:
            continue
        placed = sum(
            c.total
            for c in result.cells_for(emp.name)
            if by_row[c.row].kind == "study"
        )
        gap = emp.total_pay - placed
        if abs(gap) <= tolerance:
            continue
        totals = result.employee_totals.get(emp.name)
        reason = (
            "no hours recorded"
            if not totals or not totals.total_hours
            else "hours recorded only on overhead lines"
            if not totals.study_hours
            else "partial allocation"
        )
        findings.append(
            Finding(
                ERROR,
                "pay-placed",
                f"{emp.name}: {reason}; GL {emp.total_pay:,.2f} vs allocated "
                f"{placed:,.2f}",
                gap,
            )
        )
    return findings


def check_grant_residuals(
    result: AllocationResult,
    expected: dict[str, float] | None = None,
    tolerance: float = 0.01,
) -> list[Finding]:
    """Compare allocated dollars per grant against an expected figure.

    ``expected`` is normally the grant balance the GL reports for the period.
    With nothing to compare against, the totals are reported for the record.
    """

    findings: list[Finding] = []
    if not expected:
        for grant, total in sorted(result.grant_totals.items()):
            findings.append(
                Finding(INFO, "grant-total", f"{grant}", round(total.total, 2))
            )
        return findings

    for grant, want in sorted(expected.items()):
        got = result.grant_totals.get(grant)
        diff = (got.total if got else 0.0) - want
        if abs(diff) > tolerance:
            findings.append(
                Finding(
                    ERROR,
                    "grant-residual",
                    f"{grant}: allocated {(got.total if got else 0.0):,.2f} vs "
                    f"expected {want:,.2f}",
                    diff,
                )
            )
    return findings


def check_unmapped(
    unmapped_projects: Iterable[tuple[str, float]],
    unmapped_users: Iterable[tuple[str, float]],
) -> list[Finding]:
    """Clockify names with no home in the workbook."""

    findings: list[Finding] = []
    for name, hours in sorted(unmapped_projects, key=lambda x: -x[1]):
        findings.append(
            Finding(
                ERROR,
                "unmapped-project",
                f"Clockify project {name!r} has no matching study row "
                f"({hours:,.2f} h would be dropped)",
            )
        )
    for name, hours in sorted(unmapped_users, key=lambda x: -x[1]):
        findings.append(
            Finding(
                ERROR,
                "unmapped-user",
                f"Clockify user {name!r} has no employee column "
                f"({hours:,.2f} h would be dropped)",
            )
        )
    return findings


def check_hours(
    employees: Sequence[Employee],
    result: AllocationResult,
    tolerance: float = 0.01,
) -> list[Finding]:
    """Flag hours that look wrong before they distort an hourly rate.

    An employee's contracted monthly hours are a sanity bound, not a rule:
    overtime and time in lieu are normal.  A large excess is still worth a
    look, and zero hours against real pay is always an error.
    """

    findings: list[Finding] = []
    for emp in employees:
        totals = result.employee_totals.get(emp.name)
        if totals is None or emp.is_placeholder:
            continue
        if emp.total_pay and not totals.total_hours:
            findings.append(
                Finding(
                    ERROR,
                    "hours-missing",
                    f"{emp.name}: paid {emp.total_pay:,.2f} but logged no hours",
                    emp.total_pay,
                )
            )
            continue
        if totals.total_hours and not totals.study_hours:
            findings.append(
                Finding(
                    WARNING,
                    "hours-overhead-only",
                    f"{emp.name}: all {totals.total_hours:,.2f} h are overhead, "
                    "so nothing can be billed to a grant",
                )
            )
        if emp.monthly_hours and totals.total_hours > emp.monthly_hours * 1.25:
            findings.append(
                Finding(
                    WARNING,
                    "hours-excess",
                    f"{emp.name}: {totals.total_hours:,.2f} h logged against "
                    f"{emp.monthly_hours:,.2f} contracted",
                )
            )
    return findings


# Y..BK hold the per-employee salary and benefit dollars, each of the form
# =IFERROR(D$4*(D13/D$133),0) -- the middle reference must point at its own row.
_ALLOCATION_FORMULA = re.compile(
    r"IFERROR\(\s*[A-Z]{1,3}\$?\d+\s*\*\s*\(\s*[A-Z]{1,3}\$?(\d+)\s*/"
)
_DOLLAR_BLOCK_FIRST_COL = "Y"
_DOLLAR_BLOCK_LAST_COL = "BK"


def check_formula_targets(
    formula_sheet, layout: BreakdownLayout
) -> list[Finding]:
    """Catch allocation formulas that point at the wrong row.

    Inserting a study row rewrites most references correctly but not all, and
    a cell left pointing at its old row silently duplicates another study's
    dollars.  The result still reconciles -- the totals are unchanged -- so
    nothing in the workbook flags it; it shows up only as an inflated study on
    the report a PI reads.
    """

    findings: list[Finding] = []
    first = column_index_from_string(_DOLLAR_BLOCK_FIRST_COL)
    last = column_index_from_string(_DOLLAR_BLOCK_LAST_COL)

    for row in layout.rows:
        for col in range(first, last + 1):
            formula = formula_sheet.cell(row.row, col).value
            if not isinstance(formula, str):
                continue
            match = _ALLOCATION_FORMULA.search(formula)
            if not match or int(match.group(1)) == row.row:
                continue
            findings.append(
                Finding(
                    ERROR,
                    "formula-target",
                    f"{get_column_letter(col)}{row.row} on {row.study!r} reads "
                    f"hours from row {match.group(1)}, duplicating another "
                    "study's dollars",
                )
            )
    return findings


def check_row_ranges(layout: BreakdownLayout) -> list[Finding]:
    """Has the workbook's hard-coded arithmetic drifted from its own rows?

    ``Total Hours`` and ``Total Hours - overhead`` are literal ``SUM(D9:D129)``
    ranges that have to be re-pointed by hand whenever a study is inserted.
    This compares them against the rows actually present.
    """

    findings: list[Finding] = []
    rows = layout.rows
    if not rows:
        return findings

    first, last = rows[0].row, rows[-1].row
    if layout.formula_total_range:
        start, end = layout.formula_total_range
        excluded = [r.row for r in rows if not r.counts_toward_total]
        expected_end = min(excluded) - 1 if excluded else last
        if (start, end) != (first, expected_end):
            findings.append(
                Finding(
                    ERROR,
                    "range-drift",
                    f"'Total Hours' sums rows {start}-{end} but the grid runs "
                    f"{first}-{expected_end}; hours outside that range are "
                    "silently excluded",
                )
            )

    if layout.formula_overhead_range and layout.overhead_start_row:
        start, end = layout.formula_overhead_range
        overhead = [r.row for r in rows if r.kind == "overhead" and r.counts_toward_total]
        if overhead and (start, end) != (min(overhead), max(overhead)):
            findings.append(
                Finding(
                    ERROR,
                    "range-drift",
                    f"'Total Hours - overhead' sums rows {start}-{end} but the "
                    f"overhead block runs {min(overhead)}-{max(overhead)}",
                )
            )
    return findings


def check_duplicate_grants(
    rows: Sequence[AllocationRow], grid: TimesheetGrid
) -> list[Finding]:
    """A grant on several study rows is only safe while one row carries hours.

    The NYFL tab reaches the grid with ``VLOOKUP``, which stops at the first
    matching row.  When a second row for the same grant starts collecting
    hours, those dollars quietly stop being billed.
    """

    by_grant: dict[str, list[AllocationRow]] = defaultdict(list)
    for row in rows:
        grant = normalise_grant(row.grant)
        if grant:
            by_grant[grant].append(row)

    findings: list[Finding] = []
    for grant, grant_rows in sorted(by_grant.items()):
        if len(grant_rows) < 2:
            continue
        with_hours = [
            r for r in grant_rows if any(grid.get(e, r.row) for e in grid.employees())
        ]
        if len(with_hours) > 1:
            first = min(r.row for r in grant_rows)
            lost = [r for r in with_hours if r.row != first]
            findings.append(
                Finding(
                    ERROR,
                    "duplicate-grant",
                    f"{grant} has hours on rows "
                    f"{[r.row for r in with_hours]}; the NYFL VLOOKUP reads only "
                    f"row {first}, so "
                    f"{', '.join(repr(r.study) for r in lost)} will not be billed",
                )
            )
        elif with_hours:
            findings.append(
                Finding(
                    INFO,
                    "duplicate-grant",
                    f"{grant} appears on rows {[r.row for r in grant_rows]}; "
                    f"only row {with_hours[0].row} ({with_hours[0].study!r}) has "
                    "hours, so the VLOOKUP is correct for now",
                )
            )
    return findings


def run_all(
    layout: BreakdownLayout,
    employees: Sequence[Employee],
    grid: TimesheetGrid,
    result: AllocationResult,
    unmapped_projects: Iterable[tuple[str, float]] = (),
    unmapped_users: Iterable[tuple[str, float]] = (),
    expected_grants: dict[str, float] | None = None,
    tolerance: float = 0.01,
    formula_sheet=None,
) -> list[Finding]:
    findings: list[Finding] = []
    findings += check_unmapped(unmapped_projects, unmapped_users)
    findings += check_hours(employees, result, tolerance)
    findings += check_pay_placed(employees, layout.rows, result, tolerance)
    findings += check_grant_residuals(result, expected_grants, tolerance)
    findings += check_row_ranges(layout)
    findings += check_duplicate_grants(layout.rows, grid)
    if formula_sheet is not None:
        findings += check_formula_targets(formula_sheet, layout)
    return findings


def worst_level(findings: Sequence[Finding]) -> str:
    if any(f.level == ERROR for f in findings):
        return ERROR
    if any(f.level == WARNING for f in findings):
        return WARNING
    return INFO
