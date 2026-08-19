"""The allocation math, lifted out of the workbook into testable Python.

Reading the ``Breakdown calc`` and ``Overhead Allocation-formulated`` tabs, the
whole model is four steps per employee:

1.  ``total_hours``  = every hour Clockify recorded that month, minus the lines
    the workbook excludes (unpaid vacation).
2.  ``direct``       = pay spread over *all* lines by ``hours / total_hours``.
    Overhead lines therefore absorb a share of pay proportional to time spent
    on them.
3.  ``overhead pool`` = the slice of pay that landed on overhead lines in
    step 2, i.e. ``pay * overhead_hours / total_hours``.
4.  ``overhead``     = that pool re-spread across the *study* lines only, by
    ``study_hours_on_line / total_study_hours``.

Steps 3 and 4 collapse to a single expression, which is what this module
computes directly::

    overhead_on_line = pay * (overhead_hours / total_hours)
                           * (line_hours / study_hours)

A grant column on the NYFL tab is then the sum of direct + overhead dollars
over every row carrying that grant code.
"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Sequence

from .model import (
    AllocationResult,
    AllocationRow,
    CellAllocation,
    Employee,
    EmployeeTotals,
    GrantTotal,
    TimesheetGrid,
)


def normalise_grant(grant: str | None) -> str | None:
    """Grant codes arrive with stray spaces and non-breaking spaces."""
    if grant is None:
        return None
    cleaned = str(grant).replace("\xa0", " ").replace("​", "").strip()
    return cleaned or None


def allocate(
    rows: Sequence[AllocationRow],
    employees: Sequence[Employee],
    grid: TimesheetGrid,
    period: str = "",
) -> AllocationResult:
    """Spread each employee's salary and benefits across the grid."""

    study_rows = [r for r in rows if r.kind == "study"]
    counted_rows = [r for r in rows if r.counts_toward_total]
    counted_study_rows = [r for r in study_rows if r.counts_toward_total]
    counted_overhead_rows = [
        r for r in rows if r.kind == "overhead" and r.counts_toward_total
    ]

    result = AllocationResult(period=period)

    for emp in employees:
        totals = EmployeeTotals(employee=emp.name)
        totals.total_hours = sum(grid.get(emp.name, r.row) for r in counted_rows)
        totals.study_hours = sum(
            grid.get(emp.name, r.row) for r in counted_study_rows
        )
        totals.overhead_hours = sum(
            grid.get(emp.name, r.row) for r in counted_overhead_rows
        )

        # Guard the two divisions the workbook wraps in IFERROR(...,0).
        direct_rate_sal = (
            emp.salary / totals.total_hours if totals.total_hours else 0.0
        )
        direct_rate_ben = (
            emp.benefits / totals.total_hours if totals.total_hours else 0.0
        )

        # The pool of pay that settled on overhead lines in the direct pass.
        totals.overhead_salary = direct_rate_sal * totals.overhead_hours
        totals.overhead_benefits = direct_rate_ben * totals.overhead_hours

        oh_rate_sal = (
            totals.overhead_salary / totals.study_hours if totals.study_hours else 0.0
        )
        oh_rate_ben = (
            totals.overhead_benefits / totals.study_hours
            if totals.study_hours
            else 0.0
        )

        for row in rows:
            hours = grid.get(emp.name, row.row)
            if not hours:
                continue

            if row.counts_toward_total:
                direct_salary = direct_rate_sal * hours
                direct_benefits = direct_rate_ben * hours
            else:
                # Excluded lines draw no pay: they are outside total_hours, so
                # the workbook's hours/total ratio never reaches them.
                direct_salary = direct_benefits = 0.0

            if row.kind == "study" and row.counts_toward_total:
                overhead_salary = oh_rate_sal * hours
                overhead_benefits = oh_rate_ben * hours
            else:
                overhead_salary = overhead_benefits = 0.0

            result.cells.append(
                CellAllocation(
                    employee=emp.name,
                    row=row.row,
                    hours=hours,
                    direct_salary=direct_salary,
                    direct_benefits=direct_benefits,
                    overhead_salary=overhead_salary,
                    overhead_benefits=overhead_benefits,
                )
            )

        totals.salary = emp.salary
        totals.benefits = emp.benefits
        result.employee_totals[emp.name] = totals

    result.grant_totals = _roll_up_by_grant(rows, result.cells)
    return result


def _roll_up_by_grant(
    rows: Sequence[AllocationRow], cells: Sequence[CellAllocation]
) -> dict[str, GrantTotal]:
    by_row = {r.row: r for r in rows}
    totals: dict[str, GrantTotal] = {}

    for cell in cells:
        row = by_row.get(cell.row)
        grant = normalise_grant(row.grant if row else None)
        if grant is None:
            continue
        bucket = totals.setdefault(grant, GrantTotal(grant=grant))
        bucket.salary += cell.salary
        bucket.benefits += cell.benefits

    return totals


def roll_up_by_pi(
    rows: Sequence[AllocationRow], result: AllocationResult
) -> dict[str, dict[str, float]]:
    """Study / overhead dollars per principal investigator.

    Reproduces the ``Studies`` and ``Overhead`` report blocks near the bottom
    of ``Breakdown calc``, but derives each PI's rows from the column A section
    markers instead of the hard-coded ranges the workbook uses.
    """

    by_row = {r.row: r for r in rows}
    out: dict[str, dict[str, float]] = defaultdict(
        lambda: {"studies": 0.0, "overhead": 0.0, "hours": 0.0}
    )

    for cell in result.cells:
        row = by_row.get(cell.row)
        if row is None or row.kind != "study" or not row.pi:
            continue
        bucket = out[row.pi]
        bucket["studies"] += cell.direct_salary + cell.direct_benefits
        bucket["overhead"] += cell.overhead_salary + cell.overhead_benefits
        bucket["hours"] += cell.hours

    return dict(out)


def unallocated_by_employee(
    employees: Sequence[Employee], result: AllocationResult
) -> dict[str, float]:
    """Pay that the grid failed to place, per employee.

    Non-zero means the employee has payroll in the GL but no (or partial)
    Clockify hours -- the single most common cause of a NYFL column that will
    not settle to zero.
    """

    placed: dict[str, float] = defaultdict(float)
    for cell in result.cells:
        placed[cell.employee] += cell.total

    return {
        emp.name: round(emp.total_pay - placed.get(emp.name, 0.0), 6)
        for emp in employees
    }
