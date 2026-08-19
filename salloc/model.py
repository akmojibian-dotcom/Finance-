"""Core data structures shared by the loader, engine and validators.

The vocabulary here mirrors the workbook so that anyone who knows the
spreadsheet can read the code:

* an *allocation row* is one line of the ``Breakdown calc`` grid -- either a
  study (billable) or an overhead line (vacation, admin meetings, lunch ...);
* an *employee* is one of the ``Manual``/``Formula`` columns D..U;
* *hours* are the cells at the intersection, which is what Clockify feeds.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Iterable, Literal

RowKind = Literal["study", "overhead"]


@dataclass(frozen=True)
class AllocationRow:
    """One line of the Breakdown calc grid."""

    row: int
    """1-based worksheet row, used to keep results traceable to the workbook."""

    study: str
    """Column C -- the study/activity name that Clockify projects map onto."""

    grant: str | None = None
    """Column B -- the UBC grant / PHSA account the study bills to."""

    pi: str | None = None
    """Column A section marker, carried down from the block header."""

    kind: RowKind = "study"

    counts_toward_total: bool = True
    """False for lines the workbook deliberately drops from total hours
    (unpaid vacation), so that they neither dilute the hourly rate nor draw
    salary."""

    @property
    def key(self) -> str:
        return f"{self.row}:{self.study}"


@dataclass(frozen=True)
class Employee:
    """One employee column, with the payroll actuals the GL reports."""

    name: str
    salary: float = 0.0
    benefits: float = 0.0
    monthly_hours: float | None = None
    column: str | None = None
    """Worksheet column letter, when the employee came from a workbook."""

    @property
    def total_pay(self) -> float:
        return self.salary + self.benefits

    @property
    def is_placeholder(self) -> bool:
        return self.name.startswith("NewName_")


@dataclass
class TimesheetGrid:
    """Hours by (employee name, allocation row), i.e. the Clockify payload."""

    hours: dict[tuple[str, int], float] = field(default_factory=dict)

    def get(self, employee: str, row: int) -> float:
        return self.hours.get((employee, row), 0.0)

    def add(self, employee: str, row: int, hours: float) -> None:
        if not hours:
            return
        self.hours[(employee, row)] = self.hours.get((employee, row), 0.0) + hours

    def employees(self) -> set[str]:
        return {emp for emp, _ in self.hours}

    def total(self) -> float:
        return sum(self.hours.values())


@dataclass(frozen=True)
class CellAllocation:
    """Dollars attributed to one (employee, row) pair.

    ``direct_*`` is the employee's own pay spread by hours worked on the line.
    ``overhead_*`` is that employee's overhead pool, re-spread across the study
    lines in proportion to their billable hours.  Overhead lines never receive
    an overhead re-spread, which is why those fields stay at zero for them.
    """

    employee: str
    row: int
    hours: float
    direct_salary: float
    direct_benefits: float
    overhead_salary: float = 0.0
    overhead_benefits: float = 0.0

    @property
    def salary(self) -> float:
        return self.direct_salary + self.overhead_salary

    @property
    def benefits(self) -> float:
        return self.direct_benefits + self.overhead_benefits

    @property
    def total(self) -> float:
        return self.salary + self.benefits


@dataclass
class EmployeeTotals:
    """Per-employee subtotals, mirroring Breakdown calc rows 133-135."""

    employee: str
    total_hours: float = 0.0
    study_hours: float = 0.0
    overhead_hours: float = 0.0
    salary: float = 0.0
    benefits: float = 0.0
    overhead_salary: float = 0.0
    overhead_benefits: float = 0.0

    @property
    def hourly_rate(self) -> float:
        if not self.total_hours:
            return 0.0
        return (self.salary + self.benefits) / self.total_hours


@dataclass
class GrantTotal:
    """What lands on one grant / account column of the NYFL tab."""

    grant: str
    salary: float = 0.0
    benefits: float = 0.0

    @property
    def total(self) -> float:
        return self.salary + self.benefits


@dataclass
class AllocationResult:
    period: str
    cells: list[CellAllocation] = field(default_factory=list)
    employee_totals: dict[str, EmployeeTotals] = field(default_factory=dict)
    grant_totals: dict[str, GrantTotal] = field(default_factory=dict)

    def cells_for(self, employee: str) -> Iterable[CellAllocation]:
        return (c for c in self.cells if c.employee == employee)

    @property
    def allocated_salary(self) -> float:
        return sum(c.salary for c in self.cells)

    @property
    def allocated_benefits(self) -> float:
        return sum(c.benefits for c in self.cells)
