"""Workday GL export -> payroll actuals per employee.

This replaces steps 1-3 of the process document (paste the GL, refresh the
pivot, copy column A into the NYFL tab).  The derived columns the workbook adds
by formula are reproduced here:

===================  ==============================================
Workbook column      Rule
===================  ==============================================
R  Clean Supplier    ``SUBSTITUTE(I, " (Former Worker)", "")``
T  MonthNum          ``MONTH(accounting_date)``
U  Month             ``TEXT(accounting_date, "Mmm")``
V  Fiscal Year       April-March, labelled ``FYyyyy/yyyy``
===================  ==============================================

Salary and benefits are split by ledger account: ``5010``/``5020`` are pay,
``5100`` is benefits.  Anything else is carried through as ``other`` so it
shows up in the reconciliation instead of disappearing.
"""

from __future__ import annotations

import datetime as dt
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable, Iterator

import openpyxl

SALARY_PREFIXES = ("5010", "5020")
BENEFIT_PREFIXES = ("5100",)
FORMER_WORKER_SUFFIX = " (Former Worker)"

# Column positions in the Workday "NYFL GL" export, 1-based.
COL_ACCOUNTING_DATE = 4
COL_LEDGER_ACCOUNT = 5
COL_JOURNAL_SOURCE = 6
COL_EMPLOYEE = 9
COL_AMOUNT = 14
HEADER_ROW = 1


@dataclass(frozen=True)
class GLLine:
    employee: str
    account: str
    amount: float
    accounting_date: dt.date
    journal_source: str | None = None

    @property
    def month(self) -> int:
        return self.accounting_date.month

    @property
    def fiscal_year(self) -> str:
        year = self.accounting_date.year
        start = year if self.accounting_date.month >= 4 else year - 1
        return f"FY{start}/{start + 1}"

    @property
    def bucket(self) -> str:
        if self.account.startswith(SALARY_PREFIXES):
            return "salary"
        if self.account.startswith(BENEFIT_PREFIXES):
            return "benefits"
        return "other"


@dataclass
class PayrollActuals:
    """Salary / benefits per employee, already filtered to one period."""

    fiscal_year: str
    months: tuple[int, ...]
    salary: dict[str, float] = field(default_factory=lambda: defaultdict(float))
    benefits: dict[str, float] = field(default_factory=lambda: defaultdict(float))
    other: dict[str, float] = field(default_factory=lambda: defaultdict(float))

    def employees(self) -> list[str]:
        return sorted(set(self.salary) | set(self.benefits) | set(self.other))

    def total(self) -> float:
        return sum(self.salary.values()) + sum(self.benefits.values())


def clean_supplier(name: object) -> str:
    text = str(name or "").replace("\xa0", " ").strip()
    if text.endswith(FORMER_WORKER_SUFFIX):
        text = text[: -len(FORMER_WORKER_SUFFIX)]
    return text.strip()


def read_gl_sheet(worksheet) -> Iterator[GLLine]:
    """Yield GL lines from a worksheet laid out like the ``NYFL GL`` tab."""

    for row in worksheet.iter_rows(min_row=HEADER_ROW + 1, values_only=True):
        employee = clean_supplier(_at(row, COL_EMPLOYEE))
        account = str(_at(row, COL_LEDGER_ACCOUNT) or "").strip()
        date_value = _as_date(_at(row, COL_ACCOUNTING_DATE))
        amount = _as_float(_at(row, COL_AMOUNT))
        if not employee or not account or date_value is None or amount is None:
            continue
        yield GLLine(
            employee=employee,
            account=account,
            amount=amount,
            accounting_date=date_value,
            journal_source=_str_or_none(_at(row, COL_JOURNAL_SOURCE)),
        )


def read_gl_workbook(path: str | Path, sheet: str = "NYFL GL") -> list[GLLine]:
    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        return list(read_gl_sheet(workbook[sheet]))
    finally:
        workbook.close()


def summarise(
    lines: Iterable[GLLine], fiscal_year: str, months: Iterable[int]
) -> PayrollActuals:
    """Collapse GL lines to per-employee salary and benefits for a period.

    ``months`` is a set of calendar month numbers, so a single month and a
    year-to-date roll-up use the same call.
    """

    wanted = tuple(sorted(set(months)))
    actuals = PayrollActuals(fiscal_year=fiscal_year, months=wanted)
    for line in lines:
        if line.fiscal_year != fiscal_year or line.month not in wanted:
            continue
        bucket = getattr(actuals, line.bucket)
        bucket[line.employee] += line.amount
    for bucket in (actuals.salary, actuals.benefits, actuals.other):
        for name, value in list(bucket.items()):
            bucket[name] = round(value, 2)
    return actuals


def fiscal_year_for(year: int, month: int) -> str:
    start = year if month >= 4 else year - 1
    return f"FY{start}/{start + 1}"


def fiscal_months_to_date(month: int) -> tuple[int, ...]:
    """April through ``month`` inclusive, in fiscal order."""
    order = [4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2, 3]
    return tuple(order[: order.index(month) + 1])


def _at(row: tuple, column: int):
    index = column - 1
    return row[index] if index < len(row) else None


def _as_date(value: object) -> dt.date | None:
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if isinstance(value, str):
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%m/%d/%Y"):
            try:
                return dt.datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                continue
    return None


def _as_float(value: object) -> float | None:
    if isinstance(value, (int, float)):
        return float(value)
    if isinstance(value, str):
        text = value.replace(",", "").replace("$", "").strip()
        if text.startswith("(") and text.endswith(")"):
            text = "-" + text[1:-1]
        try:
            return float(text)
        except ValueError:
            return None
    return None


def _str_or_none(value: object) -> str | None:
    text = str(value or "").strip()
    return text or None
