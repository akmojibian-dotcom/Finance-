"""Write hours and payroll actuals into the monthly workbook.

Deliberately conservative: this fills the *input* cells the process document
calls "Manual entry" and touches nothing else.  Every formula, format, tab and
report block stays exactly as the finance team built it, and Excel recalculates
the model on open.  The workbook remains the system of record; this only stops
anyone retyping numbers into it.

Cells written
    ``Breakdown calc``  row 4 salary, row 5 benefits, row 7 monthly hours,
                        and the hours grid (rows 9..last, columns D..U)
    ``NYFL GL``         the raw Workday export, replacing the previous month's

Cells never written
    anything on ``NYFL-formulated``, ``Overhead Allocation-formulated``,
    ``Breakdown Report`` or any report block -- those are all formulas.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Sequence

import openpyxl
from openpyxl.utils import column_index_from_string

from . import layout as L
from .fastread import load_sheet

GL_HEADER_ROW = 1
GL_COL_BUDGET_DATE = 3
GL_COL_ACCOUNTING_DATE = 4
GL_COL_LEDGER_ACCOUNT = 5
GL_COL_JOURNAL_SOURCE = 6
GL_COL_EMPLOYEE = 9
GL_COL_AMOUNT = 14
GL_COL_INDEX = 17           # Q, mirrors the ledger account
GL_COL_CLEAN_SUPPLIER = 18  # R, the name the SUMIFS match on
GL_COL_MONTH_NUM = 20       # T
GL_COL_MONTH = 21           # U
GL_COL_FISCAL_YEAR = 22     # V
from .gl import GLLine, PayrollActuals
from .model import Employee, TimesheetGrid


@dataclass
class WriteReport:
    hours_written: int = 0
    hours_cleared: int = 0
    employees_written: list[str] = field(default_factory=list)
    employees_missing_column: list[str] = field(default_factory=list)
    gl_rows_written: int = 0

    def summary(self) -> str:
        parts = [
            f"{self.hours_written} hour cells written",
            f"{self.hours_cleared} cleared",
            f"{len(self.employees_written)} employee columns updated",
        ]
        if self.gl_rows_written:
            parts.append(f"{self.gl_rows_written} GL rows replaced")
        if self.employees_missing_column:
            parts.append(
                f"NO COLUMN for {', '.join(self.employees_missing_column)}"
            )
        return "; ".join(parts)


def fill_workbook(
    template: str | Path,
    destination: str | Path,
    layout: L.BreakdownLayout,
    grid: TimesheetGrid,
    actuals: PayrollActuals | None = None,
    monthly_hours: dict[str, float] | None = None,
    gl_lines: Sequence[GLLine] | None = None,
) -> WriteReport:
    """Copy the template to ``destination`` with this month's inputs filled in."""

    workbook = openpyxl.load_workbook(template, data_only=False)
    sheet = workbook[L.BREAKDOWN_SHEET]
    report = WriteReport()

    _clear_and_write_hours(sheet, layout, grid, report)

    if actuals is not None:
        _write_actuals(sheet, layout, actuals, monthly_hours or {}, report)

    if gl_lines is not None:
        report.gl_rows_written = _write_gl(workbook, gl_lines)

    # Cached values are now stale by construction; make Excel rebuild them.
    workbook.calculation.fullCalcOnLoad = True

    Path(destination).parent.mkdir(parents=True, exist_ok=True)
    workbook.save(destination)
    workbook.close()
    return report


def _clear_and_write_hours(
    sheet, layout: L.BreakdownLayout, grid: TimesheetGrid, report: WriteReport
) -> None:
    for name, letter in layout.employee_columns.items():
        col = column_index_from_string(letter)
        for row in layout.rows:
            cell = sheet.cell(row.row, col)
            hours = grid.get(name, row.row)
            if hours:
                cell.value = round(hours, 2)
                report.hours_written += 1
            elif cell.value is not None:
                cell.value = None
                report.hours_cleared += 1


def _write_actuals(
    sheet,
    layout: L.BreakdownLayout,
    actuals: PayrollActuals,
    monthly_hours: dict[str, float],
    report: WriteReport,
) -> None:
    for name, letter in layout.employee_columns.items():
        col = column_index_from_string(letter)
        salary = actuals.salary.get(name)
        benefits = actuals.benefits.get(name)
        if salary is None and benefits is None:
            continue
        # Rows 4 and 5 are formulas for the "Formula" columns, which mirror the
        # NYFL tab; only overwrite the ones the process calls manual entry.
        if str(sheet.cell(1, col).value or "").strip().casefold() == "manual":
            sheet.cell(L.SALARY_ROW, col).value = round(salary or 0.0, 2)
            sheet.cell(L.BENEFITS_ROW, col).value = round(benefits or 0.0, 2)
        if name in monthly_hours:
            sheet.cell(L.MONTHLY_HOURS_ROW, col).value = monthly_hours[name]
        report.employees_written.append(name)

    known = {L._clean(name) for name in layout.employee_columns}
    for name in actuals.employees():
        if L._clean(name) in known:
            continue
        if actuals.salary.get(name) or actuals.benefits.get(name):
            report.employees_missing_column.append(name)


def _write_gl(workbook, gl_lines: Sequence[GLLine]) -> int:
    """Replace the ``NYFL GL`` tab with a fresh Workday export.

    The tab's helper columns (Q..V) are formulas in the template.  They are
    written here as literal values instead, because the SUMIFS on the NYFL tab
    read them and openpyxl cannot evaluate a formula it has just written.  The
    values follow exactly the same rules -- see :mod:`salloc.gl`.
    """

    sheet = workbook[L.GL_SHEET]

    # Drop the previous month's rows, keeping the header.
    if sheet.max_row > GL_HEADER_ROW:
        sheet.delete_rows(GL_HEADER_ROW + 1, sheet.max_row - GL_HEADER_ROW)

    for offset, line in enumerate(gl_lines):
        row = GL_HEADER_ROW + 1 + offset
        sheet.cell(row, GL_COL_ACCOUNTING_DATE).value = line.accounting_date
        sheet.cell(row, GL_COL_BUDGET_DATE).value = line.accounting_date
        sheet.cell(row, GL_COL_LEDGER_ACCOUNT).value = line.account
        sheet.cell(row, GL_COL_JOURNAL_SOURCE).value = line.journal_source
        sheet.cell(row, GL_COL_EMPLOYEE).value = line.employee
        sheet.cell(row, GL_COL_AMOUNT).value = line.amount
        # Helper columns, as values rather than the template's formulas.
        sheet.cell(row, GL_COL_INDEX).value = line.account
        sheet.cell(row, GL_COL_CLEAN_SUPPLIER).value = line.employee
        sheet.cell(row, GL_COL_MONTH_NUM).value = line.month
        sheet.cell(row, GL_COL_MONTH).value = line.accounting_date.strftime("%b")
        sheet.cell(row, GL_COL_FISCAL_YEAR).value = line.fiscal_year

    return len(gl_lines)


def read_breakdown_sheet(path: str | Path, data_only: bool = True):
    """The Breakdown calc grid alone, without parsing the 8k-row GL tab."""
    return load_sheet(path, L.BREAKDOWN_SHEET, data_only=data_only)


def make_resolver(path: str | Path, data_only: bool = True):
    """Look up a cell on another sheet, loading that sheet at most once.

    Needed because a workbook this tool has written carries formulas with no
    cached values until Excel opens it, and some employee headings are
    cross-sheet references.
    """

    cache: dict[str, object] = {}

    def resolve(sheet_name: str, row: int, column: int):
        if sheet_name not in cache:
            try:
                cache[sheet_name] = load_sheet(path, sheet_name, data_only=data_only)
            except KeyError:
                cache[sheet_name] = None
        sheet = cache[sheet_name]
        return None if sheet is None else sheet.cell(row, column).value

    return resolve


def read_layout_and_employees(
    path: str | Path,
) -> tuple[L.BreakdownLayout, list[Employee]]:
    """Layout plus current salary/benefits, read from cached values."""

    sheet = read_breakdown_sheet(path, data_only=True)
    layout = L.read_breakdown_layout(
        sheet,
        resolver=make_resolver(path),
        formula_sheet=read_breakdown_sheet(path, data_only=False),
    )
    return layout, L.read_employees(sheet, layout)


def read_layout_with_formulas(path: str | Path) -> L.BreakdownLayout:
    """Layout including the SUM ranges, which only exist in the formulas."""

    formulas = read_breakdown_sheet(path, data_only=False)
    return L.read_breakdown_layout(
        formulas,
        resolver=make_resolver(path, data_only=True),
        formula_sheet=formulas,
    )
