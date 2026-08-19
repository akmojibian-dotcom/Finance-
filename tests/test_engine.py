"""Engine behaviour, on numbers small enough to check by hand."""

from __future__ import annotations

import pytest

from salloc.engine import allocate, unallocated_by_employee
from salloc.model import AllocationRow, Employee, TimesheetGrid

STUDY_A = AllocationRow(row=9, study="Study A", grant="GR001", pi="Rayment")
STUDY_B = AllocationRow(row=10, study="Study B", grant="GR002", pi="Rayment")
ADMIN = AllocationRow(row=20, study="Admin Meetings", kind="overhead")
UNPAID = AllocationRow(
    row=21, study="Vacation - Unpaid", kind="overhead", counts_toward_total=False
)
ROWS = [STUDY_A, STUDY_B, ADMIN, UNPAID]


def grid_of(**by_row: float) -> TimesheetGrid:
    grid = TimesheetGrid()
    for key, hours in by_row.items():
        grid.add("Casey", int(key.lstrip("r")), hours)
    return grid


def test_pay_is_spread_by_hours_then_overhead_is_reallocated():
    # 100 hours: 60 on A, 20 on B, 20 on admin. $1,000 salary + $200 benefits.
    employee = Employee(name="Casey", salary=1000.0, benefits=200.0)
    grid = grid_of(r9=60, r10=20, r20=20)

    result = allocate(ROWS, [employee], grid)
    by_row = {c.row: c for c in result.cells}

    # Direct pass: 60% / 20% / 20% of salary.
    assert by_row[9].direct_salary == pytest.approx(600.0)
    assert by_row[10].direct_salary == pytest.approx(200.0)
    assert by_row[20].direct_salary == pytest.approx(200.0)

    # The $200 that landed on admin is re-spread over the 80 study hours,
    # i.e. 3:1 between A and B.
    assert by_row[9].overhead_salary == pytest.approx(150.0)
    assert by_row[10].overhead_salary == pytest.approx(50.0)
    assert by_row[20].overhead_salary == pytest.approx(0.0)


def test_every_dollar_lands_on_a_study_line():
    employee = Employee(name="Casey", salary=1000.0, benefits=200.0)
    grid = grid_of(r9=60, r10=20, r20=20)

    result = allocate(ROWS, [employee], grid)
    study_total = sum(
        c.total for c in result.cells if c.row in {STUDY_A.row, STUDY_B.row}
    )
    assert study_total == pytest.approx(1200.0)


def test_excluded_lines_draw_no_pay_and_do_not_dilute_the_rate():
    employee = Employee(name="Casey", salary=1000.0, benefits=0.0)
    with_unpaid = allocate(ROWS, [employee], grid_of(r9=50, r10=50, r21=40))
    without = allocate(ROWS, [employee], grid_of(r9=50, r10=50))

    unpaid_cell = next(c for c in with_unpaid.cells if c.row == UNPAID.row)
    assert unpaid_cell.total == pytest.approx(0.0)

    a_with = next(c for c in with_unpaid.cells if c.row == STUDY_A.row)
    a_without = next(c for c in without.cells if c.row == STUDY_A.row)
    assert a_with.total == pytest.approx(a_without.total)


def test_no_hours_means_no_allocation_and_a_visible_gap():
    employee = Employee(name="Casey", salary=500.0, benefits=100.0)
    result = allocate(ROWS, [employee], TimesheetGrid())

    assert result.cells == []
    assert unallocated_by_employee([employee], result)["Casey"] == pytest.approx(600.0)


def test_all_hours_on_overhead_bills_nothing_to_a_grant():
    employee = Employee(name="Casey", salary=800.0, benefits=0.0)
    result = allocate(ROWS, [employee], grid_of(r20=10))

    assert result.grant_totals == {}
    admin = next(c for c in result.cells if c.row == ADMIN.row)
    assert admin.direct_salary == pytest.approx(800.0)
    assert admin.overhead_salary == pytest.approx(0.0)


def test_grant_totals_sum_every_row_carrying_the_code():
    # The workbook's VLOOKUP would stop at the first row; the engine does not.
    rows = [
        AllocationRow(row=9, study="First", grant="GR001"),
        AllocationRow(row=15, study="Second", grant="GR001"),
    ]
    employee = Employee(name="Casey", salary=1000.0, benefits=0.0)
    grid = TimesheetGrid()
    grid.add("Casey", 9, 25)
    grid.add("Casey", 15, 75)

    result = allocate(rows, [employee], grid)
    assert result.grant_totals["GR001"].total == pytest.approx(1000.0)


def test_grant_codes_are_matched_despite_stray_whitespace():
    rows = [
        AllocationRow(row=9, study="First", grant="GR039456 "),
        AllocationRow(row=10, study="Second", grant="GR039456\xa0"),
    ]
    employee = Employee(name="Casey", salary=100.0, benefits=0.0)
    grid = TimesheetGrid()
    grid.add("Casey", 9, 5)
    grid.add("Casey", 10, 5)

    result = allocate(rows, [employee], grid)
    assert list(result.grant_totals) == ["GR039456"]
