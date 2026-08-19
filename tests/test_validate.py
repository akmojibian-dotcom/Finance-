"""The checks that decide whether a month may be submitted."""

from __future__ import annotations

from salloc import validate as V
from salloc.engine import allocate
from salloc.layout import BreakdownLayout
from salloc.model import AllocationRow, Employee, TimesheetGrid

STUDY = AllocationRow(row=9, study="Study One", grant="GR001")
STUDY_2 = AllocationRow(row=15, study="Study Two", grant="GR001")
ADMIN = AllocationRow(row=20, study="Admin Meetings", kind="overhead")
UNPAID = AllocationRow(
    row=21, study="Vacation - Unpaid", kind="overhead", counts_toward_total=False
)


def layout_of(rows, total_range=None, overhead_range=None) -> BreakdownLayout:
    layout = BreakdownLayout()
    layout.rows = list(rows)
    layout.overhead_start_row = next(
        (r.row for r in rows if r.kind == "overhead"), None
    )
    layout.formula_total_range = total_range
    layout.formula_overhead_range = overhead_range
    return layout


def test_pay_with_no_hours_is_an_error_naming_the_reason():
    employee = Employee(name="Casey", salary=100.0, benefits=10.0)
    result = allocate([STUDY, ADMIN], [employee], TimesheetGrid())
    findings = V.check_pay_placed([employee], [STUDY, ADMIN], result)

    assert [f.level for f in findings] == [V.ERROR]
    assert "no hours recorded" in findings[0].message


def test_hours_only_on_overhead_is_flagged_as_unbillable():
    employee = Employee(name="Casey", salary=100.0, benefits=0.0)
    grid = TimesheetGrid()
    grid.add("Casey", ADMIN.row, 10)
    result = allocate([STUDY, ADMIN], [employee], grid)

    levels = {f.check for f in V.check_hours([employee], result)}
    assert "hours-overhead-only" in levels


def test_a_fully_allocated_month_raises_nothing():
    employee = Employee(name="Casey", salary=100.0, benefits=20.0, monthly_hours=150)
    grid = TimesheetGrid()
    grid.add("Casey", STUDY.row, 100)
    grid.add("Casey", ADMIN.row, 20)
    rows = [STUDY, ADMIN]
    result = allocate(rows, [employee], grid)

    findings = V.check_pay_placed([employee], rows, result) + V.check_hours(
        [employee], result
    )
    assert findings == []


def test_range_drift_is_caught_when_a_sum_stops_short():
    rows = [STUDY, STUDY_2, ADMIN, UNPAID]
    # The workbook still sums to row 19, missing the admin line entirely.
    layout = layout_of(rows, total_range=(9, 19), overhead_range=(20, 20))
    findings = V.check_row_ranges(layout)

    assert any(f.check == "range-drift" for f in findings)
    assert all(f.level == V.ERROR for f in findings)


def test_correct_ranges_raise_nothing():
    rows = [STUDY, STUDY_2, ADMIN, UNPAID]
    layout = layout_of(rows, total_range=(9, 20), overhead_range=(20, 20))
    assert V.check_row_ranges(layout) == []


def test_duplicate_grant_is_info_while_only_one_row_has_hours():
    grid = TimesheetGrid()
    grid.add("Casey", STUDY.row, 10)
    findings = V.check_duplicate_grants([STUDY, STUDY_2], grid)

    assert [f.level for f in findings] == [V.INFO]


def test_duplicate_grant_becomes_an_error_once_both_rows_have_hours():
    grid = TimesheetGrid()
    grid.add("Casey", STUDY.row, 10)
    grid.add("Casey", STUDY_2.row, 4)
    findings = V.check_duplicate_grants([STUDY, STUDY_2], grid)

    assert [f.level for f in findings] == [V.ERROR]
    assert "will not be billed" in findings[0].message


def test_unmapped_clockify_names_block_the_run():
    findings = V.check_unmapped([("New Study", 12.0)], [("New Person", 3.0)])
    assert [f.level for f in findings] == [V.ERROR, V.ERROR]
    assert V.worst_level(findings) == V.ERROR


def test_allocation_formula_pointing_at_another_row_is_caught():
    import openpyxl

    from salloc.validate import check_formula_targets

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    layout = layout_of([STUDY, STUDY_2])
    # Y9 is correct; Y15 was left pointing at row 9 after an insertion.
    sheet["Y9"] = "=IFERROR(D$4*(D9/D$133),0)"
    sheet["Y15"] = "=IFERROR(D$4*(D9/D$133),0)"

    findings = check_formula_targets(sheet, layout)
    assert len(findings) == 1
    assert findings[0].level == V.ERROR
    assert "Y15" in findings[0].message and "row 9" in findings[0].message


def test_correctly_pointed_formulas_raise_nothing():
    import openpyxl

    from salloc.validate import check_formula_targets

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet["Y9"] = "=IFERROR(D$4*(D9/D$133),0)"
    sheet["Y15"] = "=IFERROR(D$4*(D15/D$133),0)"

    assert check_formula_targets(sheet, layout_of([STUDY, STUDY_2])) == []
