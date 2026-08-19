"""Layout discovery, on a miniature workbook shaped like the real one."""

from __future__ import annotations

import openpyxl
import pytest

from salloc.layout import read_breakdown_layout, read_employees

STUDIES = [
    ("Rayment", "GR001", "Study One"),
    (None, "GR002", "Study Two"),
    ("Chilvers", "GR003", "Study Three"),
]
OVERHEAD = ["Vacation - Paid", "Admin Meetings", "Vacation - Unpaid"]


def build_sheet(first_data_row: int = 9):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Breakdown calc"

    for offset, name in enumerate(["Alex Employee", "Blake Employee"]):
        col = 4 + offset
        sheet.cell(1, col).value = "Manual"
        sheet.cell(2, col).value = name
        sheet.cell(4, col).value = 1000.0 * (offset + 1)
        sheet.cell(5, col).value = 100.0 * (offset + 1)
        sheet.cell(7, col).value = 150

    row = first_data_row
    for pi, grant, study in STUDIES:
        sheet.cell(row, 1).value = pi
        sheet.cell(row, 2).value = grant
        sheet.cell(row, 3).value = study
        row += 1

    overhead_start = row
    for offset, label in enumerate(OVERHEAD):
        sheet.cell(row, 1).value = "Overhead" if offset == 0 else None
        sheet.cell(row, 3).value = label
        row += 1

    last = row - 1
    sheet.cell(row + 1, 3).value = "Total Hours (exclude unpaid vacation hrs)"
    sheet.cell(row + 1, 4).value = f"=SUM(D{first_data_row}:D{last - 1})"
    sheet.cell(row + 2, 3).value = "Total Hours - Studies"
    sheet.cell(row + 3, 3).value = "Total Hours - overhead"
    sheet.cell(row + 3, 4).value = f"=SUM(D{overhead_start}:D{last - 1})"
    return sheet, overhead_start, last


def test_layout_finds_employees_rows_and_the_overhead_block():
    sheet, overhead_start, last = build_sheet()
    layout = read_breakdown_layout(sheet)

    assert list(layout.employee_columns) == ["Alex Employee", "Blake Employee"]
    assert layout.employee_columns["Blake Employee"] == "E"
    assert [r.study for r in layout.rows] == [s[2] for s in STUDIES] + OVERHEAD
    assert layout.overhead_start_row == overhead_start
    assert [r.kind for r in layout.rows[-3:]] == ["overhead"] * 3


def test_unpaid_vacation_is_excluded_from_total_hours():
    sheet, _, _ = build_sheet()
    layout = read_breakdown_layout(sheet)
    unpaid = layout.row_for_study("Vacation - Unpaid")

    assert unpaid is not None
    assert unpaid.counts_toward_total is False
    assert all(r.counts_toward_total for r in layout.rows if r is not unpaid)


def test_pi_names_carry_down_their_block():
    sheet, _, _ = build_sheet()
    layout = read_breakdown_layout(sheet)
    by_study = {r.study: r.pi for r in layout.rows}

    assert by_study["Study One"] == "Rayment"
    assert by_study["Study Two"] == "Rayment"
    assert by_study["Study Three"] == "Chilvers"
    assert by_study["Admin Meetings"] is None


def test_layout_follows_rows_when_studies_are_inserted():
    """The whole point: nothing may be pinned to an absolute row number."""
    shifted_sheet, _, _ = build_sheet(first_data_row=9)
    baseline = read_breakdown_layout(shifted_sheet)

    sheet, _, _ = build_sheet()
    sheet.insert_rows(10)
    sheet.cell(10, 2).value = "GR999"
    sheet.cell(10, 3).value = "Brand New Study"
    moved = read_breakdown_layout(sheet)

    assert len(moved.rows) == len(baseline.rows) + 1
    assert moved.row_for_study("Brand New Study") is not None
    assert moved.total_hours_row == baseline.total_hours_row + 1
    assert moved.overhead_start_row == baseline.overhead_start_row + 1


def test_employees_carry_salary_benefits_and_contracted_hours():
    sheet, _, _ = build_sheet()
    layout = read_breakdown_layout(sheet)
    employees = read_employees(sheet, layout)

    assert employees[0].salary == pytest.approx(1000.0)
    assert employees[1].benefits == pytest.approx(200.0)
    assert employees[0].monthly_hours == pytest.approx(150.0)


def test_formula_headings_resolve_through_the_resolver():
    """A workbook this tool wrote has no cached values for those headings."""
    from salloc.layout import read_breakdown_layout as read

    sheet, _, _ = build_sheet()
    # Column F mirrors another tab, exactly as the real workbook does.
    sheet.cell(1, 6).value = "Formula"
    sheet.cell(2, 6).value = None  # no cached value, as openpyxl leaves it

    formulas = openpyxl.Workbook().active
    formulas.cell(1, 6).value = "Formula"
    formulas.cell(2, 6).value = "='NYFL-formulated'!$B$43"

    def resolver(sheet_name, row, column):
        assert (sheet_name, row, column) == ("NYFL-formulated", 43, 2)
        return "Rana Ghadymimahani"

    layout = read(sheet, resolver=resolver, formula_sheet=formulas)
    assert "Rana Ghadymimahani" in layout.employee_columns
    assert layout.employee_columns["Rana Ghadymimahani"] == "F"


def test_formula_heading_without_a_resolver_is_skipped_not_guessed():
    from salloc.layout import read_breakdown_layout as read

    sheet, _, _ = build_sheet()
    sheet.cell(1, 6).value = "Formula"
    sheet.cell(2, 6).value = "='NYFL-formulated'!$B$43"

    layout = read(sheet)
    assert list(layout.employee_columns) == ["Alex Employee", "Blake Employee"]
