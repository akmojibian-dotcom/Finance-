"""Discover the shape of a monthly workbook instead of hard-coding it.

Rows move every month.  Between April and July FY26/27 the ``Total Hours`` line
slid from row 127 to 133 as studies were inserted, and every ``SUM(D9:D129)``
style range in the workbook had to be re-pointed by hand.  So nothing here
assumes an address: employee columns are found by their ``Manual``/``Formula``
banner, data rows run until the ``Total Hours`` label, and the ranges the
workbook's own formulas use are parsed back out so drift can be reported rather
than silently inherited.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from openpyxl.utils import column_index_from_string, get_column_letter

from .model import AllocationRow, Employee

BREAKDOWN_SHEET = "Breakdown calc"
OVERHEAD_SHEET = "Overhead Allocation-formulated"
NYFL_SHEET = "NYFL-formulated"
GL_SHEET = "NYFL GL"

HEADER_ROW = 2
SALARY_ROW = 4
BENEFITS_ROW = 5
MONTHLY_HOURS_ROW = 7
FIRST_DATA_ROW = 9

OVERHEAD_MARKER = "overhead"
_EXCLUDED_LINE_PATTERNS = (
    re.compile(r"^vacation\s*-\s*unpaid$", re.I),
    re.compile(r"^unpaid\s+vacation$", re.I),
)
_SUM_RANGE = re.compile(r"SUM\(\s*([A-Z]{1,3})(\d+)\s*:\s*[A-Z]{1,3}(\d+)\s*\)", re.I)
# A whole-cell cross-sheet reference, e.g. ='NYFL-formulated'!$B$43
_SHEET_REF = re.compile(
    r"^=\s*(?:'(?P<quoted>[^']+)'|(?P<bare>[A-Za-z0-9_.]+))!"
    r"\$?(?P<col>[A-Z]{1,3})\$?(?P<row>\d+)\s*$"
)


def _clean(value: object) -> str:
    if value is None:
        return ""
    return str(value).replace("\xa0", " ").replace("​", "").strip()


@dataclass
class BreakdownLayout:
    """Everything the writer and the validators need to address the grid."""

    employee_columns: dict[str, str] = field(default_factory=dict)
    """Employee name -> column letter (D..U)."""

    rows: list[AllocationRow] = field(default_factory=list)
    total_hours_row: int | None = None
    study_hours_row: int | None = None
    overhead_hours_row: int | None = None
    overhead_start_row: int | None = None
    last_data_row: int | None = None

    formula_total_range: tuple[int, int] | None = None
    """The (start, end) rows the workbook's own Total Hours SUM covers."""

    formula_overhead_range: tuple[int, int] | None = None
    pi_sections: dict[str, tuple[int, int]] = field(default_factory=dict)

    def row_for_study(self, study: str) -> AllocationRow | None:
        target = _clean(study).casefold()
        for row in self.rows:
            if _clean(row.study).casefold() == target:
                return row
        return None

    def rows_for_study(self, study: str) -> list[AllocationRow]:
        target = _clean(study).casefold()
        return [r for r in self.rows if _clean(r.study).casefold() == target]

    def column_index(self, employee: str) -> int:
        return column_index_from_string(self.employee_columns[employee])


CellResolver = "Callable[[str, int, int], object] | None"


def read_breakdown_layout(
    worksheet, resolver=None, formula_sheet=None
) -> BreakdownLayout:
    """Infer the grid's structure from labels and section markers.

    Seven of the employee headings are cross-sheet formulas rather than text.
    In a workbook Excel has saved they carry a cached value and read straight
    off ``worksheet``.  In one this tool has just written they carry nothing at
    all, so ``formula_sheet`` supplies the formula and ``resolver(sheet, row,
    column)`` follows it to the cell it names.
    """

    layout = BreakdownLayout()
    layout.employee_columns = _find_employee_columns(
        worksheet, resolver, formula_sheet
    )
    (
        layout.total_hours_row,
        layout.study_hours_row,
        layout.overhead_hours_row,
    ) = _find_total_rows(worksheet)

    last_data_row = (layout.total_hours_row or worksheet.max_row) - 1
    layout.last_data_row = last_data_row
    layout.overhead_start_row = _find_overhead_start(worksheet, last_data_row)
    layout.pi_sections = _find_pi_sections(
        worksheet, last_data_row, layout.overhead_start_row
    )
    layout.rows = _read_rows(worksheet, layout)
    layout.formula_total_range = _parse_sum_range(worksheet, layout.total_hours_row)
    layout.formula_overhead_range = _parse_sum_range(
        worksheet, layout.overhead_hours_row
    )
    return layout


def _find_employee_columns(
    worksheet, resolver=None, formula_sheet=None
) -> dict[str, str]:
    """Columns D.. carry a ``Manual``/``Formula`` banner in row 1."""

    columns: dict[str, str] = {}
    for col in range(4, worksheet.max_column + 1):
        banner = _clean(worksheet.cell(1, col).value).casefold()
        if banner not in {"manual", "formula"}:
            # The banner stops at the last employee column; anything past it is
            # the SALARY / BENEFITS dollar blocks.
            if columns:
                break
            continue
        heading = worksheet.cell(HEADER_ROW, col).value
        if heading is None and formula_sheet is not None:
            heading = formula_sheet.cell(HEADER_ROW, col).value
        name = _resolve_heading(heading, resolver)
        if name:
            columns[name] = get_column_letter(col)
    return columns


def _resolve_heading(value: object, resolver=None) -> str:
    """A heading is usually text, but the mirrored columns are formulas."""

    text = _clean(value)
    if not text.startswith("=") or resolver is None:
        return "" if text.startswith("=") else text

    match = _SHEET_REF.match(text)
    if not match:
        return ""
    sheet = match.group("quoted") or match.group("bare")
    column = column_index_from_string(match.group("col"))
    return _clean(resolver(sheet, int(match.group("row")), column))


def _find_total_rows(worksheet) -> tuple[int | None, int | None, int | None]:
    total = study = overhead = None
    for row in range(FIRST_DATA_ROW, worksheet.max_row + 1):
        label = _clean(worksheet.cell(row, 3).value).casefold()
        if not label.startswith("total hours"):
            continue
        if "studies" in label:
            study = row
        elif "overhead" in label:
            overhead = row
        elif total is None:
            total = row
    return total, study, overhead


def _find_overhead_start(worksheet, last_data_row: int) -> int | None:
    for row in range(FIRST_DATA_ROW, last_data_row + 1):
        if _clean(worksheet.cell(row, 1).value).casefold() == OVERHEAD_MARKER:
            return row
    return None


def _find_pi_sections(
    worksheet, last_data_row: int, overhead_start: int | None
) -> dict[str, tuple[int, int]]:
    """Column A names mark the first row of each PI's block."""

    stop = overhead_start or (last_data_row + 1)
    starts: list[tuple[int, str]] = []
    for row in range(FIRST_DATA_ROW, stop):
        marker = _clean(worksheet.cell(row, 1).value)
        if marker and marker.casefold() != OVERHEAD_MARKER:
            starts.append((row, marker))

    sections: dict[str, tuple[int, int]] = {}
    for i, (row, name) in enumerate(starts):
        end = starts[i + 1][0] - 1 if i + 1 < len(starts) else stop - 1
        sections[name] = (row, end)
    return sections


def _read_rows(worksheet, layout: BreakdownLayout) -> list[AllocationRow]:
    pi_by_row: dict[int, str] = {}
    for pi, (start, end) in layout.pi_sections.items():
        for row in range(start, end + 1):
            pi_by_row[row] = pi

    rows: list[AllocationRow] = []
    for row in range(FIRST_DATA_ROW, (layout.last_data_row or 0) + 1):
        study = _clean(worksheet.cell(row, 3).value)
        if not study:
            continue
        grant = _clean(worksheet.cell(row, 2).value) or None
        if grant and grant.startswith("="):
            # Some grant cells are =LEFT(C43,8); recover the value the same way.
            grant = study[:8].strip() or None
        overhead_start = layout.overhead_start_row
        kind = "overhead" if overhead_start and row >= overhead_start else "study"
        rows.append(
            AllocationRow(
                row=row,
                study=study,
                grant=grant,
                pi=pi_by_row.get(row),
                kind=kind,
                counts_toward_total=not _is_excluded(study),
            )
        )
    return rows


def _is_excluded(study: str) -> bool:
    label = _clean(study)
    return any(pattern.match(label) for pattern in _EXCLUDED_LINE_PATTERNS)


def _parse_sum_range(worksheet, row: int | None) -> tuple[int, int] | None:
    if row is None:
        return None
    formula = worksheet.cell(row, 4).value
    if not isinstance(formula, str):
        return None
    match = _SUM_RANGE.search(formula)
    if not match:
        return None
    return int(match.group(2)), int(match.group(3))


def read_employees(worksheet, layout: BreakdownLayout) -> list[Employee]:
    """Salary, benefits and contracted hours as the workbook currently holds them."""

    employees: list[Employee] = []
    for name, letter in layout.employee_columns.items():
        col = column_index_from_string(letter)
        employees.append(
            Employee(
                name=name,
                salary=_number(worksheet.cell(SALARY_ROW, col).value),
                benefits=_number(worksheet.cell(BENEFITS_ROW, col).value),
                monthly_hours=_optional_number(
                    worksheet.cell(MONTHLY_HOURS_ROW, col).value
                ),
                column=letter,
            )
        )
    return employees


def _number(value: object) -> float:
    try:
        return float(value)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return 0.0


def _optional_number(value: object) -> float | None:
    try:
        return float(value)  # type: ignore[arg-type]
    except (TypeError, ValueError):
        return None
