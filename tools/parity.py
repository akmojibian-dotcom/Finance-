"""Replay historical workbooks through the engine and diff against Excel.

Run this against any month that has already been submitted; it is the evidence
that the Python model and the spreadsheet agree before anyone trusts the
former::

    python tools/parity.py path/to/*.xlsx

The comparison is made where it counts -- the ``NYFL-formulated`` grid, one
cell per (employee, grant), which is what is actually reported and journalled.
Two divergences are expected and reported separately rather than hidden:

* the workbook reaches the grid with ``VLOOKUP``, which stops at the *first*
  row carrying a grant code, so a grant appearing on several study lines is
  under-reported.  The engine sums every line.
* manual overrides logged on the ``Override Log`` tab are, by definition, not
  reproducible from Clockify and the GL.
"""

from __future__ import annotations

import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from salloc import layout as L  # noqa: E402
from salloc.engine import allocate, normalise_grant  # noqa: E402
from salloc.model import TimesheetGrid  # noqa: E402

NYFL_FUNDER_ROW = 3   # "UBC" / "PHSA" -- marks a real grant column
NYFL_GRANT_ROW = 4
NYFL_FIRST_BLOCK = 7
TOLERANCE = 0.01


def build_inputs(values):
    sheet = values[L.BREAKDOWN_SHEET]
    lay = L.read_breakdown_layout(sheet)
    employees = L.read_employees(sheet, lay)

    grid = TimesheetGrid()
    for name, letter in lay.employee_columns.items():
        col = column_index_from_string(letter)
        for row in lay.rows:
            try:
                hours = float(sheet.cell(row.row, col).value)
            except (TypeError, ValueError):
                continue
            grid.add(name, row.row, hours)
    return lay, employees, grid


def read_nyfl(values) -> dict[tuple[str, str], float]:
    """(employee, grant) -> dollars, as the submitted workbook reports them."""

    sheet = values[L.NYFL_SHEET]

    # Only columns banner-ed UBC or PHSA in row 3 are grants; the trailing
    # "Amount Allocated" / "Balance Remaining" columns are checks, not accounts.
    grants: dict[int, str] = {}
    for col in range(4, sheet.max_column + 1):
        funder = str(sheet.cell(NYFL_FUNDER_ROW, col).value or "").strip().upper()
        if funder not in {"UBC", "PHSA"}:
            continue
        grant = normalise_grant(sheet.cell(NYFL_GRANT_ROW, col).value)
        if grant and grant.upper() != "TBD":
            grants[col] = grant

    out: dict[tuple[str, str], float] = defaultdict(float)
    for row in range(NYFL_FIRST_BLOCK, sheet.max_row + 1):
        # An employee block opens on the row labelled "Total" in column C; the
        # two rows under it are that employee's salary and benefit lines.
        if str(sheet.cell(row, 3).value or "").strip().lower() != "total":
            continue
        name = sheet.cell(row, 2).value
        if not isinstance(name, str) or not name.strip():
            continue
        name = name.strip()
        if name.lower() == "total":
            break
        for offset in (1, 2):
            for col, grant in grants.items():
                value = sheet.cell(row + offset, col).value
                if isinstance(value, (int, float)):
                    out[(name, grant)] += float(value)
    return dict(out)


def duplicate_grant_rows(lay) -> dict[str, list[int]]:
    seen: dict[str, list[int]] = defaultdict(list)
    for row in lay.rows:
        grant = normalise_grant(row.grant)
        if grant:
            seen[grant].append(row.row)
    return {g: rows for g, rows in seen.items() if len(rows) > 1}


def main(paths: list[str]) -> int:
    failures = 0
    for raw_path in paths:
        path = Path(raw_path)
        values = openpyxl.load_workbook(path, data_only=True)
        lay, employees, grid = build_inputs(values)
        result = allocate(lay.rows, employees, grid, period=path.stem)

        print("=" * 78)
        print(path.name)
        print(
            f"  employees={len(lay.employee_columns)}  rows={len(lay.rows)}  "
            f"total_hours_row={lay.total_hours_row}  "
            f"overhead_start={lay.overhead_start_row}"
        )

        engine_cells: dict[tuple[str, str], float] = defaultdict(float)
        by_row = {r.row: r for r in lay.rows}
        for cell in result.cells:
            grant = normalise_grant(by_row[cell.row].grant)
            if grant:
                engine_cells[(cell.employee, grant)] += cell.total

        excel_cells = read_nyfl(values)
        dupes = duplicate_grant_rows(lay)

        clean, flagged = [], []
        for key in set(engine_cells) | set(excel_cells):
            diff = engine_cells.get(key, 0.0) - excel_cells.get(key, 0.0)
            if abs(diff) <= TOLERANCE:
                continue
            (flagged if key[1] in dupes else clean).append((abs(diff), key, diff))

        clean.sort(reverse=True)
        flagged.sort(reverse=True)

        matched = len(set(engine_cells) | set(excel_cells)) - len(clean) - len(flagged)
        print(f"  (employee x grant) cells agreeing within ${TOLERANCE}: {matched}")

        if clean:
            failures += 1
            print(f"  UNEXPLAINED differences: {len(clean)}")
            for _, (emp, grant), diff in clean[:10]:
                print(f"    {emp:<24} {grant:<12} engine-excel = {diff:12.2f}")
        else:
            print("  UNEXPLAINED differences: none")

        if flagged:
            total = sum(d for _, _, d in flagged)
            print(
                f"  VLOOKUP first-match differences: {len(flagged)} cells, "
                f"${total:,.2f} the workbook does not bill"
            )
            for _, (emp, grant), diff in flagged[:6]:
                rows = dupes[grant]
                print(
                    f"    {emp:<24} {grant:<12} {diff:10.2f}  "
                    f"(grant on rows {rows})"
                )

        # Every dollar of pay must land on a study line.
        for emp in employees:
            if emp.is_placeholder or not emp.total_pay:
                continue
            placed = sum(
                c.total
                for c in result.cells_for(emp.name)
                if by_row[c.row].kind == "study"
            )
            if abs(placed - emp.total_pay) > TOLERANCE:
                print(
                    f"    unplaced pay: {emp.name:<24} GL={emp.total_pay:10.2f} "
                    f"allocated={placed:10.2f} gap={emp.total_pay - placed:9.2f}"
                )
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
