"""Read one worksheet quickly.

Every workbook carries an 8,000-row ``NYFL GL`` tab, and openpyxl's normal
loader parses all of it even when the caller only wants the 130x70 corner of
``Breakdown calc``.  Reading in ``read_only`` mode and materialising just the
needed window turns a workbook open from tens of seconds into under one.

The returned object exposes the small slice of the worksheet API the rest of
the package uses -- ``cell(row, col).value``, ``max_row``, ``max_column``,
``iter_rows`` -- so callers do not care which loader produced it.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterator

import openpyxl


@dataclass(frozen=True)
class _Cell:
    value: Any
    row: int
    column: int


class SheetWindow:
    """An in-memory rectangle of a worksheet."""

    def __init__(self, values: dict[tuple[int, int], Any], max_row: int, max_column: int):
        self._values = values
        self.max_row = max_row
        self.max_column = max_column

    def cell(self, row: int, column: int) -> _Cell:
        return _Cell(self._values.get((row, column)), row, column)

    def iter_rows(
        self,
        min_row: int = 1,
        max_row: int | None = None,
        min_col: int = 1,
        max_col: int | None = None,
        values_only: bool = False,
    ) -> Iterator[tuple]:
        last_row = max_row or self.max_row
        last_col = max_col or self.max_column
        for row in range(min_row, last_row + 1):
            cells = tuple(
                self._values.get((row, col)) if values_only else self.cell(row, col)
                for col in range(min_col, last_col + 1)
            )
            yield cells


def load_sheet(
    path: str | Path,
    sheet: str,
    data_only: bool = True,
    max_row: int | None = None,
    max_col: int | None = None,
) -> SheetWindow:
    """Load one sheet without parsing the rest of the workbook's cell data."""

    workbook = openpyxl.load_workbook(
        path, data_only=data_only, read_only=True, keep_links=False
    )
    try:
        worksheet = workbook[sheet]
        values: dict[tuple[int, int], Any] = {}
        seen_row = seen_col = 0
        for r, row in enumerate(
            worksheet.iter_rows(max_row=max_row, max_col=max_col, values_only=True),
            start=1,
        ):
            for c, value in enumerate(row, start=1):
                if value is not None:
                    values[(r, c)] = value
                    seen_col = max(seen_col, c)
            seen_row = max(seen_row, r)
        return SheetWindow(values, seen_row, seen_col)
    finally:
        workbook.close()
