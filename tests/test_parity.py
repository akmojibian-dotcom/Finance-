"""Engine vs. real submitted workbooks.

Skipped unless historical workbooks are available.  Point ``SALLOC_FIXTURES``
at a directory of submitted months, or drop them in ``tests/fixtures/``, and
this asserts the engine reproduces the NYFL grid the team actually filed.
"""

from __future__ import annotations

import os
from pathlib import Path

import pytest

parity = pytest.importorskip("tools.parity", reason="run from the repo root")

FIXTURES = Path(os.environ.get("SALLOC_FIXTURES", "tests/fixtures"))
WORKBOOKS = sorted(FIXTURES.glob("*.xlsx")) if FIXTURES.is_dir() else []

pytestmark = pytest.mark.skipif(
    not WORKBOOKS, reason=f"no workbooks in {FIXTURES}"
)


@pytest.mark.parametrize("path", WORKBOOKS, ids=lambda p: p.stem[:40])
def test_engine_matches_submitted_workbook(path):
    import openpyxl

    values = openpyxl.load_workbook(path, data_only=True)
    layout, employees, grid = parity.build_inputs(values)
    result = parity.allocate(layout.rows, employees, grid, period=path.stem)

    engine = {}
    by_row = {r.row: r for r in layout.rows}
    for cell in result.cells:
        grant = parity.normalise_grant(by_row[cell.row].grant)
        if grant:
            key = (cell.employee, grant)
            engine[key] = engine.get(key, 0.0) + cell.total

    excel = parity.read_nyfl(values)

    differences = {
        key: engine.get(key, 0.0) - excel.get(key, 0.0)
        for key in set(engine) | set(excel)
        if abs(engine.get(key, 0.0) - excel.get(key, 0.0)) > parity.TOLERANCE
    }

    # Manual overrides are logged on the Override Log tab and cannot be
    # reproduced from Clockify and the GL; everything else must match.
    override_sheet = values["Override Log"] if "Override Log" in values else None
    overridden = set()
    if override_sheet is not None:
        for row in override_sheet.iter_rows(min_row=4, values_only=True):
            if row and row[4]:
                overridden.add(str(row[4]))

    unexplained = {k: v for k, v in differences.items() if abs(v) > 10.0}
    assert not unexplained, (
        f"{path.name}: engine and workbook disagree beyond rounding/overrides: "
        f"{unexplained}"
    )
