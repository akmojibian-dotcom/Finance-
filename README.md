# Respirology salary allocation — reconciliation toolkit

Automates the monthly *Respirology Sal Allocation* reconciliation: pull hours
from Clockify, pull payroll from the Workday GL export, fill the workbook, and
check that it reconciles before anyone circulates it.

The workbook stays the system of record. This tool fills the cells the process
document calls **Manual entry** and leaves every formula, format and report tab
untouched.

## What it replaces

| Process doc step | Now |
|---|---|
| 1–2. Paste GL, refresh pivot | `salloc build` reads the Workday export directly |
| 3–4. Copy names into NYFL tab | derived from the GL |
| 5.1–5.3. Copy salary/benefits | derived from the GL |
| 5.4. Enter monthly hours | carried forward, overridable |
| 5.6. Enter all hours per Clockify | pulled from the Clockify Reports API |
| 7–8. Rework totals, compare headers | rows are located by label, not address |
| 9. Confirm every study has a column | a check, not a manual sweep |

Steps 6 (the PI-facing Breakdown report) and 10 (recoverables trackers) are
still manual.

## The model

Per employee, per month:

```
total_hours   = all Clockify hours, less lines the workbook excludes
                (unpaid vacation)
direct        = pay x hours / total_hours          on every line
overhead pool = pay x overhead_hours / total_hours (what landed on overhead)
overhead      = pool x line_hours / study_hours    re-spread over studies only
```

A grant column is the sum of `direct + overhead` over every row carrying that
grant code. `salloc/engine.py` holds this and nothing else, so it can be tested
without a spreadsheet.

## Install

```bash
pip install -r requirements.txt
cp config/config.example.yaml config/config.yaml
cp config/mapping.example.yaml config/mapping.yaml
export CLOCKIFY_API_KEY=...          # never commit the key
```

## Use

```bash
# 1. Confirm the key works and find the workspace id
python -m salloc.cli probe

# 2. See which Clockify names have no home in the workbook
python -m salloc.cli map-check --period 2026-07 --out config/mapping.yaml

# 3. Build the month
python -m salloc.cli build --period 2026-07 \
    --template data/templates/Respirology_Sal_Allocation_2026-06.xlsx \
    --gl data/gl/NYFL_GL_2026-07.xlsx

# 4. Check any workbook, including one edited by hand
python -m salloc.cli validate out/Respirology_Sal_Allocation_2026-07.xlsx
```

`build` writes nothing when a check fails. Override with `--force` only when
you know why the check is wrong.

Open the result in Excel once before circulating. openpyxl writes values but
cannot evaluate formulas, so the dollar columns and report tabs are blank until
Excel recalculates on load (`fullCalcOnLoad` is set for you). The tool itself
reads an un-recalculated workbook correctly, so a build can be chained straight
into the next month's template without a manual round trip.

## Checks

| Check | Catches |
|---|---|
| `unmapped-project` / `unmapped-user` | Clockify names with nowhere to go — hours that would vanish |
| `hours-missing` | someone paid in the GL with no hours logged |
| `hours-overhead-only` | someone whose time cannot be billed to any grant |
| `hours-excess` | hours far above contracted, i.e. a likely entry error |
| `pay-placed` | payroll dollars that did not reach a study line |
| `range-drift` | a `SUM(D9:D129)` that no longer covers the rows present |
| `duplicate-grant` | a grant on several rows, where the NYFL `VLOOKUP` reads only the first |
| `formula-target` | an allocation formula pointing at the wrong row |

## Confidence

`tools/parity.py` replays a submitted workbook through the engine and diffs it
against the `NYFL-formulated` grid that was actually filed:

```bash
python tools/parity.py path/to/submitted/*.xlsx
SALLOC_FIXTURES=path/to/submitted python -m pytest tests/test_parity.py
```

Across April–July FY26/27 — 2,463 (employee x grant) cells — the engine
reproduces the filed workbooks exactly. The only three deviations are the three
manual adjustments recorded on each workbook's **Override Log** tab, which by
definition cannot be derived from Clockify and the GL.

## Layout

```
salloc/
  engine.py     the allocation math, no I/O
  layout.py     finds rows and columns by label, never by address
  gl.py         Workday export -> payroll actuals
  clockify.py   Reports API client
  pipeline.py   Clockify names -> workbook rows
  validate.py   the checks
  workbook.py   writes input cells into a copy of the template
  cli.py        command line
tools/parity.py engine vs. submitted workbooks
docs/findings.md what the four FY26/27 months revealed
```

## Data handling

Workbooks contain named salary data. `.gitignore` excludes `*.xlsx`,
`config/config.yaml`, `config/mapping.yaml` and `tests/fixtures/`. Keep the
Clockify key in the environment, not in a file.
