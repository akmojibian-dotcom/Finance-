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

## Quick start — no Clockify needed

The validator reads a workbook and nothing else. It is the fastest way to see
whether this is useful to you, and it would have caught every issue in
`docs/findings.md`.

```bash
git clone https://github.com/akmojibian-dotcom/Finance-.git
cd Finance-
git checkout claude/reconciliation-automation-script-vh3y2k

python -m pip install -r requirements.txt

python -m salloc validate "path/to/Respirology_Sal_Allocation_July2026.xlsx"
```

On Windows use `py -m` in place of `python -m`. It takes about a second and
prints one line per problem:

```
July2026.xlsx: 114 rows, 18 employee columns
  ERROR   formula-target   AD88 on 'HTV Transition Project' reads hours from row 68, ...
```

Exit code is 1 when anything is at `ERROR`, so it drops straight into a
checklist or a scheduled job. Add `-v` to also see the informational checks
(per-grant totals, duplicate grant codes that are not yet biting), and
`--json findings.json` to keep a machine-readable record.

Check your own history the same way:

```bash
python -m salloc validate "April2026.xlsx"
python -m salloc validate "May2026.xlsx"
```

## Full run — with Clockify

### 1. Set up

```bash
cp config/config.example.yaml config/config.yaml
cp config/mapping.example.yaml config/mapping.yaml
```

Get an API key from Clockify: profile menu → **Preferences** → **Advanced** →
**Generate** under API key. Then put it in the environment rather than the file:

```bash
export CLOCKIFY_API_KEY=...            # macOS / Linux
setx CLOCKIFY_API_KEY "..."            # Windows, then reopen the terminal
```

### 2. Find your workspace

```bash
python -m salloc probe
```

This lists the workspaces the key can see. Copy the id into
`clockify.workspace_id` in `config/config.yaml`, then run `probe` again to list
users and projects, and confirm the report comes back in the shape expected:

```bash
python -m salloc probe --period 2026-07
```

That last command prints hours per person per project for July. If those
numbers look like your timesheets, the API side is working.

### 3. Map the names that do not match

```bash
python -m salloc map-check --period 2026-07 \
    --template "path/to/June2026.xlsx" \
    --out config/mapping.yaml
```

Matching already ignores case, punctuation and stray spaces, so only genuine
mismatches appear. Fill in the blanks it writes — the left side is the Clockify
name, the right side is the study label in column C or the employee heading in
row 2:

```yaml
projects:
  "STOP PEDs - RCT arm": STOP-PEDs RCT
```

Anything you do not map is reported as unmapped and blocks the build, because
an unmapped project means hours silently vanish from the allocation.

### 4. Build the month

```bash
python -m salloc build --period 2026-07 \
    --template "path/to/June2026.xlsx" \
    --gl "path/to/NYFL_GL_July2026.xlsx" \
    --out "out/July2026.xlsx"
```

`--template` is last month's workbook: it is opened read-only and copied, so
the formulas, formats and report tabs all carry forward. `--gl` is the fresh
Workday export; leave it off to reuse the GL already in the template. Add
`--refresh-gl` to replace the `NYFL GL` tab as well.

Nothing is written if a check fails. `--force` overrides that, for when you
know why a check is wrong.

Open the result in Excel once before circulating.

### Running the two side by side

For the first month or two, build into a separate file and keep doing the month
by hand. To compare them, open the built workbook in Excel once so it
calculates, save, then run the parity check over both:

```bash
python tools/parity.py "out/July2026.xlsx" "path/to/your_July2026.xlsx"
```

`parity.py` checks each workbook against itself -- engine versus the
`NYFL-formulated` grid that workbook contains -- and reports "UNEXPLAINED
differences: none" when they agree. Run it on both and the two grids are
reconciled to the same model. A build that has not been through Excel yet has
no calculated grid to compare against, which is why the save matters.

To compare the two workbooks directly, `salloc validate` both and diff the
output.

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
