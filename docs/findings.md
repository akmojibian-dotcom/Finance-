# What the first four months of FY26/27 show

Read from the submitted April, May, June and July 2026 workbooks. Everything
below was verified against the files, not inferred from the process document.

## The model reconciles

Reimplementing `Breakdown calc` + `Overhead Allocation-formulated` in Python and
diffing against the filed `NYFL-formulated` grid:

| Month | (employee × grant) cells | Unexplained differences |
|---|---|---|
| April | 611 | 1 |
| May | 610 | 2 |
| June | 621 | 0 |
| July | 621 | 0 |

The three differences are exactly the three entries on the **Override Log**
tabs — Rana Ghadymimahani's April benefit of \$2.79, and Issac Chen's
−\$4.74 and Rana's \$1.47 in May. The arithmetic is sound; the risk is
elsewhere.

Independently, parsing the raw `NYFL GL` tab reproduces the pivot-derived
salary and benefit figures for all 15 employees to the cent, so steps 1–4 of
the process document can be dropped entirely.

## 1. Allocation formulas pointing at the wrong row — present every month

`Breakdown calc` cell `AD88` (July) reads:

```
=IFERROR(I$4*(I68/I$133),0)      <- row 68, on row 88
```

It should read `I88`. The effect is that Macyn Leung's *JIIM XeMRI* dollars are
duplicated onto *HTV Transition Project*. The same defect recurs in all four
months, on two rows:

| Month | HTV Transition Project | CF-CanACT |
|---|---|---|
| April | \$374.82 + \$150.15 | \$1,698.42 + \$426.21 |
| May | \$1,978.73 + \$393.09 | \$282.26 |
| June | \$1,312.34 + \$280.84 | \$9.94 |
| July | \$895.43 + \$187.78 | \$29.64 |

Roughly **\$8,100 misattributed across four months**.

It does not reach the grant billing: both affected rows share a grant code with
the row they wrongly copy (CRG76233 and GR030086), and the NYFL tab's `VLOOKUP`
reads only the first row for a given code. So the reconciliation still nets to
zero and nothing in the workbook flags it. It does corrupt the **Breakdown
Report** that PIs are shown, and it is the reason the workbook's own
*Difference (Actuals vs Billable)* row is non-zero for five employees in July
(up to \$1,083.21).

The `formula-target` check finds this in under a second.

## 2. Rows move every month, and hard-coded ranges do not follow

The `Total Hours` line sat at row 127 in April, 130 in May, 132 in June and 133
in July, as studies were inserted. Every `SUM(D9:D129)`, every PI rollup range
and every `$133` denominator has to be re-pointed by hand.

In July the PI rollups no longer match the blocks that column A marks:

| PI | Block (column A) | Rollup formula | Effect |
|---|---|---|---|
| Chilvers | 45–68 | `SUM(Y45:Y67)` | drops row 68 |
| Wee | 69–75 | `SUM(Y68:Y74)` | takes Chilvers' row 68, drops row 75 |
| Wensley | 103–111 | salary `102:110`, benefits `103:111` | double-counts row 102, drops row 111 |
| Eddy | 112–115 | `SUM(Y115)` | drops rows 112–114 |

`Breakdown calc` and `Overhead Allocation-formulated` also disagree with each
other: Rayment is `SUM(Y9:Y44)` on one sheet and `SUM(Y9:Y43)` on the other.

Nothing here changes grant billing either — it changes the PI-facing report and
the self-check. The tool derives every block from the column A markers, so the
ranges cannot drift.

## 3. `VLOOKUP` first-match: latent, not yet biting

The NYFL tab reaches the grid with
`VLOOKUP(grant, 'Breakdown calc'!$B:$BN, ...)`, which stops at the **first** row
carrying a grant code. Several codes appear on multiple rows:

| Grant | Rows (July) |
|---|---|
| CRG76233 | 68, 75, 88, 112 |
| KRZ48067 | 104, 105, 106 |
| GR034660 | 47, 54 |
| GR030086 | 10, 29 |
| GR038587 | 14, 18 |

In all four months the hours happen to fall on the first matching row, so
nothing has been lost yet. The day someone logs time to *Divisional* (row 75,
CRG76233) or *HTV Transition Project* (row 88, same code), those dollars stop
being billed and the column still reconciles to zero. This is the same issue
the process document lists under "Troubleshoot on step 7".

The `duplicate-grant` check reports these as informational while one row has
hours, and as an error the moment a second row does.

## 4. Unpaid vacation is treated two ways

`Total Hours` sums `D9:D129`, excluding the *Vacation - Unpaid* line, but the
salary formulas are filled across that row too — so unpaid vacation hours would
draw pay while sitting outside the denominator they are divided by. No employee
logged unpaid vacation in these four months, so it has never fired.

The engine treats excluded lines consistently: they draw nothing. If that is
wrong, it is one line in `engine.py`, and the tests will show the difference.

## 5. Smaller things

- **Employee placeholders.** `NewName_2`…`NewName_7` sit in live columns.
  They are harmless while empty, but a real name in the wrong slot would be
  hard to spot. The tool ignores placeholders and reports GL employees with no
  column.
- **Grant codes carry stray whitespace** — `'GR039456 '`, `'GR037368\xa0'` — so
  a naive comparison misses them. Codes are normalised before matching.
- **Some grant cells are formulas** (`=LEFT(C43,8)`), which fail when the study
  name changes shape. The parser recovers the same value.
- **Duplicate study names** — *CF Registry* appears under both Rayment and
  Chilvers. A Clockify project of that name is ambiguous; the tool reports it
  rather than guessing.
- **Manual hour edits** such as `=25.17+0.67` are read as their value, so a
  build does not lose them, but they are also the kind of adjustment worth
  recording on the Override Log.

## Suggested order of work

1. Fix the four mis-pointed formulas (items 1) in the current template — this
   is real money on the reports today.
2. Adopt `salloc validate` on the existing manual process. It needs no Clockify
   access and takes under a second; it would have caught every item above.
3. Wire up Clockify (`probe`, then `map-check`) and run `build` in parallel
   with the manual process for a month, comparing the two.
4. Once they agree, switch over and keep `parity.py` as the regression test.

## Questions worth settling

- **Monthly hours** (row 7) — the process document flags the source as "to be
  confirmed by Alireza". They are currently carried forward. Where should they
  come from?
- **Overhead-only months.** When someone's hours are entirely overhead, their
  pay cannot be billed. Today that silently leaves the column short. Should it
  block the month or route to a divisional account?
- **Rollup boundaries.** Should *JIIM XeMRI* (row 68, CRG76233) sit under
  Chilvers or Wee? The column A marker and the rollup formula disagree.
