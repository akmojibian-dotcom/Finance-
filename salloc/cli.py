"""Command line entry points.

    salloc probe                      -- check Clockify credentials and shapes
    salloc map-check --period 2026-07 -- what will not resolve, as a draft map
    salloc build     --period 2026-07 -- produce the month's workbook
    salloc validate  WORKBOOK.xlsx    -- run the checks on any workbook

To compare the engine against an already-submitted workbook, use
``python tools/parity.py WORKBOOK.xlsx``.

``build`` is the one that replaces the manual process.  It refuses to write a
workbook when a check fails, unless ``--force`` is given, on the principle that
a workbook that looks finished is more dangerous than no workbook at all.
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from pathlib import Path

import yaml

from . import gl as gl_mod
from . import validate as validate_mod
from . import workbook as wb_mod
from .clockify import ClockifyClient, ClockifyError, month_bounds
from .config import Mapping, Settings
from .engine import allocate
from .model import Employee
from .pipeline import build_grid, starter_mapping, summarise_build


def read_grid(sheet, layout):
    """Hours already in a workbook, for validating a month by hand."""
    from openpyxl.utils import column_index_from_string

    from .model import TimesheetGrid

    grid = TimesheetGrid()
    for name, letter in layout.employee_columns.items():
        col = column_index_from_string(letter)
        for row in layout.rows:
            try:
                grid.add(name, row.row, float(sheet.cell(row.row, col).value))
            except (TypeError, ValueError):
                continue
    return grid


def _period(text: str) -> tuple[int, int]:
    try:
        year, month = text.split("-")
        return int(year), int(month)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(
            f"period must look like 2026-07, got {text!r}"
        ) from exc


def _template_path(args: argparse.Namespace, settings: Settings) -> Path:
    """Last month's workbook, from --template or config.yaml."""

    chosen = args.template or settings.template
    if not chosen:
        raise SystemExit(
            "No template workbook. Pass --template LAST_MONTH.xlsx, or set "
            "'template:' in config/config.yaml."
        )
    template = Path(chosen)
    if not template.is_file():
        raise SystemExit(f"Template not found: {template}")
    return template


def _client(settings: Settings) -> ClockifyClient:
    if not settings.clockify.api_key:
        raise SystemExit(
            "No Clockify API key. Set CLOCKIFY_API_KEY or put it in config.yaml."
        )
    if not settings.clockify.workspace_id:
        raise SystemExit(
            "No Clockify workspace id. Run 'salloc probe' to list workspaces."
        )
    return ClockifyClient(
        api_key=settings.clockify.api_key,
        workspace_id=settings.clockify.workspace_id,
        api_base=settings.clockify.api_base,
        reports_base=settings.clockify.reports_base,
    )


def cmd_probe(args: argparse.Namespace) -> int:
    settings = Settings.load(args.config)
    if not settings.clockify.api_key:
        print("No API key found (CLOCKIFY_API_KEY or config.yaml).")
        return 2

    client = ClockifyClient(
        api_key=settings.clockify.api_key,
        workspace_id=settings.clockify.workspace_id or "unset",
        api_base=settings.clockify.api_base,
        reports_base=settings.clockify.reports_base,
    )
    try:
        workspaces = client.workspaces()
    except ClockifyError as exc:
        print(f"Could not reach Clockify: {exc}")
        return 2

    print("Workspaces visible to this key:")
    for workspace in workspaces:
        print(f"  {workspace.get('id')}  {workspace.get('name')}")

    if not settings.clockify.workspace_id:
        print("\nSet clockify.workspace_id in config.yaml to one of the ids above.")
        return 0

    print(f"\nUsers in {settings.clockify.workspace_id}:")
    for user in client.users():
        print(f"  {user.get('name')}  <{user.get('email')}>")

    print("\nProjects:")
    for project in client.projects(archived=False):
        print(f"  {project.get('name')}")

    if args.period:
        year, month = args.period
        start, end = month_bounds(year, month)
        entries = client.summary_by_user_project(start, end)
        print(f"\nSummary rows for {year}-{month:02d}: {len(entries)}")
        for entry in entries[:20]:
            print(f"  {entry.user:<28} {entry.project:<40} {entry.hours:8.2f} h")
    return 0


def cmd_map_check(args: argparse.Namespace) -> int:
    settings = Settings.load(args.config)
    template = _template_path(args, settings)
    layout, _ = wb_mod.read_layout_and_employees(template)
    client = _client(settings)
    start, end = month_bounds(*args.period)
    entries = client.summary_by_user_project(start, end)

    draft = starter_mapping(entries, layout)
    unresolved = len(draft["employees"]) + len(draft["projects"])
    print(f"{len(entries)} Clockify summary rows; {unresolved} names need mapping.")

    if unresolved:
        text = yaml.safe_dump(draft, sort_keys=True, allow_unicode=True)
        if args.out:
            Path(args.out).write_text(text)
            print(f"Draft mapping written to {args.out}; fill in the blanks.")
        else:
            print("\n" + text)
    else:
        print("Every Clockify name resolves against the workbook on its own.")
    return 0


def cmd_build(args: argparse.Namespace) -> int:
    settings = Settings.load(args.config)
    mapping = Mapping.load(args.mapping) if args.mapping else Mapping()
    template = _template_path(args, settings)
    year, month = args.period
    layout, employees = wb_mod.read_layout_and_employees(template)
    layout_with_formulas = wb_mod.read_layout_with_formulas(template)
    layout.formula_total_range = layout_with_formulas.formula_total_range
    layout.formula_overhead_range = layout_with_formulas.formula_overhead_range

    # --- hours -----------------------------------------------------------
    client = _client(settings)
    start, end = month_bounds(year, month)
    entries = client.summary_by_user_project(start, end)
    build = build_grid(entries, layout, mapping)
    for line in summarise_build(build):
        print(line)

    # --- payroll ---------------------------------------------------------
    gl_source = Path(args.gl) if args.gl else template
    gl_lines = gl_mod.read_gl_workbook(gl_source)
    fiscal_year = gl_mod.fiscal_year_for(year, month)
    actuals = gl_mod.summarise(gl_lines, fiscal_year, [month])
    print(
        f"\nGL: {len(gl_lines)} lines, {fiscal_year} month {month}, "
        f"{actuals.total():,.2f} of payroll across {len(actuals.employees())} people"
    )

    employees = [
        Employee(
            name=emp.name,
            salary=actuals.salary.get(emp.name, 0.0),
            benefits=actuals.benefits.get(emp.name, 0.0),
            monthly_hours=emp.monthly_hours,
            column=emp.column,
        )
        for emp in employees
    ]

    # --- allocate and check ---------------------------------------------
    result = allocate(layout.rows, employees, build.grid, period=f"{year}-{month:02d}")
    findings = validate_mod.run_all(
        layout,
        employees,
        build.grid,
        result,
        unmapped_projects=build.unmapped_projects.items(),
        unmapped_users=build.unmapped_users.items(),
        tolerance=settings.tolerance,
        formula_sheet=wb_mod.read_breakdown_sheet(template, data_only=False),
    )

    print("\nChecks:")
    for finding in findings:
        if finding.level != validate_mod.INFO or args.verbose:
            print(f"  {finding}")

    level = validate_mod.worst_level(findings)
    if level == validate_mod.ERROR and not args.force:
        print("\nErrors above. No workbook written. Re-run with --force to override.")
        return 1

    # --- write -----------------------------------------------------------
    destination = Path(
        args.out or settings.output_dir / f"Respirology_Sal_Allocation_{year}-{month:02d}.xlsx"
    )
    report = wb_mod.fill_workbook(
        template=template,
        destination=destination,
        layout=layout,
        grid=build.grid,
        actuals=actuals,
        gl_lines=gl_lines if args.refresh_gl else None,
    )
    print(f"\nWrote {destination}")
    print(f"  {report.summary()}")
    print("  Open in Excel once to let it recalculate before circulating.")
    return 0


def cmd_validate(args: argparse.Namespace) -> int:
    settings = Settings.load(args.config)
    path = Path(args.workbook)
    layout, employees = wb_mod.read_layout_and_employees(path)
    formulas = wb_mod.read_layout_with_formulas(path)
    layout.formula_total_range = formulas.formula_total_range
    layout.formula_overhead_range = formulas.formula_overhead_range

    sheet = wb_mod.read_breakdown_sheet(path, data_only=True)
    formula_sheet = wb_mod.read_breakdown_sheet(path, data_only=False)
    grid = read_grid(sheet, layout)

    result = allocate(layout.rows, employees, grid, period=path.stem)
    findings = validate_mod.run_all(
        layout,
        employees,
        grid,
        result,
        tolerance=settings.tolerance,
        formula_sheet=formula_sheet,
    )

    print(f"{path.name}: {len(layout.rows)} rows, {len(employees)} employee columns")
    for finding in findings:
        if finding.level != validate_mod.INFO or args.verbose:
            print(f"  {finding}")

    if args.json:
        Path(args.json).write_text(
            json.dumps(
                [
                    {
                        "level": f.level,
                        "check": f.check,
                        "message": f.message,
                        "amount": f.amount,
                    }
                    for f in findings
                ],
                indent=2,
            )
        )
    return 1 if validate_mod.worst_level(findings) == validate_mod.ERROR else 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="salloc", description=__doc__)
    parser.add_argument("--config", default="config/config.yaml")
    sub = parser.add_subparsers(dest="command", required=True)

    probe = sub.add_parser("probe", help="check Clockify connectivity and shapes")
    probe.add_argument("--period", type=_period, help="YYYY-MM, to sample a report")
    probe.set_defaults(func=cmd_probe)

    check = sub.add_parser("map-check", help="report Clockify names needing a mapping")
    check.add_argument("--period", type=_period, required=True)
    check.add_argument("--template")
    check.add_argument("--out", help="write a draft mapping.yaml here")
    check.set_defaults(func=cmd_map_check)

    build = sub.add_parser("build", help="produce the month's workbook")
    build.add_argument("--period", type=_period, required=True)
    build.add_argument("--template", help="last month's workbook, used as the template")
    build.add_argument("--mapping", default="config/mapping.yaml")
    build.add_argument("--gl", help="workbook or export holding the fresh GL")
    build.add_argument("--out")
    build.add_argument(
        "--refresh-gl",
        action="store_true",
        help="replace the NYFL GL tab from --gl as well",
    )
    build.add_argument("--force", action="store_true", help="write even if checks fail")
    build.add_argument("-v", "--verbose", action="store_true")
    build.set_defaults(func=cmd_build)

    validate = sub.add_parser("validate", help="run the checks on an existing workbook")
    validate.add_argument("workbook")
    validate.add_argument("--json", help="also write findings as JSON here")
    validate.add_argument("-v", "--verbose", action="store_true")
    validate.set_defaults(func=cmd_validate)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
