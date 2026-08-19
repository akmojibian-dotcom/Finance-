"""Join Clockify hours to the workbook grid.

The only interesting part is name resolution.  Clockify projects are named by
the people logging time; the workbook's study rows are named by finance.  They
mostly agree, differ by punctuation and case often enough to need normalising,
and occasionally diverge completely -- which is what ``mapping.yaml`` is for.

Anything that cannot be resolved is *not* silently dropped: it comes back in
``unmapped_projects`` / ``unmapped_users`` with the hours at stake, so the
validator can refuse to produce a workbook that quietly loses time.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from typing import Iterable, Sequence

from .clockify import ProjectHours
from .config import Mapping, normalise
from .layout import BreakdownLayout
from .model import TimesheetGrid


@dataclass
class GridBuild:
    grid: TimesheetGrid = field(default_factory=TimesheetGrid)
    unmapped_projects: dict[str, float] = field(default_factory=lambda: defaultdict(float))
    unmapped_users: dict[str, float] = field(default_factory=lambda: defaultdict(float))
    ignored_hours: float = 0.0
    ambiguous: dict[str, list[int]] = field(default_factory=dict)
    """Study labels that appear on more than one row -- hours went to the first."""

    @property
    def mapped_hours(self) -> float:
        return self.grid.total()

    @property
    def dropped_hours(self) -> float:
        return sum(self.unmapped_projects.values()) + sum(self.unmapped_users.values())


def build_grid(
    entries: Iterable[ProjectHours],
    layout: BreakdownLayout,
    mapping: Mapping,
) -> GridBuild:
    """Place each Clockify (user, project, hours) row into the grid."""

    known_employees = {normalise(name): name for name in layout.employee_columns}
    known_studies: dict[str, int] = {}
    duplicates: dict[str, list[int]] = defaultdict(list)
    for row in layout.rows:
        key = normalise(row.study)
        duplicates[key].append(row.row)
        known_studies.setdefault(key, row.row)

    build = GridBuild()
    build.ambiguous = {
        label: rows for label, rows in duplicates.items() if len(rows) > 1
    }

    for entry in entries:
        if not entry.hours:
            continue
        if mapping.is_ignored_user(entry.user) or mapping.is_ignored_project(
            entry.project
        ):
            build.ignored_hours += entry.hours
            continue

        employee = mapping.resolve_employee(entry.user, known_employees)
        if employee is None:
            build.unmapped_users[entry.user] += entry.hours
            continue

        study = mapping.resolve_project(entry.project, known_studies_names(layout, mapping))
        row = _resolve_row(entry.project, study, layout, known_studies, mapping)
        if row is None:
            build.unmapped_projects[entry.project] += entry.hours
            continue

        build.grid.add(employee, row, entry.hours)

    return build


def known_studies_names(layout: BreakdownLayout, mapping: Mapping) -> dict[str, str]:
    """Normalised study label -> its exact spelling in column C."""
    return {normalise(row.study): row.study for row in layout.rows}


def _resolve_row(
    project: str,
    mapped_study: str | None,
    layout: BreakdownLayout,
    known_studies: dict[str, int],
    mapping: Mapping,
) -> int | None:
    # An explicit mapping wins, then a normalised match on the project name.
    for candidate in (mapped_study, project):
        if not candidate:
            continue
        row = known_studies.get(normalise(candidate))
        if row is not None:
            return row
    return None


def summarise_build(build: GridBuild) -> list[str]:
    lines = [
        f"hours placed on the grid : {build.mapped_hours:,.2f}",
        f"hours deliberately ignored: {build.ignored_hours:,.2f}",
        f"hours with nowhere to go : {build.dropped_hours:,.2f}",
    ]
    for project, hours in sorted(
        build.unmapped_projects.items(), key=lambda kv: -kv[1]
    ):
        lines.append(f"  unmapped project {project!r}: {hours:,.2f} h")
    for user, hours in sorted(build.unmapped_users.items(), key=lambda kv: -kv[1]):
        lines.append(f"  unmapped user    {user!r}: {hours:,.2f} h")
    for label, rows in sorted(build.ambiguous.items()):
        lines.append(
            f"  study {label!r} is on rows {rows}; hours all went to row {rows[0]}"
        )
    return lines


def starter_mapping(
    entries: Sequence[ProjectHours], layout: BreakdownLayout
) -> dict[str, dict[str, str]]:
    """Draft a mapping.yaml for the names that do not resolve on their own."""

    known_employees = {normalise(n): n for n in layout.employee_columns}
    known_studies = {normalise(r.study): r.study for r in layout.rows}

    employees: dict[str, str] = {}
    projects: dict[str, str] = {}
    for entry in entries:
        if normalise(entry.user) not in known_employees:
            employees.setdefault(entry.user, "")
        if normalise(entry.project) not in known_studies:
            projects.setdefault(entry.project, "")
    return {"employees": employees, "projects": projects}
