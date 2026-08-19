"""Name resolution between Clockify and the workbook."""

from __future__ import annotations

import pytest

from salloc.clockify import ProjectHours, _flatten_summary, _hours
from salloc.config import Mapping, normalise
from salloc.layout import BreakdownLayout
from salloc.model import AllocationRow
from salloc.pipeline import build_grid


def make_layout() -> BreakdownLayout:
    layout = BreakdownLayout()
    layout.employee_columns = {"Nazifaa Vasaya": "D", "Jessica Friesen": "E"}
    layout.rows = [
        AllocationRow(row=9, study="QGJO Overhead", grant="GR034666"),
        AllocationRow(row=10, study="STOP-PEDs RCT", grant="GR039456"),
        AllocationRow(row=20, study="Admin Meetings", kind="overhead"),
    ]
    return layout


def test_normalise_ignores_case_punctuation_and_odd_spaces():
    assert normalise("STOP-PEDs RCT") == normalise("stop peds rct")
    assert normalise("QGJO\xa0Overhead") == normalise("qgjo overhead")


def test_exact_and_near_names_resolve_without_a_mapping():
    entries = [
        ProjectHours(user="Nazifaa Vasaya", project="QGJO Overhead", hours=10.0),
        ProjectHours(user="jessica friesen", project="stop-peds rct", hours=4.0),
    ]
    build = build_grid(entries, make_layout(), Mapping())

    assert build.grid.get("Nazifaa Vasaya", 9) == pytest.approx(10.0)
    assert build.grid.get("Jessica Friesen", 10) == pytest.approx(4.0)
    assert not build.unmapped_projects


def test_unknown_names_are_reported_not_dropped_silently():
    entries = [
        ProjectHours(user="Nazifaa Vasaya", project="Some New Study", hours=7.5),
        ProjectHours(user="Contractor X", project="QGJO Overhead", hours=3.0),
    ]
    build = build_grid(entries, make_layout(), Mapping())

    assert build.unmapped_projects["Some New Study"] == pytest.approx(7.5)
    assert build.unmapped_users["Contractor X"] == pytest.approx(3.0)
    assert build.dropped_hours == pytest.approx(10.5)
    assert build.grid.total() == pytest.approx(0.0)


def test_mapping_file_redirects_a_renamed_project():
    mapping = Mapping(projects={normalise("Overhead (QGJO)"): "QGJO Overhead"})
    entries = [ProjectHours(user="Nazifaa Vasaya", project="Overhead (QGJO)", hours=6.0)]
    build = build_grid(entries, make_layout(), mapping)

    assert build.grid.get("Nazifaa Vasaya", 9) == pytest.approx(6.0)
    assert not build.unmapped_projects


def test_ignored_names_are_counted_separately():
    mapping = Mapping(ignore_projects={normalise("Personal")})
    entries = [ProjectHours(user="Nazifaa Vasaya", project="Personal", hours=2.0)]
    build = build_grid(entries, make_layout(), mapping)

    assert build.ignored_hours == pytest.approx(2.0)
    assert not build.unmapped_projects


def test_repeated_project_names_are_flagged_as_ambiguous():
    layout = make_layout()
    layout.rows.append(AllocationRow(row=30, study="CF Registry", grant="GR004400"))
    layout.rows.append(AllocationRow(row=31, study="CF Registry", grant="GR026309"))
    entries = [ProjectHours(user="Nazifaa Vasaya", project="CF Registry", hours=5.0)]

    build = build_grid(entries, layout, Mapping())
    assert build.ambiguous[normalise("CF Registry")] == [30, 31]
    assert build.grid.get("Nazifaa Vasaya", 30) == pytest.approx(5.0)


def test_summary_report_flattens_user_then_project():
    payload = {
        "groupOne": [
            {
                "_id": "u1",
                "name": "Nazifaa Vasaya",
                "children": [
                    {"_id": "p1", "name": "QGJO Overhead", "duration": 36000},
                    {"_id": "p2", "name": "STOP-PEDs RCT", "duration": 5400},
                ],
            }
        ]
    }
    rows = list(_flatten_summary(payload))
    assert [(r.user, r.project, r.hours) for r in rows] == [
        ("Nazifaa Vasaya", "QGJO Overhead", 10.0),
        ("Nazifaa Vasaya", "STOP-PEDs RCT", 1.5),
    ]


def test_durations_convert_from_seconds():
    assert _hours(3600) == pytest.approx(1.0)
    assert _hours(None) == pytest.approx(0.0)
