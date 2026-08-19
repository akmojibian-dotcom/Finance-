"""Configuration and the Clockify -> workbook name mapping.

Two files, both YAML:

``config.yaml``   credentials, workspace, paths, tolerances.
``mapping.yaml``  the crosswalk from Clockify names to workbook names.

The mapping is deliberately a file rather than fuzzy matching at runtime.  A
project renamed in Clockify must fail loudly and be mapped by a human, because
the alternative -- silently guessing -- puts real dollars on the wrong grant.
Exact and normalised matches are resolved automatically; everything else is
reported as unmapped and blocks the run unless explicitly ignored.
"""

from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import yaml

_PUNCT = re.compile(r"[^a-z0-9]+")


def normalise(text: object) -> str:
    """Case, punctuation and whitespace insensitive key for matching names."""
    lowered = str(text or "").replace("\xa0", " ").replace("​", "").casefold()
    return _PUNCT.sub(" ", lowered).strip()


@dataclass
class ClockifySettings:
    api_key: str = ""
    workspace_id: str = ""
    api_base: str = "https://api.clockify.me/api/v1"
    reports_base: str = "https://reports.api.clockify.me/v1"

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "ClockifySettings":
        settings = cls(
            api_key=str(data.get("api_key") or ""),
            workspace_id=str(data.get("workspace_id") or ""),
            api_base=str(data.get("api_base") or cls.api_base),
            reports_base=str(data.get("reports_base") or cls.reports_base),
        )
        # Environment always wins, so the key never has to live in the repo.
        settings.api_key = os.environ.get("CLOCKIFY_API_KEY", settings.api_key)
        settings.workspace_id = os.environ.get(
            "CLOCKIFY_WORKSPACE_ID", settings.workspace_id
        )
        return settings


@dataclass
class Settings:
    clockify: ClockifySettings = field(default_factory=ClockifySettings)
    template: Path | None = None
    output_dir: Path = Path("out")
    fiscal_year_starts_in_month: int = 4
    tolerance: float = 0.01
    """Dollars. A grant column outside this is reported as not reconciling."""

    hours_tolerance: float = 0.01
    fail_on_unmapped: bool = True

    @classmethod
    def load(cls, path: str | Path) -> "Settings":
        """Read settings, tolerating a missing file.

        Everything here has a usable default and the Clockify credentials can
        come from the environment, so a missing config is not fatal -- the
        commands that genuinely need a value say which one is missing.  A file
        that exists but cannot be parsed is still an error.
        """

        config_path = Path(path)
        data = (
            yaml.safe_load(config_path.read_text()) or {}
            if config_path.is_file()
            else {}
        )
        return cls(
            clockify=ClockifySettings.from_dict(data.get("clockify") or {}),
            template=Path(data["template"]) if data.get("template") else None,
            output_dir=Path(data.get("output_dir") or "out"),
            fiscal_year_starts_in_month=int(
                data.get("fiscal_year_starts_in_month") or 4
            ),
            tolerance=float(data.get("tolerance") or 0.01),
            hours_tolerance=float(data.get("hours_tolerance") or 0.01),
            fail_on_unmapped=bool(data.get("fail_on_unmapped", True)),
        )


@dataclass
class Mapping:
    """Clockify names -> workbook names."""

    employees: dict[str, str] = field(default_factory=dict)
    """normalised Clockify user -> workbook employee column heading."""

    projects: dict[str, str] = field(default_factory=dict)
    """normalised Clockify project -> workbook study label (column C)."""

    ignore_projects: set[str] = field(default_factory=set)
    ignore_users: set[str] = field(default_factory=set)

    @classmethod
    def load(cls, path: str | Path) -> "Mapping":
        """Read the crosswalk, tolerating a missing file.

        An absent mapping is a valid starting state: it means every Clockify
        name is expected to match a workbook name on its own.  Anything that
        does not is reported as unmapped, not guessed at.
        """

        mapping_path = Path(path)
        data = (
            yaml.safe_load(mapping_path.read_text()) or {}
            if mapping_path.is_file()
            else {}
        )
        return cls(
            employees={
                normalise(k): str(v) for k, v in (data.get("employees") or {}).items()
            },
            projects={
                normalise(k): str(v) for k, v in (data.get("projects") or {}).items()
            },
            ignore_projects={normalise(x) for x in (data.get("ignore_projects") or [])},
            ignore_users={normalise(x) for x in (data.get("ignore_users") or [])},
        )

    def resolve_employee(self, clockify_user: str, known: dict[str, str]) -> str | None:
        """``known`` maps normalised workbook names to their exact spelling."""
        key = normalise(clockify_user)
        if key in self.ignore_users:
            return None
        if key in self.employees:
            return self.employees[key]
        return known.get(key)

    def resolve_project(self, clockify_project: str, known: dict[str, str]) -> str | None:
        key = normalise(clockify_project)
        if key in self.ignore_projects:
            return None
        if key in self.projects:
            return self.projects[key]
        return known.get(key)

    def is_ignored_project(self, clockify_project: str) -> bool:
        return normalise(clockify_project) in self.ignore_projects

    def is_ignored_user(self, clockify_user: str) -> bool:
        return normalise(clockify_user) in self.ignore_users
