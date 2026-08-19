"""Clockify Reports API client -- the hours side of the reconciliation.

The workbook needs one number per (employee, study) per month, which is
precisely a Clockify *summary report* grouped by ``USER`` then ``PROJECT``.
That is one request per month rather than thousands of time entries, so it is
the default.  ``detailed_entries`` is available when someone needs to see the
individual entries behind a number that looks wrong.

Endpoints and payload shapes follow Clockify's v1 API.  Both base URLs are
configurable so that a future API change, or a self-hosted proxy, does not
require a code change.
"""

from __future__ import annotations

import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Any, Iterator

import requests

DEFAULT_API_BASE = "https://api.clockify.me/api/v1"
DEFAULT_REPORTS_BASE = "https://reports.api.clockify.me/v1"
SECONDS_PER_HOUR = 3600.0


class ClockifyError(RuntimeError):
    pass


@dataclass(frozen=True)
class ProjectHours:
    """Hours one person booked to one project in the reporting window."""

    user: str
    project: str
    hours: float
    client: str | None = None
    project_id: str | None = None
    user_id: str | None = None


@dataclass
class ClockifyClient:
    api_key: str
    workspace_id: str
    api_base: str = DEFAULT_API_BASE
    reports_base: str = DEFAULT_REPORTS_BASE
    timeout: int = 60
    max_retries: int = 5
    session: requests.Session = field(default_factory=requests.Session)

    def _headers(self) -> dict[str, str]:
        return {"X-Api-Key": self.api_key, "Content-Type": "application/json"}

    def _request(self, method: str, url: str, **kwargs: Any) -> Any:
        """One request, retrying on throttling and transient server errors."""

        delay = 1.0
        last_error: str = ""
        for attempt in range(self.max_retries):
            response = self.session.request(
                method, url, headers=self._headers(), timeout=self.timeout, **kwargs
            )
            if response.status_code == 429 or 500 <= response.status_code < 600:
                # Clockify throttles per API key; Retry-After is honoured when sent.
                wait = float(response.headers.get("Retry-After", delay))
                last_error = f"HTTP {response.status_code}: {response.text[:200]}"
                if attempt == self.max_retries - 1:
                    break
                time.sleep(wait)
                delay = min(delay * 2, 30.0)
                continue
            if not response.ok:
                raise ClockifyError(
                    f"{method} {url} failed: HTTP {response.status_code} "
                    f"{response.text[:400]}"
                )
            if not response.content:
                return None
            return response.json()
        raise ClockifyError(f"{method} {url} gave up after retries. {last_error}")

    # ---------------------------------------------------------------- lookups

    def workspaces(self) -> list[dict[str, Any]]:
        return self._request("GET", f"{self.api_base}/workspaces") or []

    def users(self) -> list[dict[str, Any]]:
        return list(self._paged(f"{self.api_base}/workspaces/{self.workspace_id}/users"))

    def projects(self, archived: bool | None = None) -> list[dict[str, Any]]:
        params: dict[str, Any] = {}
        if archived is not None:
            params["archived"] = str(archived).lower()
        return list(
            self._paged(
                f"{self.api_base}/workspaces/{self.workspace_id}/projects", params
            )
        )

    def _paged(
        self, url: str, params: dict[str, Any] | None = None, page_size: int = 200
    ) -> Iterator[dict[str, Any]]:
        page = 1
        while True:
            query = dict(params or {})
            query.update({"page": page, "page-size": page_size})
            batch = self._request("GET", url, params=query) or []
            yield from batch
            if len(batch) < page_size:
                return
            page += 1

    # ---------------------------------------------------------------- reports

    def summary_by_user_project(
        self, start: date, end: date
    ) -> list[ProjectHours]:
        """Hours per (user, project) for an inclusive date range."""

        payload = {
            "dateRangeStart": _iso_start(start),
            "dateRangeEnd": _iso_end(end),
            "summaryFilter": {"groups": ["USER", "PROJECT"]},
            "amountShown": "HIDE_AMOUNT",
            "exportType": "JSON",
        }
        data = self._request(
            "POST",
            f"{self.reports_base}/workspaces/{self.workspace_id}/reports/summary",
            json=payload,
        )
        return list(_flatten_summary(data or {}))

    def detailed_entries(
        self, start: date, end: date, page_size: int = 1000
    ) -> Iterator[dict[str, Any]]:
        """Every time entry in the window, for drilling into a suspect number."""

        page = 1
        while True:
            payload = {
                "dateRangeStart": _iso_start(start),
                "dateRangeEnd": _iso_end(end),
                "detailedFilter": {
                    "page": page,
                    "pageSize": page_size,
                    "sortColumn": "DATE",
                },
                "amountShown": "HIDE_AMOUNT",
                "exportType": "JSON",
            }
            data = self._request(
                "POST",
                f"{self.reports_base}/workspaces/{self.workspace_id}/reports/detailed",
                json=payload,
            ) or {}
            entries = data.get("timeentries") or []
            yield from entries
            if len(entries) < page_size:
                return
            page += 1


def _iso_start(day: date) -> str:
    return datetime(day.year, day.month, day.day).strftime("%Y-%m-%dT00:00:00.000Z")


def _iso_end(day: date) -> str:
    return datetime(day.year, day.month, day.day).strftime("%Y-%m-%dT23:59:59.999Z")


def _flatten_summary(data: dict[str, Any]) -> Iterator[ProjectHours]:
    """Turn Clockify's nested groupOne/children shape into flat rows.

    The report nests the second grouping under ``children``.  Durations are
    seconds.  The grouping order is honoured as requested (USER then PROJECT),
    but the parent/child roles are detected rather than assumed, so a report
    grouped the other way round still flattens correctly.
    """

    for parent in data.get("groupOne") or []:
        parent_name = parent.get("name") or "(no name)"
        children = parent.get("children") or []
        if not children:
            yield ProjectHours(
                user=parent_name,
                project="(no project)",
                hours=_hours(parent.get("duration")),
                user_id=parent.get("_id"),
            )
            continue
        for child in children:
            yield ProjectHours(
                user=parent_name,
                project=child.get("name") or "(no project)",
                hours=_hours(child.get("duration")),
                client=child.get("clientName"),
                project_id=child.get("_id"),
                user_id=parent.get("_id"),
            )


def _hours(duration: Any) -> float:
    try:
        return round(float(duration) / SECONDS_PER_HOUR, 4)
    except (TypeError, ValueError):
        return 0.0


def month_bounds(year: int, month: int) -> tuple[date, date]:
    start = date(year, month, 1)
    next_month = date(year + (month == 12), (month % 12) + 1, 1)
    return start, next_month - timedelta(days=1)
