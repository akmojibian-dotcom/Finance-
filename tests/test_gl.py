"""GL parsing: the rules the workbook implements as helper-column formulas."""

from __future__ import annotations

import datetime as dt

import pytest

from salloc.gl import (
    GLLine,
    _as_float,
    clean_supplier,
    fiscal_months_to_date,
    fiscal_year_for,
    summarise,
)


def line(employee, account, amount, day):
    return GLLine(
        employee=employee, account=account, amount=amount, accounting_date=day
    )


def test_former_worker_suffix_is_stripped():
    assert clean_supplier("Jane Doe (Former Worker)") == "Jane Doe"
    assert clean_supplier("  Jane Doe  ") == "Jane Doe"
    assert clean_supplier(None) == ""


@pytest.mark.parametrize(
    "day, expected",
    [
        (dt.date(2026, 4, 1), "FY2026/2027"),
        (dt.date(2026, 12, 31), "FY2026/2027"),
        (dt.date(2027, 3, 31), "FY2026/2027"),
        (dt.date(2026, 3, 31), "FY2025/2026"),
    ],
)
def test_fiscal_year_runs_april_to_march(day, expected):
    assert line("A", "5010", 1.0, day).fiscal_year == expected
    assert fiscal_year_for(day.year, day.month) == expected


def test_fiscal_months_to_date_starts_in_april():
    assert fiscal_months_to_date(4) == (4,)
    assert fiscal_months_to_date(7) == (4, 5, 6, 7)
    assert fiscal_months_to_date(2) == (4, 5, 6, 7, 8, 9, 10, 11, 12, 1, 2)


def test_accounts_split_into_salary_benefits_and_other():
    assert line("A", "5010:Salaries | Staff", 1, dt.date(2026, 4, 1)).bucket == "salary"
    assert line("A", "5020:Salaries | Student", 1, dt.date(2026, 4, 1)).bucket == "salary"
    assert line("A", "5100:Benefits", 1, dt.date(2026, 4, 1)).bucket == "benefits"
    assert line("A", "6300:Travel", 1, dt.date(2026, 4, 1)).bucket == "other"


def test_summarise_filters_by_fiscal_year_and_month():
    lines = [
        line("Jane", "5010:Salaries | Staff", 100.0, dt.date(2026, 4, 15)),
        line("Jane", "5100:Benefits", 20.0, dt.date(2026, 4, 20)),
        line("Jane", "5010:Salaries | Staff", 999.0, dt.date(2026, 5, 15)),
        line("Jane", "5010:Salaries | Staff", 888.0, dt.date(2026, 3, 15)),
    ]
    actuals = summarise(lines, "FY2026/2027", [4])

    assert actuals.salary["Jane"] == pytest.approx(100.0)
    assert actuals.benefits["Jane"] == pytest.approx(20.0)
    assert actuals.total() == pytest.approx(120.0)


def test_summarise_accumulates_across_a_year_to_date_range():
    lines = [
        line("Jane", "5010:Salaries | Staff", 100.0, dt.date(2026, 4, 15)),
        line("Jane", "5010:Salaries | Staff", 150.0, dt.date(2026, 5, 15)),
    ]
    actuals = summarise(lines, "FY2026/2027", fiscal_months_to_date(5))
    assert actuals.salary["Jane"] == pytest.approx(250.0)


def test_negative_and_formatted_amounts_parse():
    assert _as_float("(1,234.56)") == pytest.approx(-1234.56)
    assert _as_float("$1,000") == pytest.approx(1000.0)
    assert _as_float("") is None
