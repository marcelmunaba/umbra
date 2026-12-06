import datetime as dt

import pytest

from umbra.months import add_months, month_span, months_between, parse_month


@pytest.mark.parametrize("value,expected", [
    (dt.datetime(2024, 5, 31), "2024-05"),
    (dt.date(2025, 1, 1), "2025-01"),
    ("2024-05", "2024-05"),
    ("2024-05-31", "2024-05"),
    ("31.05.2024", "2024-05"),
    ("05/2024", "2024-05"),
    ("Aug-24", "2024-08"),
    ("Mai-24", "2024-05"),
    ("Okt 2024", "2024-10"),
    ("Mär-25", "2025-03"),
    ("December 2025", "2025-12"),
    (45444, "2024-06"),  # Excel serial for 2024-06-01
])
def test_parse_month(value, expected):
    assert parse_month(value) == expected


@pytest.mark.parametrize("value", [None, "", "Date", "Total", "+/- from last Month", 12.5, True, "13/2024"])
def test_not_a_month(value):
    assert parse_month(value) is None


def test_arithmetic():
    assert add_months("2024-11", 3) == "2025-02"
    assert add_months("2025-01", -1) == "2024-12"
    assert months_between("2024-05", "2025-12") == 19
    assert month_span("2024-11", "2025-02") == ["2024-11", "2024-12", "2025-01", "2025-02"]
