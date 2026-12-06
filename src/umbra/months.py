"""Month parsing and arithmetic. Every month in umbra is a 'YYYY-MM' string."""

from __future__ import annotations

import datetime as dt
import re

# English, German and Indonesian month names/abbreviations seen in real trackers.
_MONTH_NAMES = {
    "jan": 1, "january": 1, "januar": 1, "januari": 1,
    "feb": 2, "february": 2, "februar": 2, "februari": 2,
    "mar": 3, "march": 3, "mär": 3, "märz": 3, "maret": 3, "mrz": 3,
    "apr": 4, "april": 4,
    "may": 5, "mai": 5, "mei": 5,
    "jun": 6, "june": 6, "juni": 6,
    "jul": 7, "july": 7, "juli": 7,
    "aug": 8, "august": 8, "agu": 8, "agustus": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10, "okt": 10, "oktober": 10,
    "nov": 11, "november": 11, "nop": 11,
    "dec": 12, "december": 12, "dez": 12, "dezember": 12, "des": 12, "desember": 12,
}

_EXCEL_EPOCH = dt.date(1899, 12, 30)


def _fmt(year: int, month: int) -> str | None:
    if 1 <= month <= 12 and 1900 <= year <= 2200:
        return f"{year:04d}-{month:02d}"
    return None


def _year(y: str) -> int:
    n = int(y)
    return n + 2000 if n < 100 else n


def parse_month(value: object) -> str | None:
    """Turn a cell value into 'YYYY-MM', or None if it is not a month."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (dt.datetime, dt.date)):
        return _fmt(value.year, value.month)
    if isinstance(value, (int, float)):
        # Excel serial date (roughly 1954..2119)
        if 20000 <= value <= 80000:
            d = _EXCEL_EPOCH + dt.timedelta(days=int(value))
            return _fmt(d.year, d.month)
        return None
    if not isinstance(value, str):
        return None
    s = value.strip().lower()
    if not s:
        return None
    # 2024-05, 2024-05-31, 2024/05
    m = re.fullmatch(r"(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2})?(?:[ t].*)?", s)
    if m:
        return _fmt(int(m.group(1)), int(m.group(2)))
    # 31.05.2024, 05/2024, 31/05/24
    m = re.fullmatch(r"(?:\d{1,2}[./])?(\d{1,2})[./](\d{2}|\d{4})", s)
    if m:
        return _fmt(_year(m.group(2)), int(m.group(1)))
    # Aug-24, Aug 2024, August 2024, Mai '24
    m = re.fullmatch(r"([a-zäö]+)\.?[\s\-/']*'?(\d{2}|\d{4})", s)
    if m and m.group(1) in _MONTH_NAMES:
        return _fmt(_year(m.group(2)), _MONTH_NAMES[m.group(1)])
    return None


def add_months(month: str, n: int) -> str:
    y, m = int(month[:4]), int(month[5:7])
    total = y * 12 + (m - 1) + n
    return f"{total // 12:04d}-{total % 12 + 1:02d}"


def months_between(start: str, end: str) -> int:
    """Number of months from start to end (end - start)."""
    return (int(end[:4]) * 12 + int(end[5:7])) - (int(start[:4]) * 12 + int(start[5:7]))


def month_span(start: str, end: str) -> list[str]:
    return [add_months(start, i) for i in range(months_between(start, end) + 1)]
