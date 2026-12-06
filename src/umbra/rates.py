"""Extra exchange rates from a rates table, in a CSV file or a sheet of the workbook.

They only fill months the mapped rate sources don't cover. Two layouts work:

Long, one rate per row:            Wide, one column per currency pair:
    month,from,to,rate                 Month,USD/EUR,IDR/EUR
    2026-01,USD,EUR,0.92               2026-01,0.92,0.0000545
    2026-01,IDR,EUR,0.0000545          2026-02,0.93,0.0000551

A pair header "A/B" means the price of 1 A in B (so USD/EUR = 0.92 means
1 USD = 0.92 EUR). Blank cells and spreadsheet errors are skipped.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from openpyxl.utils import get_column_letter

from .months import parse_month

SHEET_NAMES = ("rates", "fx", "fx rates", "exchange rates", "currency rates", "umbra rates")
_PAIR = re.compile(r"^\s*([A-Za-z]{3})\s*(?:/|→|->|to)\s*([A-Za-z]{3})\s*$")
_MONTH = {"month", "date", "datum", "bulan", "period", "monat"}
_LONG = {
    "from": {"from", "from_ccy", "from currency", "base"},
    "to": {"to", "to_ccy", "to currency", "quote"},
    "rate": {"rate", "fx", "fx rate", "kurs"},
}
HEADER_SCAN_ROWS = 30


@dataclass
class RatesTable:
    kind: str                      # "long" or "wide"
    header_row: int
    month_col: int
    cols: dict = field(default_factory=dict)   # long: from/to/rate -> col; wide: col -> (from, to)


@dataclass
class RatesRead:
    rows: list[dict]
    skipped: int = 0               # blank-but-present, error or non-numeric rate cells
    future: int = 0                # rows dated after the current month


def _header(v) -> str | None:
    return v.strip().lower() if isinstance(v, str) and v.strip() else None


def find_table(ws) -> RatesTable | None:
    """Locate a rates table: the first row with a month header plus long or wide rate headers."""
    for r in range(1, min(ws.max_row, HEADER_SCAN_ROWS) + 1):
        heads = {c: _header(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)}
        month_cols = [c for c, h in heads.items() if h and (h in _MONTH or h.startswith("month"))]
        if not month_cols:
            continue
        mc = month_cols[0]
        long_cols = {k: next((c for c, h in heads.items() if h in names), None) for k, names in _LONG.items()}
        if all(long_cols.values()):
            return RatesTable("long", r, mc, long_cols)
        # Wide: pair columns to the right of the month column, up to a blank or the next block.
        pairs = {}
        for c in range(mc + 1, ws.max_column + 1):
            h = heads.get(c)
            if h is None or h in _MONTH or h.startswith("month"):
                break
            m = _PAIR.match(ws.cell(r, c).value)
            if m:
                pairs[c] = (m.group(1).upper(), m.group(2).upper())
        if pairs:
            return RatesTable("wide", r, mc, pairs)
    return None


def _rate(v) -> float | None:
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) if v > 0 else None
    if isinstance(v, str):
        try:
            x = float(v.strip().replace(",", ""))
            return x if x > 0 else None
        except ValueError:
            return None
    return None


def read_table(ws, table: RatesTable, label: str, current_month: str | None) -> RatesRead:
    out = RatesRead(rows=[])
    sheet = ws.title
    for r in range(table.header_row + 1, ws.max_row + 1):
        month = parse_month(ws.cell(r, table.month_col).value)
        if month is None:
            if ws.cell(r, table.month_col).value is None:
                break
            continue
        if current_month and month > current_month:
            out.future += 1
            continue
        if table.kind == "long":
            frm = ws.cell(r, table.cols["from"]).value
            to = ws.cell(r, table.cols["to"]).value
            cells = [(table.cols["rate"], str(frm or "").strip().upper(), str(to or "").strip().upper())]
        else:
            cells = [(c, f, t) for c, (f, t) in table.cols.items()]
        for c, frm, to in cells:
            raw = ws.cell(r, c).value
            if raw is None or (isinstance(raw, str) and not raw.strip()):
                continue
            rate = _rate(raw)
            if rate is None or not (len(frm) == 3 and len(to) == 3) or frm == to:
                out.skipped += 1
                continue
            out.rows.append({"month": month, "from_ccy": frm, "to_ccy": to, "rate": rate,
                             "source": label, "cell": f"'{sheet}'!{get_column_letter(c)}{r}"})
    return out


def fill_missing(existing: list[dict], extra: list[dict]) -> list[dict]:
    """Rates from `extra` for month/pairs that `existing` has in neither direction."""
    have = {(r["month"], frozenset((r["from_ccy"], r["to_ccy"]))) for r in existing}
    added = []
    for r in extra:
        k = (r["month"], frozenset((r["from_ccy"], r["to_ccy"])))
        if k not in have:
            have.add(k)
            added.append(r)
    return added
