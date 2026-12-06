"""Build the synthetic sample tracker used by the tests and the quick start.

Every name and number here is invented. The workbook copies the *shapes* real
trackers have: side-by-side blocks on one header row, yearly blocks stacked
down a sheet with changing columns, account names above the header, '+/-' and
'Total' helper columns, German headers with text months, notes next to data,
a shared account counted at 50%, and error cells in unmapped columns.

Run `umbra sample <folder>` to write sample_tracker.xlsx there.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

import openpyxl

from .months import add_months, month_span

FIRST, LAST = "2024-05", "2025-12"
MONTHS = month_span(FIRST, LAST)
GERMAN = {1: "Jan", 2: "Feb", 3: "Mär", 4: "Apr", 5: "Mai", 6: "Jun", 7: "Jul", 8: "Aug",
          9: "Sep", 10: "Okt", 11: "Nov", 12: "Dez"}


def _date(month: str) -> dt.datetime:
    # Month-end-ish date, like many trackers use.
    return dt.datetime(int(month[:4]), int(month[5:]), 28)


def _i(month: str) -> int:
    return MONTHS.index(month)


def usd_eur(month: str) -> float:
    """EUR per 1 USD."""
    return round(0.90 + 0.005 * _i(month), 4)


# Account definitions: name -> (group, currency, share, value function or None for month)
def _v(base: float, step: float, start: str = FIRST):
    def f(month: str) -> float | None:
        if month < start:
            return None
        return round(base + step * (MONTHS.index(month) - MONTHS.index(start)), 2)
    return f


ACCOUNTS = {
    "Harbor Savings": ("Cash (local)", "USD", 1.0, _v(5000, 120)),
    "Harbor Flex": ("Cash (local)", "USD", 1.0, _v(1500, 40)),
    "Harbor Bonds": ("Bonds", "USD", 1.0, _v(3000, 10, "2025-01")),
    "Ridge Cash": ("Cash (local)", "USD", 1.0, _v(800, 25)),
    "Family Deposit": ("Shared", "USD", 0.5, _v(10000, 50)),
    "Kiel Tagesgeld": ("Cash (EUR)", "EUR", 1.0, _v(7000, 90)),
}
ACME = _v(2000, 60, "2025-01")
BOLT = _v(1200, -20, "2025-01")
PRICES = {"ACME": ("USD", _v(41.5, 0.8, "2025-01")), "BOLT": ("USD", _v(12.0, -0.15, "2025-01")),
          "World ETF": ("EUR", _v(98.0, 1.1))}
INCOME = [  # name, account, annual, currency
    ("World ETF distributions", "Kiel Tagesgeld", 240.0, "EUR"),
    ("Tagesgeld interest", "Kiel Tagesgeld", 105.0, "EUR"),
    ("ACME dividends", "Ridge Brokerage", 96.0, "USD"),
    ("Harbor Bonds coupon", "Harbor Bonds", 180.0, "USD"),
]


def truth() -> dict:
    """The numbers the sample workbook holds, in canonical form, for tests."""
    snaps = []
    for m in MONTHS:
        for name, (group, ccy, share, f) in ACCOUNTS.items():
            v = f(m)
            if v is not None:
                snaps.append({"month": m, "account": name, "group": group, "native": v,
                              "currency": ccy, "share": share})
        if ACME(m) is not None:
            snaps.append({"month": m, "account": "Ridge Brokerage", "group": "Stocks",
                          "native": round(ACME(m) + BOLT(m), 2), "currency": "USD", "share": 1.0})
    return {"snapshots": snaps, "fx": {m: usd_eur(m) for m in MONTHS}, "income": INCOME}


def total_eur(month: str, accounts: set[str] | None = None, groups: set[str] | None = None) -> float:
    t = 0.0
    for s in truth()["snapshots"]:
        if s["month"] != month:
            continue
        if accounts and s["account"] not in accounts:
            continue
        if groups and s["group"] not in groups:
            continue
        rate = 1.0 if s["currency"] == "EUR" else usd_eur(month)
        t += s["native"] * s["share"] * rate
    return t


def _block(ws, header_row: int, months: list[str], cols: list[tuple[int, str, object]],
           date_col: int, date_fmt=_date) -> None:
    """Write a header row and data rows. cols: (column index, header, value fn or 'diff:<col>')."""
    ws.cell(header_row, date_col, "Date" if date_fmt is _date else "Datum")
    for c, head, _ in cols:
        ws.cell(header_row, c, head)
    for r, m in enumerate(months, start=header_row + 1):
        ws.cell(r, date_col, date_fmt(m))
        for c, _, fn in cols:
            if isinstance(fn, str) and fn.startswith("diff:"):
                src = int(fn[5:])
                prev = ws.cell(r - 1, src).value if r > header_row + 1 else None
                cur = ws.cell(r, src).value
                ws.cell(r, c, "-" if prev is None or isinstance(prev, str) else round(cur - prev, 2))
            elif callable(fn):
                ws.cell(r, c, fn(m))


def build_sample(path: str | Path) -> Path:
    path = Path(path)
    wb = openpyxl.Workbook()
    y24 = month_span(FIRST, "2024-12")
    y25 = month_span("2025-01", LAST)
    hs, hf, hb = ACCOUNTS["Harbor Savings"][3], ACCOUNTS["Harbor Flex"][3], ACCOUNTS["Harbor Bonds"][3]
    rc, fd, kt = ACCOUNTS["Ridge Cash"][3], ACCOUNTS["Family Deposit"][3], ACCOUNTS["Kiel Tagesgeld"][3]

    # Overview with the check cell
    ov = wb.active
    ov.title = "Overview"
    ov["A1"] = "Sample Family Tracker"
    ov["A7"], ov["B7"] = "Latest month", _date(LAST)
    ov["A8"], ov["B8"] = "Total (EUR)", round(total_eur(LAST), 2)

    # Local: side-by-side blocks, two stacked yearly blocks with different columns
    lo = wb.create_sheet("Local")
    lo["A1"] = "Local accounts (USD)"
    lo["A4"], lo["D4"], lo["J4"], lo["N4"] = "Harbor Savings", "Harbor Flex", "Ridge Cash", "Family Deposit (shared 50%)"
    _block(lo, 6, y24, [(2, "Value", hs), (3, "+/- from last Month", "diff:2"),
                        (4, "Value", hf), (5, "+/- from last Month", "diff:4"),
                        (6, "Total", lambda m: round(hs(m) + hf(m), 2))], date_col=1)
    _block(lo, 6, y24, [(11, "Value", rc), (12, "+/- from last Month", "diff:11")], date_col=10)
    _block(lo, 6, y24, [(15, "Value", fd), (16, "+/- from last Month", "diff:15")], date_col=14)
    lo["G9"] = "*moved 500 to Flex"
    lo["E16"], lo["F16"] = "Yearly change", round(hs("2024-12") - hs(FIRST), 2)

    lo["A19"], lo["D19"], lo["F19"] = "Harbor Savings", "Harbor Flex", "Harbor Bonds (new)"
    _block(lo, 20, y25, [(2, "Value", hs), (3, "+/- from last Month", "diff:2"),
                         (4, "Value", hf), (5, "+/- from last Month", "diff:4"),
                         (6, "Value", hb), (7, "+/- from last Month", "diff:6"),
                         (8, "Total", lambda m: round(hs(m) + hf(m) + hb(m), 2))], date_col=1)
    _block(lo, 20, y25, [(11, "Value", rc), (12, "+/- from last Month", "diff:11")], date_col=10)
    _block(lo, 20, y25, [(15, "Value", fd), (16, "+/- from last Month", "diff:15")], date_col=14)
    lo["Q25"] = "*check again"

    # Abroad: German headers, text months, notes column
    ab = wb.create_sheet("Abroad")
    ab["A4"] = "Kiel Tagesgeld"
    _block(ab, 6, MONTHS, [(2, "Kontostand", kt), (3, "+/- von letztem Monat", "diff:2")], date_col=1,
           date_fmt=lambda m: f"{GERMAN[int(m[5:])]}-{m[2:4]}")
    ab["D10"] = "*Laptop gekauft"

    # Brokerage: wide positions plus a Total used as the account snapshot
    br = wb.create_sheet("Brokerage")
    br["A1"] = "Ridge Brokerage (USD)"
    br["A3"], br["B3"], br["C3"], br["D3"], br["E3"], br["F3"] = "Month", "ACME", "+/-", "BOLT", "+/-", "Total"
    for r, m in enumerate(y25, start=4):
        br.cell(r, 1, _date(m))
        br.cell(r, 2, ACME(m))
        br.cell(r, 4, BOLT(m))
        br.cell(r, 6, round(ACME(m) + BOLT(m), 2))

    # Prices: metadata rows on top, an unmapped live column full of errors
    pr = wb.create_sheet("Prices")
    pr["A4"], pr["B4"], pr["C4"], pr["D4"] = "Key", "ACME", "BOLT", "World ETF"
    pr["A5"], pr["B5"], pr["C5"], pr["D5"] = "Currency", "USD", "USD", "EUR"
    pr["A11"], pr["B11"], pr["C11"], pr["D11"], pr["H11"] = (
        "Month (end-of-month close)", "ACME", "BOLT", "World ETF", "Live")
    for r, m in enumerate(MONTHS, start=12):
        pr.cell(r, 1, _date(m))
        for c, name in ((2, "ACME"), (3, "BOLT"), (4, "World ETF")):
            v = PRICES[name][1](m)
            if v is not None:
                pr.cell(r, c, v)
        pr.cell(r, 8, "#NAME?")

    # FX: both directions; the mapping uses one and code inverts as needed
    fx = wb.create_sheet("FX")
    fx["A3"], fx["B3"], fx["C3"] = "Date", "USD/EUR", "EUR/USD"
    for r, m in enumerate(MONTHS, start=4):
        fx.cell(r, 1, _date(m))
        fx.cell(r, 2, usd_eur(m))
        fx.cell(r, 3, round(1 / usd_eur(m), 6))

    # Income: two side-by-side lists sharing one header row
    inc = wb.create_sheet("Income")
    heads = ["Asset", "Yield", "Amount Owned", "Annual Income BT", "Monthly Income BT"]
    for i, h in enumerate(heads):
        inc.cell(3, 1 + i, h)
        inc.cell(3, 7 + i, h)
    eur = [x for x in INCOME if x[3] == "EUR"]
    usd = [x for x in INCOME if x[3] == "USD"]
    for r, (name, acct, annual, _) in enumerate(eur, start=4):
        inc.cell(r, 1, name), inc.cell(r, 4, annual), inc.cell(r, 5, round(annual / 12, 2)), inc.cell(r, 6, acct)
    inc.cell(4 + len(eur), 1, "Total Annual Income (before taxes)")
    inc.cell(4 + len(eur), 4, sum(x[2] for x in eur))
    for r, (name, acct, annual, _) in enumerate(usd, start=4):
        inc.cell(r, 7, name), inc.cell(r, 10, annual), inc.cell(r, 11, round(annual / 12, 2)), inc.cell(r, 12, acct)
    inc["F3"], inc["L3"] = "Account", "Account"

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


# --------------------------------------------------------------------------- two more layouts
# Used to test `umbra init` on trackers unlike the main sample.

def _save_with_values(wb, path: Path, values: dict) -> None:
    """openpyxl writes formulas without results; add them, as Excel would after a recalculation."""
    import re
    import zipfile

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    names = {ws.title: i for i, ws in enumerate(wb.worksheets, 1)}
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    for sheet, i in names.items():
        key = f"xl/worksheets/sheet{i}.xml"
        xml = files[key].decode()
        for (sh, coord), v in values.items():
            if sh == sheet:
                xml = re.sub(rf'(<c r="{coord}"[^>]*>(?:<f>[^<]*</f>))<v ?/>', rf"\g<1><v>{v!r}</v>", xml)
        files[key] = xml.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in files.items():
            z.writestr(n, data)


SINGLE_MONTHS = month_span("2025-01", "2025-12")


def single_total_truth(month: str) -> dict:
    i = SINGLE_MONTHS.index(month)
    giro = 1200.0 + 40 * i
    tages = 1250.0 if month == "2025-04" else 5000.0 + 25 * i
    broker_usd = 3000.0 + 60 * i
    usd_eur_ = round(0.92 - 0.004 * i, 4)
    joint = 8000.0 + 100 * i
    total = giro + tages + broker_usd * usd_eur_ + 0.5 * joint
    return {"giro": giro, "tages": tages, "broker_usd": broker_usd, "usd_eur": usd_eur_, "joint": joint,
            "total": round(total, 2)}


def build_single_total_sample(path: str | Path) -> Path:
    """One summary total over account sheets, with a sub-total, a USD account converted by a
    rate, a half-owned account (0.5*...) and a typed-in formula (=1000+250)."""
    path = Path(path)
    wb = openpyxl.Workbook()
    su = wb.active
    su.title = "Summary"
    ac, fx, sh = wb.create_sheet("Accounts"), wb.create_sheet("FX"), wb.create_sheet("Shared")
    su["A1"] = "Net worth"
    su["A3"], su["B3"] = "Month", "Total (EUR)"
    ac["A3"], ac["B3"], ac["C3"], ac["D3"], ac["E3"] = "Month", "Girokonto", "Tagesgeld", "Sub-total", "Broker"
    fx["A3"], fx["B3"] = "Month", "USD/EUR"
    sh["AA3"], sh["AB3"] = "Month", "Joint Savings"
    values = {}
    for r, m in enumerate(SINGLE_MONTHS, start=4):
        t = single_total_truth(m)
        for ws, col in ((su, "A"), (ac, "A"), (fx, "A"), (sh, "AA")):
            ws[f"{col}{r}"] = _date(m)
        ac[f"B{r}"] = t["giro"]
        ac[f"C{r}"] = "=1000+250" if m == "2025-04" else t["tages"]
        ac[f"D{r}"] = f"=B{r}+C{r}"
        ac[f"E{r}"] = t["broker_usd"]
        ac[f"E{r}"].number_format = '"$"#,##0.00'
        fx[f"B{r}"] = t["usd_eur"]
        sh[f"AB{r}"] = t["joint"]
        su[f"B{r}"] = f"=Accounts!D{r}+Accounts!E{r}*FX!B{r}+0.5*Shared!AB{r}"
        su[f"B{r}"].number_format = "#,##0.00 €"
        values[("Summary", f"B{r}")] = t["total"]
        values[("Accounts", f"D{r}")] = t["giro"] + t["tages"]
        if m == "2025-04":
            values[("Accounts", f"C{r}")] = t["tages"]
    _save_with_values(wb, path, values)
    return path


LONG_ACCOUNTS = [("Kasse Nord", "EUR", 2500.0, 50.0), ("Pine Savings", "USD", 4000.0, 80.0),
                 ("Depot Süd", "EUR", 7000.0, -30.0)]


def long_truth(month: str) -> float:
    i = SINGLE_MONTHS.index(month)
    rate = round(0.92 - 0.004 * i, 4)
    return round(sum((v + step * i) * (rate if ccy == "USD" else 1) for _, ccy, v, step in LONG_ACCOUNTS), 2)


def build_long_sample(path: str | Path) -> Path:
    """One row per month and account, with a currency column and a summary total cell."""
    path = Path(path)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Balances"
    ws.append(["Month", "Account", "Balance", "Currency"])
    for i, m in enumerate(SINGLE_MONTHS):
        for name, ccy, v, step in LONG_ACCOUNTS:
            ws.append([_date(m), name, v + step * i, ccy])
    fx = wb.create_sheet("Rates")
    fx.append(["Month", "USD/EUR"])
    for i, m in enumerate(SINGLE_MONTHS):
        fx.append([_date(m), round(0.92 - 0.004 * i, 4)])
    su = wb.create_sheet("Summary")
    su["A2"], su["B2"] = "Total (EUR)", long_truth(SINGLE_MONTHS[-1])
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


__all__ = ["build_sample", "build_single_total_sample", "build_long_sample", "truth", "total_eur", "usd_eur", "MONTHS", "FIRST", "LAST", "add_months"]
