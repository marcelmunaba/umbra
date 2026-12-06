"""The five read-only tools the model can call.

Contract (from the project plan):
- Tools never write. They only run SELECTs over the canonical tables.
- Every answer carries the month it refers to.
- An unknown month, scope or asset returns {"error": ...}, never a guessed value.
- Currency conversion uses only fx_rates from the workbook, for that same month.
"""

from __future__ import annotations

import json
import sqlite3
from typing import Any, Callable

from .db import get_meta
from .months import add_months, months_between, parse_month

NOT_TRACKED = "not tracked in this workbook"


class ToolError(Exception):
    pass


# --------------------------------------------------------------------------- helpers


def _r(x: float | None, nd: int = 2) -> float | None:
    return None if x is None else round(x, nd)


def _base(conn: sqlite3.Connection) -> str:
    return get_meta(conn, "base_currency", "EUR") or "EUR"


def _snapshot_months(conn: sqlite3.Connection) -> list[str]:
    return [r[0] for r in conn.execute("SELECT DISTINCT month FROM snapshots ORDER BY month")]


def _resolve_month(conn: sqlite3.Connection, month: str | None, available: list[str], what: str) -> str:
    if not available:
        raise ToolError(f"No {what} data has been imported.")
    latest = available[-1]
    key = str(month).strip().lower() if month is not None else ""
    if key in ("", "latest", "now", "current", "this month"):
        return latest
    if key in ("year_start", "ytd", "start of year", "this year", "year to date"):
        # Year to date runs from the end of last year, when that month exists.
        prev_dec = f"{int(latest[:4]) - 1}-12"
        return prev_dec if prev_dec in available else next(m for m in available if m >= f"{latest[:4]}-01")
    if key in ("previous", "last month", "previous month"):
        return available[-2] if len(available) > 1 else latest
    if key.lstrip("-").isdigit() and len(key.lstrip("-")) <= 3:
        m = add_months(latest, -abs(int(key)))   # "-6" or "6": that many months before the latest
    elif key.isdigit() and len(key) == 6:
        m = f"{key[:4]}-{key[4:]}"                # 202601
    else:
        m = parse_month(month)
    if m is None:
        raise ToolError(f"Could not read {month!r} as a month. Use YYYY-MM, e.g. {latest}; the data covers "
                        f"{available[0]} to {latest}. 'year_start' or '-6' (6 months back) also work.")
    if m not in available:
        raise ToolError(f"No {what} data for {m}. Available: {available[0]} to {available[-1]}.")
    return m


def _resolve_scope(conn: sqlite3.Connection, scope: str | None) -> tuple[str, str | None]:
    """Return (kind, name) where kind is 'all', 'account' or 'group'."""
    if scope in (None, "", "all", "total", "portfolio"):
        return "all", None
    kind, _, name = str(scope).partition(":")
    if not name:
        kind, name = "", kind
    kind, name = kind.strip().lower(), name.strip()
    accounts = [r[0] for r in conn.execute("SELECT DISTINCT account FROM snapshots")]
    groups = [r[0] for r in conn.execute("SELECT DISTINCT group_name FROM snapshots WHERE group_name IS NOT NULL")]
    if kind in ("", "account"):
        for a in accounts:
            if a.lower() == name.lower():
                return "account", a
    if kind in ("", "group"):
        for g in groups:
            if g.lower() == name.lower():
                return "group", g
    raise ToolError(f"Unknown scope {scope!r}. Accounts: {', '.join(sorted(accounts))}. "
                    f"Groups: {', '.join(sorted(groups)) or 'none'}.")


def _rate(conn: sqlite3.Connection, month: str, frm: str, to: str) -> tuple[float, str] | None:
    """(rate, where it came from) for 1 frm in to, using the stored pair or its inverse."""
    row = conn.execute("SELECT rate, source FROM fx_rates WHERE month=? AND from_ccy=? AND to_ccy=?",
                       (month, frm, to)).fetchone()
    if row:
        return row[0], row[1] or "workbook"
    row = conn.execute("SELECT rate, source FROM fx_rates WHERE month=? AND from_ccy=? AND to_ccy=?",
                       (month, to, frm)).fetchone()
    if row and row[0]:
        return 1.0 / row[0], f"{row[1] or 'workbook'} (inverted)"
    return None


def convert(conn: sqlite3.Connection, amount: float, frm: str, to: str, month: str,
            used: dict | None = None) -> float:
    """Convert with that month's rate. Records the rates it used in `used`, if given."""
    frm, to = frm.upper(), to.upper()
    if frm == to:
        return amount
    legs = []
    direct = _rate(conn, month, frm, to)
    if direct:
        legs = [(frm, to, *direct)]
    else:
        base = _base(conn)
        if base not in (frm, to):
            r1, r2 = _rate(conn, month, frm, base), _rate(conn, month, base, to)
            if r1 and r2:
                legs = [(frm, base, *r1), (base, to, *r2)]
    if not legs:
        raise ToolError(f"No {frm}→{to} exchange rate for {month} in the workbook or rates file.")
    rate = 1.0
    for f, t, r, src in legs:
        rate *= r
        if used is not None:
            used[(month, f, t)] = {"month": month, "pair": f"{f}→{t}", "rate": r, "source": src}
    return amount * rate


def _rates_used(used: dict) -> list[dict]:
    return [used[k] for k in sorted(used)]


def _currency(conn: sqlite3.Connection, currency: str | None) -> str:
    return (currency or _base(conn)).strip().upper()


def _total(conn: sqlite3.Connection, month: str, currency: str, kind: str, name: str | None,
           used: dict | None = None) -> tuple[float, int]:
    sql = "SELECT value, currency FROM snapshots WHERE month = ?"
    args: list[Any] = [month]
    if kind == "account":
        sql += " AND account = ?"
        args.append(name)
    elif kind == "group":
        sql += " AND group_name = ?"
        args.append(name)
    rows = conn.execute(sql, args).fetchall()
    if not rows:
        gaps = _gaps(conn, [month], kind, name)
        why = " (the cells were spreadsheet errors in the workbook)" if gaps else ""
        raise ToolError(f"No values for {name or 'the portfolio'} in {month}{why}.")
    return sum(convert(conn, r["value"], r["currency"], currency, month, used) for r in rows), len(rows)


def _breakdown(conn: sqlite3.Connection, month: str, currency: str, kind: str, name: str | None,
               by: str, total: float) -> list[dict]:
    col = "group_name" if by == "group" else "account"
    sql = f"SELECT {col} AS k, value, currency FROM snapshots WHERE month = ?"
    args: list[Any] = [month]
    if kind in ("account", "group"):
        sql += " AND " + ("account" if kind == "account" else "group_name") + " = ?"
        args.append(name)
    parts: dict[str, float] = {}
    for r in conn.execute(sql, args).fetchall():
        k = r["k"] or "(no group)"
        parts[k] = parts.get(k, 0.0) + convert(conn, r["value"], r["currency"], currency, month)
    return [{by: k, "value": _r(v), "share_pct": round(100 * v / total, 1) if total else None}
            for k, v in sorted(parts.items(), key=lambda x: -x[1])]


def _gaps(conn: sqlite3.Connection, months: list[str], kind: str, name: str | None) -> dict | None:
    """Accounts whose value is missing (spreadsheet error at import) in these months and scope."""
    sql = f"SELECT DISTINCT g.month, g.account, g.cell FROM gaps g WHERE g.month IN ({','.join('?' * len(months))})"
    args: list[Any] = list(months)
    if kind == "account":
        sql += " AND g.account = ?"
        args.append(name)
    elif kind == "group":
        sql += " AND g.account IN (SELECT account FROM snapshots WHERE group_name = ?)"
        args.append(name)
    rows = conn.execute(sql + " ORDER BY g.month, g.account", args).fetchall()
    if not rows:
        return None
    missing: dict[str, list[str]] = {}
    for r in rows:
        missing.setdefault(r["month"], [])
        if r["account"] not in missing[r["month"]]:
            missing[r["month"]].append(r["account"])
    return {"missing_values": missing,
            "note": "Some cells for these accounts were spreadsheet errors (e.g. #N/A) and were "
                    "skipped, so this figure is too low. Re-save the workbook in Excel to fix."}


def _scope_label(kind: str, name: str | None) -> str:
    return "all" if kind == "all" else f"{kind}:{name}"


def _safe(fn: Callable[..., dict]) -> Callable[..., dict]:
    def wrapper(*args, **kwargs):
        try:
            return fn(*args, **kwargs)
        except ToolError as e:
            return {"error": str(e)}
    wrapper.__name__, wrapper.__doc__ = fn.__name__, fn.__doc__
    return wrapper


# --------------------------------------------------------------------------- tools


@_safe
def get_total(conn: sqlite3.Connection, month: str | None = None, currency: str | None = None,
              scope: str | None = "all", by: str | None = None) -> dict:
    """Total value for a month (default latest) in a currency (default base), for all / an account / a group.
    With by='group' or by='account', also the value and % share of each: the allocation."""
    m = _resolve_month(conn, month, _snapshot_months(conn), "snapshot")
    kind, name = _resolve_scope(conn, scope)
    ccy = _currency(conn, currency)
    used: dict = {}
    total, n = _total(conn, m, ccy, kind, name, used)
    out = {"month": m, "currency": ccy, "scope": _scope_label(kind, name),
           "total": _r(total), "accounts_counted": n}
    if by:
        if by not in ("group", "account"):
            raise ToolError("by must be 'group' or 'account'.")
        out["breakdown"] = _breakdown(conn, m, ccy, kind, name, by, total)
    if used:
        out["rates_used"] = _rates_used(used)
    gaps = _gaps(conn, [m], kind, name)
    if gaps:
        out["incomplete"] = gaps
    return out


@_safe
def compare_periods(conn: sqlite3.Connection, from_month: str, to_month: str | None = None,
                    scope: str | None = "all", currency: str | None = None) -> dict:
    """Start, end, change, change % (and annualised % for spans of 12+ months) between two months,
    plus the highest and lowest month in between."""
    months = _snapshot_months(conn)
    start = _resolve_month(conn, from_month, months, "snapshot")
    end = _resolve_month(conn, to_month, months, "snapshot")
    if start > end:
        start, end = end, start
    kind, name = _resolve_scope(conn, scope)
    ccy = _currency(conn, currency)
    used: dict = {}
    a, _ = _total(conn, start, ccy, kind, name, used)
    b, _ = _total(conn, end, ccy, kind, name, used)
    span = months_between(start, end)
    pct = (b - a) / a * 100 if a else None
    ann = None
    if span >= 12 and a > 0 and b > 0:
        ann = ((b / a) ** (12 / span) - 1) * 100
    out = {"from_month": start, "to_month": end, "months": span, "currency": ccy,
           "scope": _scope_label(kind, name), "start": _r(a), "end": _r(b),
           "change": _r(b - a), "change_pct": _r(pct), "annualised_pct": _r(ann)}
    series = {}
    for m in (x for x in months if start <= x <= end):
        try:
            series[m] = _total(conn, m, ccy, kind, name, used)[0]
        except ToolError:
            continue  # a month without a needed rate is left out of the high/low
    if series:
        hi, lo = max(series, key=series.get), min(series, key=series.get)
        out["highest"] = {"month": hi, "total": _r(series[hi])}
        out["lowest"] = {"month": lo, "total": _r(series[lo])}
    if used:
        out["rates_used"] = _rates_used(used)
    gaps = _gaps(conn, [start, end], kind, name)
    if gaps:
        low = [w for w, m in (("start", start), ("end", end)) if m in gaps["missing_values"]]
        effect = {"start": "so the start value is too low and the change looks bigger than it was",
                  "end": "so the end value is too low and the change looks smaller than it was"}
        gaps["note"] = ("Some cells were spreadsheet errors and were skipped, "
                        + "; ".join(effect[w] for w in low) + ". The change is not reliable.")
        out["incomplete"] = gaps
    return out


@_safe
def get_positions(conn: sqlite3.Connection, month: str | None = None, account: str | None = None,
                  asset: str | None = None) -> dict:
    """Holdings inside accounts (single stocks, ETF lines, coins) with value and currency for a month
    (default latest). A note says what the sheet lists for it, e.g. which ETFs one column holds.
    Use it for 'which stocks / ETFs / coins do I have'."""
    months = [r[0] for r in conn.execute("SELECT DISTINCT month FROM positions ORDER BY month")]
    if not months:
        return {"error": f"Positions are {NOT_TRACKED}."}
    m = _resolve_month(conn, month, months, "position")
    sql, args = "SELECT account, asset, quantity, value, currency FROM positions WHERE month = ?", [m]
    if account:
        sql += " AND lower(account) = lower(?)"
        args.append(account)
    if asset:
        known = {r[0].lower() for r in conn.execute("SELECT DISTINCT asset FROM positions")}
        if asset.lower() not in known and conn.execute(
                "SELECT 1 FROM snapshots WHERE lower(group_name) = lower(?) LIMIT 1", (asset,)).fetchone():
            # A group ("Stocks", "ETFs"): the holdings of every account in it.
            sql += (" AND account IN (SELECT account FROM snapshots WHERE month = ? AND "
                    "lower(group_name) = lower(?))")
            args += [m, asset]
        else:
            sql += " AND lower(asset) = lower(?)"
            args.append(asset)
    rows = conn.execute(sql + " ORDER BY account, asset", args).fetchall()
    if not rows:
        assets = sorted({r[0] for r in conn.execute("SELECT asset FROM positions")})
        raise_msg = f"No positions match in {m}. Known assets: {', '.join(assets)}."
        return {"error": raise_msg}
    notes = json.loads(get_meta(conn, "position_notes") or "{}")
    out = []
    for r in rows:
        p = {"account": r["account"], "asset": r["asset"], "quantity": r["quantity"],
             "value": _r(r["value"]), "currency": r["currency"]}
        if note := notes.get(f"{r['account']}|{r['asset']}"):
            p["note"] = note   # what the sheet says is inside (e.g. the ETFs in one column)
        out.append(p)
    return {"month": m, "positions": out}


@_safe
def get_price(conn: sqlite3.Connection, instrument: str, month: str | None = None) -> dict:
    """Month-end price of an instrument, or the latest price if no month is given."""
    if not conn.execute("SELECT 1 FROM prices LIMIT 1").fetchone():
        return {"error": f"Prices are {NOT_TRACKED}."}
    names = [r[0] for r in conn.execute("SELECT DISTINCT instrument FROM prices")]
    match = next((n for n in names if n.lower() == str(instrument).strip().lower()), None)
    if match is None:
        return {"error": f"Unknown instrument {instrument!r}. Known: {', '.join(sorted(names))}."}
    months = [r[0] for r in conn.execute(
        "SELECT month FROM prices WHERE instrument = ? ORDER BY month", (match,))]
    if month in (None, "", "latest"):
        row = conn.execute("SELECT * FROM prices WHERE instrument = ? AND is_latest = 1", (match,)).fetchone()
    else:
        m = _resolve_month(conn, month, months, f"{match} price")
        row = conn.execute("SELECT * FROM prices WHERE instrument = ? AND month = ?", (match, m)).fetchone()
    return {"instrument": match, "month": row["month"], "price": row["price"],
            "currency": row["currency"], "is_latest": bool(row["is_latest"])}


@_safe
def get_income(conn: sqlite3.Connection, account: str | None = None) -> dict:
    """Each income stream, plus annual and monthly totals (per currency and in the base currency)."""
    rows = conn.execute("SELECT name, account, annual_amount, currency FROM income ORDER BY name").fetchall()
    if not rows:
        return {"error": f"Income is {NOT_TRACKED}."}
    if account:
        rows = [r for r in rows if (r["account"] or "").lower() == account.strip().lower()]
        if not rows:
            return {"error": f"No income streams for account {account!r}."}
    streams, per_ccy = [], {}
    for r in rows:
        streams.append({"name": r["name"], "account": r["account"], "currency": r["currency"],
                        "annual": _r(r["annual_amount"]), "monthly": _r(r["annual_amount"] / 12)})
        per_ccy[r["currency"]] = per_ccy.get(r["currency"], 0.0) + r["annual_amount"]
    out: dict[str, Any] = {
        "streams": streams,
        "totals_by_currency": {c: {"annual": _r(v), "monthly": _r(v / 12)} for c, v in per_ccy.items()},
    }
    base = _base(conn)
    fx_month = conn.execute("SELECT max(month) FROM fx_rates").fetchone()[0] or get_meta(conn, "latest_month")
    try:
        annual = sum(convert(conn, v, c, base, fx_month) for c, v in per_ccy.items())
        out["total_in_base"] = {"currency": base, "annual": _r(annual), "monthly": _r(annual / 12),
                                "fx_month": fx_month}
    except ToolError as e:
        out["total_in_base"] = {"error": str(e)}
    return out


# --------------------------------------------------------------------------- discovery & registry


def describe(conn: sqlite3.Connection) -> dict:
    """What was found at import: for the system prompt, so the model can map words to scopes."""
    accounts = [{"account": r[0], "group": r[1], "currency": r[2]} for r in conn.execute(
        "SELECT account, max(group_name), max(currency) FROM snapshots GROUP BY account ORDER BY account")]
    groups = sorted({a["group"] for a in accounts if a["group"]})
    instruments = [r[0] for r in conn.execute("SELECT DISTINCT instrument FROM prices ORDER BY instrument")]
    assets = [r[0] for r in conn.execute("SELECT DISTINCT asset FROM positions ORDER BY asset")]
    currencies = sorted({r[0] for r in conn.execute("SELECT from_ccy FROM fx_rates UNION SELECT to_ccy FROM fx_rates")}
                        | {_base(conn)})
    tracked = {t: bool(conn.execute(f"SELECT 1 FROM {t} LIMIT 1").fetchone())
               for t in ("positions", "prices", "fx_rates", "income")}
    return {"base_currency": _base(conn), "first_month": get_meta(conn, "first_month"),
            "latest_month": get_meta(conn, "latest_month"), "accounts": accounts, "groups": groups,
            "assets": assets, "instruments": instruments, "currencies": currencies, "tracked": tracked}


TOOLS: dict[str, Callable[..., dict]] = {
    "get_total": get_total,
    "compare_periods": compare_periods,
    "get_positions": get_positions,
    "get_price": get_price,
    "get_income": get_income,
}

_MONTH = {"type": "string", "description": "Month as YYYY-MM. Omit for the latest month. Also accepts "
          "'year_start' (for year to date) or '-N' (N months before the latest)."}
_SCOPE = {"type": "string", "description": "'all' (default), 'account:<name>' or 'group:<name>'."}
_CCY = {"type": "string", "description": "ISO currency code. Omit for the base currency."}

# JSON schemas in the shape Ollama's chat API expects for `tools`.
TOOL_SCHEMAS = [
    {"type": "function", "function": {
        "name": "get_total", "description": get_total.__doc__,
        "parameters": {"type": "object", "properties": {"month": _MONTH, "currency": _CCY, "scope": _SCOPE,
            "by": {"type": "string", "enum": ["group", "account"],
                   "description": "Split the total per group or per account, with % shares (allocation)."}}}}},
    {"type": "function", "function": {
        "name": "compare_periods", "description": compare_periods.__doc__,
        "parameters": {"type": "object", "required": ["from_month"], "properties": {
            "from_month": {"type": "string", "description": "Start month, YYYY-MM, or 'year_start' "
                           "for year to date, or '-N' for N months before the latest."},
            "to_month": _MONTH, "scope": _SCOPE, "currency": _CCY}}}},
    {"type": "function", "function": {
        "name": "get_positions", "description": get_positions.__doc__,
        "parameters": {"type": "object", "properties": {
            "month": _MONTH, "account": {"type": "string"}, "asset": {"type": "string"}}}}},
    {"type": "function", "function": {
        "name": "get_price", "description": get_price.__doc__,
        "parameters": {"type": "object", "required": ["instrument"], "properties": {
            "instrument": {"type": "string"}, "month": _MONTH}}}},
    {"type": "function", "function": {
        "name": "get_income", "description": get_income.__doc__,
        "parameters": {"type": "object", "properties": {"account": {"type": "string"}}}}},
]


def call_tool(conn: sqlite3.Connection, name: str, args: dict | None = None) -> dict:
    fn = TOOLS.get(name)
    if fn is None:
        return {"error": f"Unknown tool {name!r}. Tools: {', '.join(TOOLS)}."}
    try:
        return fn(conn, **(args or {}))
    except TypeError as e:
        return {"error": f"Bad arguments for {name}: {e}"}
