"""Load and validate mapping.yaml: where each piece of a tracker lives.

A mapping lists *sources*. Each source is one block of cells in one sheet that
feeds one canonical table. See samples/sample_mapping.yaml for a full example.

    base_currency: EUR
    checks:
      - {sheet: Overview, cell: D8, month: latest}
    sources:
      - name: Local cash 2024
        sheet: Local
        target: snapshots
        header: {row: 6}                 # or {find: "Date", in: "A:H", occurrence: 2}
        month_column: A                  # column letter, or header text inside the block
        defaults: {group: Cash, currency: USD}
        columns:
          B: {account: Harbor Savings}
          D: {account: Harbor Flex}
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

import yaml

from .months import parse_month

TARGETS = ("snapshots", "positions", "prices", "fx_rates", "income")
LAYOUTS = ("wide", "long", "list")

# Attributes each wide column needs (after merging defaults).
_WIDE_REQUIRED = {
    "snapshots": ("account", "currency"),
    "positions": ("account", "asset", "currency"),
    "prices": ("instrument", "currency"),
    "fx_rates": ("from", "to"),
}
# Fields a long/list source needs (as a column, or a constant in defaults).
_LONG_REQUIRED = {
    "snapshots": ("month", "account", "value", "currency"),
    "positions": ("month", "account", "asset", "currency"),
    "prices": ("month", "instrument", "price", "currency"),
    "fx_rates": ("month", "from", "to", "rate"),
    "income": ("name", "annual_amount", "currency"),
}

_COL_RANGE = re.compile(r"^([A-Z]{1,3}):([A-Z]{1,3})$")
_COL_LETTER = re.compile(r"^[A-Z]{1,3}$")


class MappingError(ValueError):
    pass


def is_column_letter(ref: str) -> bool:
    return bool(_COL_LETTER.match(ref))


def _err(where: str, msg: str) -> MappingError:
    return MappingError(f"{where}: {msg}")


def _validate_source(i: int, src: Any) -> dict:
    where = f"sources[{i}]"
    if not isinstance(src, dict):
        raise _err(where, "must be a mapping")
    s = dict(src)
    s.setdefault("name", f"{s.get('sheet', '?')} #{i + 1}")
    where = f"source '{s['name']}'"

    if not isinstance(s.get("sheet"), str):
        raise _err(where, "'sheet' is required")
    target = s.get("target")
    if target not in TARGETS:
        raise _err(where, f"'target' must be one of {', '.join(TARGETS)}")
    layout = s.setdefault("layout", "list" if target == "income" else "wide")
    if layout not in LAYOUTS:
        raise _err(where, f"'layout' must be one of {', '.join(LAYOUTS)}")
    if target == "income" and layout != "list":
        raise _err(where, "income sources use layout: list")
    if layout == "list" and target != "income":
        raise _err(where, "layout: list is only for income")

    header = s.get("header")
    if not isinstance(header, dict) or not ({"row", "find"} & header.keys()):
        raise _err(where, "'header' needs either {row: N} or {find: \"text\"}")
    if "row" in header and not (isinstance(header["row"], int) and header["row"] >= 1):
        raise _err(where, "header.row must be a positive row number")
    if "in" in header:
        if not isinstance(header["in"], str) or not _COL_RANGE.match(header["in"].upper()):
            raise _err(where, "header.in must be a column range like 'A:H'")
        header["in"] = header["in"].upper()
    header.setdefault("occurrence", 1)

    defaults = s.setdefault("defaults", {})
    if not isinstance(defaults, dict):
        raise _err(where, "'defaults' must be a mapping")
    if s.setdefault("on_error", "stop") not in ("stop", "skip"):
        raise _err(where, "'on_error' must be 'stop' (default) or 'skip'")
    share = s.setdefault("share", 1.0)
    if not isinstance(share, (int, float)) or not 0 < share <= 1:
        raise _err(where, "'share' must be a number in (0, 1]")

    if layout == "wide":
        if "month_column" not in s:
            raise _err(where, "wide sources need 'month_column'")
        cols = s.get("columns")
        if not isinstance(cols, dict) or not cols:
            raise _err(where, "wide sources need 'columns'")
        merged = {}
        for ref, attrs in cols.items():
            attrs = {**defaults, **(attrs or {})}
            if attrs.get("exclude"):
                continue
            missing = [k for k in _WIDE_REQUIRED[target] if not attrs.get(k)]
            if missing:
                raise _err(where, f"column {ref!r} is missing {', '.join(missing)}")
            if "months" in attrs:
                ms = [parse_month(x) for x in (attrs["months"] or [])]
                if not ms or None in ms:
                    raise _err(where, f"column {ref!r}: 'months' must be a list of months like 2025-03")
                attrs["months"] = set(ms)
            if "minus" in attrs and (not isinstance(attrs["minus"], list) or not attrs["minus"]):
                raise _err(where, f"column {ref!r}: 'minus' must be a list of columns, e.g. [B, D]")
            for bound in ("from_month", "to_month"):
                if bound in attrs:
                    m = parse_month(attrs[bound])
                    if m is None:
                        raise _err(where, f"column {ref!r}: '{bound}' must be a month like 2025-03")
                    attrs[bound] = m
            merged[str(ref)] = attrs
        s["columns"] = merged
    else:
        fields = s.get("fields")
        if not isinstance(fields, dict) or not fields:
            raise _err(where, f"{layout} sources need 'fields'")
        missing = [k for k in _LONG_REQUIRED[target] if k not in fields and k not in defaults]
        if target == "positions" and "value" not in fields and "quantity" not in fields:
            missing.append("value or quantity")
        if missing:
            raise _err(where, f"missing fields: {', '.join(missing)}")
    return s


def _validate_check(i: int, chk: Any) -> dict:
    where = f"checks[{i}]"
    if not isinstance(chk, dict) or not isinstance(chk.get("sheet"), str) or not isinstance(chk.get("cell"), str):
        raise _err(where, "needs 'sheet' and 'cell'")
    c = dict(chk)
    c.setdefault("month", "latest")
    c.setdefault("scope", "all")
    c.setdefault("tolerance", 1.0)
    return c


def validate(raw: Any) -> dict:
    if not isinstance(raw, dict):
        raise MappingError("mapping must be a YAML mapping")
    base = raw.get("base_currency")
    if not isinstance(base, str) or not base.strip():
        raise MappingError("'base_currency' is required, e.g. EUR")
    sources = raw.get("sources")
    if not isinstance(sources, list) or not sources:
        raise MappingError("'sources' must be a non-empty list")
    default_on_error = raw.get("on_error", "stop")  # default for every source
    checks = raw.get("checks", [])
    if "check" in raw:
        checks = [raw["check"], *checks]
    rates = raw.get("rates", "auto")
    if rates is False or rates is None:
        rates = "off"
    if rates not in ("auto", "off") and not (
            isinstance(rates, dict) and rates and set(rates) <= {"file", "sheet"}
            and all(isinstance(v, str) and v.strip() for v in rates.values())):
        raise MappingError("'rates' must be auto (default), off, or {file: rates.csv} and/or {sheet: Rates}")
    m = {
        "base_currency": base.strip().upper(),
        "rates": rates,
        "sources": [_validate_source(i, {"on_error": default_on_error, **s} if isinstance(s, dict) else s)
                    for i, s in enumerate(sources)],
        "checks": [_validate_check(i, c) for i, c in enumerate(checks)],
    }
    if not any(s["target"] == "snapshots" for s in m["sources"]):
        raise MappingError("at least one source must target 'snapshots'")
    return m


def load(path: str | Path) -> dict:
    with open(path, encoding="utf-8") as f:
        m = validate(yaml.safe_load(f))
    m["dir"] = str(Path(path).expanduser().resolve().parent)  # rates.csv is looked up here
    return m
