"""Read a workbook through a mapping into the canonical SQLite tables.

Rules (from the project plan):
- Read the values Excel last calculated. A mapped formula cell with no cached
  value means the file was not last saved by Excel: stop and say so.
- Validate after every run: months are continuous, no spreadsheet errors in
  mapped cells, check cells match. Stop with a clear message instead of
  importing bad data. Nothing is written unless everything passes.
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import sqlite3
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

from . import db as dbmod
from . import rates as ratesmod
from .mapping import is_column_letter
from .months import month_span, parse_month

EXCEL_ERRORS = {"#N/A", "#NAME?", "#REF!", "#VALUE!", "#DIV/0!", "#NUM!", "#NULL!",
                "#SPILL!", "#CALC!", "#GETTING_DATA", "#FIELD!", "#BLOCKED!", "#CONNECT!",
                "#BUSY!", "#UNKNOWN!", "#EXTERNAL!"}
# Text that means "no value this month" rather than bad data.
EMPTY_MARKERS = {"", "-", "–", "—", "n/a", "na"}
MAX_BLOCK_ROWS = 5000


class ImportFailed(Exception):
    def __init__(self, problems: list[str]):
        self.problems = problems
        super().__init__("Import stopped:\n  - " + "\n  - ".join(problems))


@dataclass
class ImportResult:
    counts: dict[str, int]
    months: tuple[str, str]
    checks: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


# --------------------------------------------------------------------------- workbook access


class Workbook:
    """Thin wrapper so .xlsx/.xlsm and .csv look the same to the importer."""

    def __init__(self, path: str | Path):
        self.path = Path(path)
        suffix = self.path.suffix.lower()
        self._formulas = None
        if suffix in (".xlsx", ".xlsm"):
            self.values = openpyxl.load_workbook(self.path, data_only=True, keep_links=False)
        elif suffix == ".csv":
            self.values = openpyxl.Workbook()
            ws = self.values.active
            ws.title = self.path.stem
            with open(self.path, newline="", encoding="utf-8-sig") as f:
                for row in csv.reader(f):
                    ws.append([_csv_value(v) for v in row])
        else:
            raise ImportFailed([f"Unsupported file type '{suffix}'. Use .xlsx, .xlsm or .csv "
                                "(download a Google Sheet as .xlsx)."])

    def sheet(self, name: str):
        if name not in self.values.sheetnames:
            raise ImportFailed([f"Sheet '{name}' not found. Sheets: {', '.join(self.values.sheetnames)}"])
        return self.values[name]

    def has_formula(self, sheet: str, coord: str) -> bool:
        if self.path.suffix.lower() == ".csv":
            return False
        if self._formulas is None:
            self._formulas = openpyxl.load_workbook(self.path, data_only=False, keep_links=False)
        v = self._formulas[sheet][coord].value
        return isinstance(v, str) and v.startswith("=")


def _csv_value(v: str) -> Any:
    s = v.strip()
    if not s:
        return None
    try:
        return float(s.replace(",", "")) if any(ch.isdigit() for ch in s) and not parse_month(s) else s
    except ValueError:
        return s


# --------------------------------------------------------------------------- block location


def _col_bounds(header: dict) -> tuple[int, int] | None:
    if "in" not in header:
        return None
    a, b = header["in"].split(":")
    return column_index_from_string(a), column_index_from_string(b)


def _find_header_row(ws, src: dict) -> int:
    header = src["header"]
    if "row" in header:
        return header["row"]
    text = str(header["find"]).strip().lower()
    bounds = _col_bounds(header) or (1, ws.max_column)
    seen = 0
    for row in ws.iter_rows(min_col=bounds[0], max_col=bounds[1]):
        if any(isinstance(c.value, str) and c.value.strip().lower() == text for c in row):
            seen += 1
            if seen == header["occurrence"]:
                return row[0].row
    raise ImportFailed([f"source '{src['name']}': header text {header['find']!r} "
                        f"(occurrence {header['occurrence']}) not found in sheet '{src['sheet']}'"])


def _resolve_column(ws, src: dict, header_row: int, ref: str) -> int:
    if is_column_letter(ref):
        return column_index_from_string(ref)
    bounds = _col_bounds(src["header"]) or (1, ws.max_column)
    want = ref.strip().lower()
    hits = [c for c in range(bounds[0], bounds[1] + 1)
            if isinstance(ws.cell(header_row, c).value, str)
            and ws.cell(header_row, c).value.strip().lower() == want]
    if len(hits) != 1:
        where = f"row {header_row}" + (f", columns {src['header']['in']}" if "in" in src["header"] else "")
        problem = "not found" if not hits else f"appears {len(hits)} times; use a column letter"
        raise ImportFailed([f"source '{src['name']}': header {ref!r} {problem} ({where})"])
    return hits[0]


# --------------------------------------------------------------------------- cell reading


class _Reader:
    def __init__(self, wb: Workbook, src: dict, problems: list[str], *,
                 warnings: list[str] | None = None, current_month: str | None = None):
        self.wb, self.src, self.problems = wb, src, problems
        self.warnings = warnings if warnings is not None else []
        self.current_month = current_month
        self.ws = wb.sheet(src["sheet"])
        self.skipped_errors = 0
        self.skipped_future = 0
        self.last_was_error = False   # set by number() when it skipped an error cell
        self.gaps: list[dict] = []    # snapshot values lost to skipped errors

    def coord(self, row: int, col: int) -> str:
        return f"{get_column_letter(col)}{row}"

    def where(self, row: int, col: int) -> str:
        return f"'{self.src['sheet']}'!{self.coord(row, col)}"

    def number(self, row: int, col: int) -> float | None:
        """Numeric cell value, None if empty. Records a problem for bad data."""
        self.last_was_error = False
        v = self.ws.cell(row, col).value
        if isinstance(v, bool):
            self.problems.append(f"{self.where(row, col)} holds TRUE/FALSE, expected a number")
            return None
        if isinstance(v, (int, float)):
            return float(v)
        if v is None:
            if self.wb.has_formula(self.src["sheet"], self.coord(row, col)):
                self.problems.append(
                    f"{self.where(row, col)} is a formula with no saved value. Open the file in "
                    "Excel and save it, then import again.")
            return None
        if isinstance(v, (dt.datetime, dt.date)):
            self.problems.append(f"{self.where(row, col)} holds a date, expected a number")
            return None
        s = str(v).strip()
        if s.upper() in EXCEL_ERRORS:
            if self.src.get("on_error") == "skip":
                self.skipped_errors += 1  # reported once per source, see _extract
                self.last_was_error = True
            else:
                self.problems.append(f"{self.where(row, col)} is a spreadsheet error ({s})")
            return None
        if s.lower() in EMPTY_MARKERS:
            return None
        try:
            return float(s.replace(",", "").replace(" ", ""))
        except ValueError:
            self.problems.append(f"{self.where(row, col)} holds text {s[:40]!r}, expected a number")
            return None

    def text(self, row: int, col: int) -> str | None:
        v = self.ws.cell(row, col).value
        if v is None:
            return None
        s = str(v).strip()
        if s.upper() in EXCEL_ERRORS:
            self.problems.append(f"{self.where(row, col)} is a spreadsheet error ({s})")
            return None
        return s or None

    def data_rows(self, header_row: int, month_col: int) -> Iterable[tuple[int, str]]:
        """Rows under the header until the month column is blank or not a month."""
        for r in range(header_row + 1, min(self.ws.max_row, header_row + MAX_BLOCK_ROWS) + 1):
            month = parse_month(self.ws.cell(r, month_col).value)
            if month is None:
                return
            if self.current_month and month > self.current_month:
                self.skipped_future += 1  # rows prefilled for months that haven't happened
                continue
            yield r, month


# --------------------------------------------------------------------------- per-layout extraction


def _extract_wide(r: _Reader, src: dict) -> list[dict]:
    header_row = _find_header_row(r.ws, src)
    month_col = _resolve_column(r.ws, src, header_row, str(src["month_column"]))
    target = src["target"]
    cols = []
    for ref, attrs in src["columns"].items():
        col = _resolve_column(r.ws, src, header_row, str(attrs.get("header", ref)))
        minus = [_resolve_column(r.ws, src, header_row, str(m)) for m in attrs.get("minus", ())]
        cols.append((col, {**attrs, "_minus": minus}))
    out = []
    for row, month in r.data_rows(header_row, month_col):
        for col, attrs in cols:
            # Optional per-column month window, to mirror trackers whose totals
            # only count a column from (or until) a given month.
            if (attrs.get("from_month") and month < attrs["from_month"]) or \
                    (attrs.get("to_month") and month > attrs["to_month"]) or \
                    (attrs.get("months") and month not in attrs["months"]):
                continue
            val = r.number(row, col)
            if val is not None and attrs["_minus"]:   # a Total less the columns already counted
                val -= sum(r.number(row, m) or 0.0 for m in attrs["_minus"])
            if val is None and r.last_was_error and target == "snapshots":
                r.gaps.append({"month": month, "account": attrs["account"],
                               "source": src["name"], "cell": r.where(row, col)})
            if val is None or (target == "positions" and val == 0):
                continue  # a zero position means "not held"
            rec = {"month": month, "source": src["name"], "cell": r.where(row, col)}
            if target == "snapshots":
                share = float(attrs.get("share", src["share"]))
                rec.update(account=attrs["account"], group_name=attrs.get("group"),
                           value=val * share, currency=attrs["currency"].upper(), share=share)
            elif target == "positions":
                share = float(attrs.get("share", src["share"]))
                rec.update(account=attrs["account"], asset=attrs["asset"], quantity=None,
                           value=val * share, currency=attrs["currency"].upper())
            elif target == "prices":
                rec.update(instrument=attrs["instrument"], price=val, currency=attrs["currency"].upper())
            elif target == "fx_rates":
                rec.update(from_ccy=attrs["from"].upper(), to_ccy=attrs["to"].upper(), rate=val)
            out.append(rec)
    if not out:
        msg = f"source '{src['name']}': no data rows found under header row {header_row}"
        (r.warnings if src.get("on_error") == "skip" else r.problems).append(msg)
    if src.get("sum") and target in ("snapshots", "positions"):
        out = _sum_same_key(out, _KEYS[target])
    return out


def _sum_same_key(rows: list[dict], key: tuple[str, ...]) -> list[dict]:
    """Add up columns that map to the same account (and asset) in one source."""
    merged: dict[tuple, dict] = {}
    for rec in rows:
        k = tuple(rec[c] for c in key)
        if k not in merged:
            merged[k] = dict(rec)
            continue
        m = merged[k]
        if m["currency"] != rec["currency"]:
            raise ImportFailed([f"{rec['cell']}: cannot add {rec['currency']} to {m['currency']} "
                                f"for {', '.join(map(str, k))}"])
        m["value"] = (m["value"] or 0) + (rec["value"] or 0)
        m["cell"] += "+" + rec["cell"].split("!")[-1]
    return list(merged.values())


def _field_getter(r: _Reader, src: dict, header_row: int):
    defaults = src.get("defaults", {})
    cols = {k: _resolve_column(r.ws, src, header_row, str(v)) for k, v in src["fields"].items()}

    def get(name: str, row: int, numeric: bool = False):
        if name in cols:
            return r.number(row, cols[name]) if numeric else r.text(row, cols[name])
        return defaults.get(name)
    return cols, get


def _extract_long(r: _Reader, src: dict) -> list[dict]:
    header_row = _find_header_row(r.ws, src)
    cols, get = _field_getter(r, src, header_row)
    target, share = src["target"], float(src["share"])
    out = []
    for row, month in r.data_rows(header_row, cols["month"]):
        rec = {"month": month, "source": src["name"], "cell": f"'{src['sheet']}'!row {row}"}
        if target == "snapshots":
            v = get("value", row, True)
            if v is None:
                continue
            rec.update(account=get("account", row), group_name=get("group", row),
                       value=v * share, currency=str(get("currency", row)).upper(), share=share)
        elif target == "positions":
            v, q = get("value", row, True), get("quantity", row, True)
            if v is None and q is None:
                continue
            rec.update(account=get("account", row), asset=get("asset", row),
                       quantity=None if q is None else q * share,
                       value=None if v is None else v * share,
                       currency=str(get("currency", row)).upper())
        elif target == "prices":
            p = get("price", row, True)
            if p is None:
                continue
            rec.update(instrument=get("instrument", row), price=p, currency=str(get("currency", row)).upper())
        elif target == "fx_rates":
            rate = get("rate", row, True)
            if rate is None:
                continue
            rec.update(from_ccy=str(get("from", row)).upper(), to_ccy=str(get("to", row)).upper(), rate=rate)
        out.append(rec)
    if not out:
        msg = f"source '{src['name']}': no data rows found under header row {header_row}"
        (r.warnings if src.get("on_error") == "skip" else r.problems).append(msg)
    return out


def _extract_list(r: _Reader, src: dict) -> list[dict]:
    header_row = _find_header_row(r.ws, src)
    cols, get = _field_getter(r, src, header_row)
    stop_at = str(src.get("stop_at", "total")).strip().lower()
    out = []
    for row in range(header_row + 1, min(r.ws.max_row, header_row + MAX_BLOCK_ROWS) + 1):
        name = get("name", row)
        if not name or name.lower().startswith(stop_at):
            break
        amount = get("annual_amount", row, True)
        if amount is None:
            continue
        out.append({"name": name, "account": get("account", row),
                    "annual_amount": amount * float(src["share"]),
                    "currency": str(get("currency", row)).upper(),
                    "source": src["name"], "cell": r.where(row, cols["annual_amount"])})
    return out


_EXTRACT = {"wide": _extract_wide, "long": _extract_long, "list": _extract_list}

_KEYS = {
    "snapshots": ("month", "account"),
    "positions": ("month", "account", "asset"),
    "prices": ("month", "instrument"),
    "fx_rates": ("month", "from_ccy", "to_ccy"),
}


# --------------------------------------------------------------------------- validation


def _validate(rows: dict[str, list[dict]], problems: list[str], warnings: list[str]) -> None:
    for table, key in _KEYS.items():
        seen: dict[tuple, str] = {}
        for rec in rows[table]:
            k = tuple(rec[c] for c in key)
            if any(v in (None, "", "NONE") for v in k):
                problems.append(f"{rec['cell']}: missing {', '.join(key)}")
            elif k in seen:
                problems.append(f"{table}: {k} appears twice ({seen[k]} and {rec['cell']}). "
                                "Is a 'Total' column mapped as well as its parts?")
            else:
                seen[k] = rec["cell"]

    months = sorted({r["month"] for r in rows["snapshots"]})
    if not months:
        problems.append("No snapshot values were found, so there is nothing to answer from.")
        return
    gaps = sorted(set(month_span(months[0], months[-1])) - set(months))
    if gaps:
        problems.append(f"Months are not continuous: no snapshot values for {', '.join(gaps)}")

    # Per-account gaps are allowed (accounts open and close) but worth flagging.
    by_acct: dict[str, set[str]] = {}
    for r in rows["snapshots"]:
        by_acct.setdefault(r["account"], set()).add(r["month"])
    for acct, ms in sorted(by_acct.items()):
        s = sorted(ms)
        missing = sorted(set(month_span(s[0], s[-1])) - ms)
        if missing:
            warnings.append(f"Account '{acct}' has no value for {', '.join(missing)}")


def _add_extra_rates(wb: Workbook, mapping: dict, rows: dict[str, list[dict]], current: str | None,
                     problems: list[str], warnings: list[str]) -> None:
    """Fill months the mapped rate sources don't cover, from a rates sheet and/or rates file.

    Order: mapped sources first, then a rates sheet in the workbook, then the rates file.
    Each only adds month/currency pairs that are still missing.
    """
    setting = mapping.get("rates", "auto")
    if setting == "off":
        return
    explicit = setting if isinstance(setting, dict) else {}
    tables: list[tuple[Any, str, bool]] = []   # (worksheet, label, required)

    mapped = {s["sheet"] for s in mapping["sources"] if s["target"] == "fx_rates"}
    if "sheet" in explicit:
        tables.append((wb.sheet(explicit["sheet"]) if explicit["sheet"] in wb.values.sheetnames else None,
                       f"sheet '{explicit['sheet']}'", True))
    elif setting == "auto":
        for name in wb.values.sheetnames:
            if name.strip().lower() in ratesmod.SHEET_NAMES and name not in mapped:
                tables.append((wb.values[name], f"sheet '{name}'", False))
                break

    base_dir = Path(mapping.get("dir", "."))
    if "file" in explicit:
        path = (base_dir / Path(explicit["file"]).expanduser()).resolve()
        if not path.exists():
            problems.append(f"Rates file {path} not found.")
            return
        tables.append((Workbook(path).values.active, f"file '{path.name}'", True))
    elif setting == "auto" and (base_dir / "rates.csv").exists():
        tables.append((Workbook(base_dir / "rates.csv").values.active, "file 'rates.csv'", True))

    for ws, label, required in tables:
        if ws is None:
            problems.append(f"Rates {label} not found in the workbook.")
            continue
        table = ratesmod.find_table(ws)
        if table is None:
            if required:
                problems.append(f"Rates {label}: no table found. Use columns month, from, to, rate, "
                                "or a month column followed by pair columns like USD/EUR.")
            continue
        read = ratesmod.read_table(ws, table, label, current)
        added = ratesmod.fill_missing(rows["fx_rates"], read.rows)
        rows["fx_rates"].extend(added)
        note = f"rates {label}: added {len(added)} of {len(read.rows)} rates"
        if read.skipped:
            note += f", skipped {read.skipped} unreadable cells"
        warnings.append(note + " (rates already in the workbook take priority)")


def _mark_latest_prices(rows: list[dict]) -> None:
    latest: dict[str, str] = {}
    for r in rows:
        latest[r["instrument"]] = max(latest.get(r["instrument"], ""), r["month"])
    for r in rows:
        r["is_latest"] = int(r["month"] == latest[r["instrument"]])


def _write(conn: sqlite3.Connection, rows: dict[str, list[dict]], meta: dict[str, str]) -> None:
    # No commit here: the caller holds a savepoint and decides.
    for table in dbmod.TABLES:
        conn.execute(f"DELETE FROM {table}")
        if rows[table]:
            cols = list(rows[table][0].keys())
            conn.executemany(
                f"INSERT INTO {table} ({', '.join(cols)}) VALUES ({', '.join('?' * len(cols))})",
                [tuple(r[c] for c in cols) for r in rows[table]])
    conn.execute("DELETE FROM meta")
    conn.executemany("INSERT INTO meta (key, value) VALUES (?, ?)", meta.items())


def _run_checks(conn: sqlite3.Connection, wb: Workbook, mapping: dict) -> tuple[list[str], list[str]]:
    from .tools import get_total  # local import: tools depend on db only

    ok, bad = [], []
    for chk in mapping["checks"]:
        ws = wb.sheet(chk["sheet"])
        expected = ws[chk["cell"]].value
        where = f"'{chk['sheet']}'!{chk['cell']}"
        if not isinstance(expected, (int, float)) or isinstance(expected, bool):
            bad.append(f"Check cell {where} does not hold a number (found {expected!r})")
            continue
        month = None if chk["month"] == "latest" else parse_month(chk["month"])
        res = get_total(conn, month=month, currency=chk.get("currency"), scope=chk["scope"])
        if "error" in res:
            bad.append(f"Check {where}: {res['error']}")
        elif abs(res["total"] - expected) > float(chk["tolerance"]):
            bad.append(f"Check {where} says {expected:,.2f} but the imported total for "
                       f"{res['month']} is {res['total']:,.2f} {res['currency']}")
        else:
            ok.append(f"{where} matches {res['total']:,.2f} {res['currency']} for {res['month']}")
    return ok, bad


# --------------------------------------------------------------------------- entry point


def import_workbook(workbook: str | Path, mapping: dict, conn: sqlite3.Connection, *,
                    today: dt.date | None = None) -> ImportResult:
    wb = Workbook(workbook)
    problems: list[str] = []
    warnings: list[str] = []
    rows: dict[str, list[dict]] = {t: [] for t in dbmod.TABLES}
    current = parse_month(today or dt.date.today())
    for src in mapping["sources"]:
        try:
            reader = _Reader(wb, src, problems, warnings=warnings, current_month=current)
            rows[src["target"]].extend(_EXTRACT[src["layout"]](reader, src))
        except ImportFailed as e:
            problems.extend(e.problems)
            continue
        seen = {(g["month"], g["account"], g["cell"]) for g in rows["gaps"]}
        rows["gaps"].extend(g for g in reader.gaps if (g["month"], g["account"], g["cell"]) not in seen)
        if reader.skipped_errors:
            warnings.append(f"source '{src['name']}': skipped {reader.skipped_errors} cells with "
                            "spreadsheet errors (on_error: skip)")
        if reader.skipped_future:
            warnings.append(f"source '{src['name']}': ignored {reader.skipped_future} rows dated "
                            f"after {current}")
    if not problems:
        _add_extra_rates(wb, mapping, rows, current, problems, warnings)
    if not problems:
        _validate(rows, problems, warnings)
    if problems:
        raise ImportFailed(problems)

    _mark_latest_prices(rows["prices"])
    months = sorted({r["month"] for r in rows["snapshots"]})
    meta = {
        "base_currency": mapping["base_currency"],
        "workbook": str(Path(workbook).name),
        "workbook_path": str(Path(workbook).expanduser().resolve()),
        "mapping_dir": str(mapping.get("dir", "")),
        "imported_at": dt.datetime.now().isoformat(timespec="seconds"),
        "first_month": months[0],
        "latest_month": months[-1],
    }
    notes = {f"{a['account']}|{a['asset']}": str(a["note"]) for src in mapping["sources"]
             if src["target"] == "positions" and src.get("layout", "wide") == "wide"
             for a in src["columns"].values() if a.get("note") and a.get("account") and a.get("asset")}
    if notes:
        meta["position_notes"] = json.dumps(notes, ensure_ascii=False)

    # Write inside a savepoint so failed checks leave the previous import untouched.
    conn.execute("SAVEPOINT umbra_import")
    try:
        _write(conn, rows, meta)
        ok, bad = _run_checks(conn, wb, mapping)
        if bad:
            raise ImportFailed(bad)
    except BaseException:
        conn.execute("ROLLBACK TO umbra_import")
        conn.execute("RELEASE umbra_import")
        raise
    conn.execute("RELEASE umbra_import")
    conn.commit()
    return ImportResult(counts={t: len(rows[t]) for t in dbmod.TABLES},
                        months=(months[0], months[-1]), checks=ok, warnings=warnings)
