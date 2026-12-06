"""Draft a mapping.yaml from a workbook: `umbra init`.

1. scan.py finds the monthly blocks and traces the workbook's own total down to
   the cells that feed it. Only feeding cells become accounts, so totals and
   sub-totals are never counted twice, and the months a column is counted in
   come straight from the formulas.
2. Each feeding column gets a name, group and currency. With classify="none"
   this uses headers, titles and number formats; with classify="llm" the local
   model relabels them (it never decides which cells count).
3. The draft is imported into a throw-away database and compared with the
   workbook's total, month by month.
"""

from __future__ import annotations

import datetime as dt
import json
import re
import sqlite3
from dataclasses import dataclass, field
from pathlib import Path

import yaml
from openpyxl.utils import column_index_from_string

from . import db as dbmod
from .importer import ImportFailed, import_workbook
from .mapping import validate
from .months import parse_month
from .scan import TOTAL, Block, Column, category, mark_feeds, scan, total_cells, trace, _PAIR

CURRENCIES = {"EUR", "USD", "IDR", "GBP", "JPY", "CHF", "SGD", "AUD", "CAD", "NZD", "HKD", "CNY", "INR",
              "SEK", "NOK", "DKK", "PLN", "CZK", "HUF", "MYR", "THB", "PHP", "VND", "KRW", "TWD", "BRL",
              "MXN", "ZAR", "TRY", "AED", "SAR", "ILS"}
GENERIC = re.compile(r"^(values?|amount|balance|kontostand|saldo|nilai|wert|betrag|total|summe|jumlah|gesamt)\b",
                     re.I)
SHARE = re.compile(r"(\d{1,3})\s*%", re.I)
SHARED_WORD = re.compile(r"shar|geteilt|gemeinsam|bersama|joint", re.I)
PRICE_SHEET = re.compile(r"price|kurs|harga|quote", re.I)


@dataclass
class Slot:
    """One feeding column of one block: becomes one account (or part of one)."""
    id: str
    block: Block
    col: Column
    months: list[str]                  # months this column is counted in
    account: str = ""
    group: str = ""
    currency: str = ""
    part: bool = False                 # one of several holdings summed into one account
    category: str = ""                 # kind of holding read from the sheet; the group, kept as is
    split: bool = False                # one of several kinds in a broker block: named "<broker> <kind>"



@dataclass
class Draft:
    workbook: str
    base: str
    slots: list[Slot]
    blocks: list[Block]
    total: tuple[str, str] | None                  # (sheet, column) the total was traced from
    total_options: list[TotalOption] = field(default_factory=list)
    total_cells: list[tuple[str, str, str, float]] = field(default_factory=list)  # sheet, coord, month, value
    check: dict | None = None
    check_candidates: list[tuple[str, str, float]] = field(default_factory=list)  # for value-only workbooks
    notes: list[str] = field(default_factory=list)
    classify: str = "none"
    long_blocks: list[Block] = field(default_factory=list)   # rows of month, account, value

    def mapping(self) -> dict:
        return assemble(self)


# --------------------------------------------------------------------------- finding the total

def _cross_sheet(formula: str | None) -> bool:
    return bool(formula and "!" in formula)


@dataclass
class TotalOption:
    sheet: str
    column: str
    inputs: int          # input columns its latest cell adds up
    value: float | None  # latest value
    month: str | None
    header: str

    def __str__(self) -> str:
        v = f"{self.value:,.2f}" if self.value is not None else "?"
        return f"'{self.sheet}'!{self.column} \"{self.header}\": {v} in {self.month} ({self.inputs} inputs)"


def total_options(blocks: list[Block], wb, fwb, current: str | None = None) -> list[TotalOption]:
    """Columns that look like a grand total, the one adding up the most input columns first."""
    out = []
    for b in blocks:
        for col in b.columns:
            if col.role not in ("value", "total") or not (col.role == "total" or _cross_sheet(col.formula)):
                continue
            rows = [r for r in range(b.first_row, b.last_row + 1)
                    if not current or (b.month_at(r) or "") <= current]
            if not rows:
                continue
            tr = trace(fwb, [(b.sheet, f"{col.letter}{rows[-1]}")])
            reached = {(lb.id, c.letter) for lb in blocks for c in lb.columns for r in
                       range(lb.first_row, lb.last_row + 1) if (lb.sheet, f"{c.letter}{r}") in tr.leaves}
            # The same inputs again (e.g. the total in another currency) is not a new option.
            if len(reached) < 2 or any(seen == reached for seen, _ in out):
                continue
            v = wb[b.sheet][f"{col.letter}{rows[-1]}"].value
            v = float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None
            out.append((reached, TotalOption(b.sheet, col.letter, len(reached), v, b.month_at(rows[-1]),
                                             col.header or col.label)))
    # Keep the latest-year block of each column only, best first.
    best: dict = {}
    for _, o in out:
        k = (o.sheet, o.column)
        if k not in best or (o.month or "") > (best[k].month or ""):
            best[k] = o
    return sorted(best.values(), key=lambda o: (-o.inputs, o.sheet, o.column))


# --------------------------------------------------------------------------- naming

def _codes(*texts: str) -> str | None:
    for t in texts:
        for w in re.findall(r"\b[A-Z]{3}\b", t or ""):
            if w in CURRENCIES:
                return w
    return None


def _clean(name: str) -> str:
    name = re.sub(r"\((?:[^)]*%[^)]*|[A-Z]{3}|new|neu|baru)\)", "", name, flags=re.I)
    return re.sub(r"\s+", " ", name).strip(" -–:")


def _short(label: str) -> bool:
    return bool(label) and len(label) <= 40 and not label.startswith("*") and not _PAIR.match(label)


def _inherit_titles(blocks: list[Block]) -> None:
    """Stacked yearly blocks often only title the first one: reuse the title above."""
    for b in blocks:
        if b.title and not re.fullmatch(r"[\d.,\s:-]+", b.title):
            continue
        above = [o for o in blocks if o.sheet == b.sheet and o.month_col == b.month_col
                 and o.first_row < b.first_row and o.title and not re.fullmatch(r"[\d.,\s:-]+", o.title)]
        b.title = above[-1].title if above else ""


def name_slot(s: Slot, base: str, sheet_ccy: str | None = None) -> None:
    b, c = s.block, s.col
    title = b.title or b.sheet
    head = c.header.strip()
    if head.upper() in CURRENCIES:                     # one column per currency (e.g. a Wise account)
        s.account, s.currency = f"{_clean(title)} {head.upper()}", head.upper()
    elif not head or GENERIC.match(head):
        s.account = _clean(c.label) if _short(c.label) else _clean(title)
    elif b.title:                                      # a holding inside a titled broker or wallet
        s.account, s.part = _clean(title), True
    else:                                              # untitled block: the headers are the accounts
        s.account = _clean(head)
    s.account = s.account or f"{b.sheet} {c.letter}"
    s.currency = s.currency or c.currency_hint or _codes(head, c.label, b.title) or sheet_ccy or base
    s.group = b.sheet


def _near_category(wb, cells: list) -> str:
    """The kind of holding written next to cells outside every block (an "Aktien" list beside a broker)."""
    for sheet, coord in cells:
        ws = wb[sheet]
        m = re.fullmatch(r"([A-Z]+)(\d+)", coord)
        c, r = column_index_from_string(m.group(1)), int(m.group(2))
        for rr in range(r, max(r - 4, 0), -1):
            for cc in range(c, max(c - 4, 0), -1):
                v = ws.cell(rr, cc).value
                if isinstance(v, str) and (k := category(v.strip())) and k != "Cash":
                    return k
    return ""


def _split_by_category(slots: list[Slot], wb) -> None:
    """A broker block that holds ETFs, cash, a bond and crypto side by side becomes one account per
    kind ("Trade Republic ETFs", "Trade Republic Cash"), each in its own group. A Total that also adds
    a list kept elsewhere ("Aktien") becomes the account for that list."""
    by_block: dict = {}
    for s in slots:
        by_block.setdefault(s.block.id, []).append(s)
    for parts in by_block.values():
        b = parts[0].block
        title = _clean(b.title) if b.title else ""
        for s in parts:
            if s.col.minus:
                s.col.category = _near_category(wb, s.col.outside) or "Other"
        kinds = {s.col.category for s in parts} - {"", "Cash"}
        if len(kinds) <= 1:
            # One kind of holding (a crypto wallet, a stock broker), maybe with its cash beside it.
            k = next(iter(kinds), "")
            for s in parts:
                if s.col.category == "Cash" and title and len(parts) > 1:
                    s.account, s.category, s.group, s.split, s.part = f"{title} Cash", "Cash", "Cash", True, False
                elif k or s.col.category:
                    s.category = s.group = k or s.col.category
            cash = [s for s in parts if s.split]
            rest = [s for s in parts if not s.split]
            if cash and len(rest) == 1:
                rest[0].part = False
            continue
        if not title:
            continue
        counts: dict = {}
        for s in parts:
            counts[s.col.category] = counts.get(s.col.category, 0) + 1
        for s in parts:
            k = s.col.category
            if k:
                s.account, s.category, s.group, s.split = f"{title} {k}", k, k, True
            s.part = counts[k] > 1


def _share(b: Block) -> float:
    m = SHARE.search(b.title or "")
    if m and SHARED_WORD.search(b.title) and 0 < int(m.group(1)) <= 100:
        return int(m.group(1)) / 100
    return 1.0


# --------------------------------------------------------------------------- building the draft

def build(workbook: str | Path, *, base: str | None = None, total: str | None = None,
          today=None, scanned=None) -> Draft:
    """Deterministic draft (classify='none'). Pass `scanned` (from scan()) to skip re-reading."""
    path = str(Path(workbook).expanduser())
    blocks, wb, fwb = scanned or scan(path)
    _inherit_titles(blocks)
    current = parse_month(today or dt.date.today())
    notes = []

    tot = None
    if total:
        if "!" not in total:
            raise ValueError("--total looks like 'Sheet name!B' (a sheet and a column letter)")
        sheet, column = total.rsplit("!", 1)
        tot = (sheet.strip("'"), re.sub(r"\d+$", "", column.strip().upper()))
        if tot[0] not in wb.sheetnames:
            raise ValueError(f"--total: no sheet named {tot[0]!r}. Sheets: {', '.join(wb.sheetnames)}")
    options = total_options(blocks, wb, fwb, current) if fwb is not None else []
    if not tot and options:
        tot = (options[0].sheet, options[0].column)

    tcells = []
    if tot:
        ws = wb[tot[0]]
        raw = total_cells(ws, tot[1], blocks)
        tr = trace(fwb, [(s, c) for s, c, _ in raw])
        lost = mark_feeds(blocks, tr, wb)
        if lost:
            notes.append(f"{len(lost)} input cells are outside every monthly block and are not imported: "
                         + ", ".join(lost[:5]) + (" …" if len(lost) > 5 else ""))
        if tr.opaque:
            notes.append(f"{len(tr.opaque)} formulas use functions umbra can't follow; those cells are read "
                         "as values: " + ", ".join(tr.opaque[:3]) + (" …" if len(tr.opaque) > 3 else ""))
        for s, c, m in raw:
            v = ws[c].value
            if isinstance(v, (int, float)) and not isinstance(v, bool) and m and m <= current:
                tcells.append((s, c, m, float(v)))
        notes.insert(0, f"Traced the total in '{tot[0]}' column {tot[1]} ({len(raw)} months).")
    else:
        # No formulas to follow: every plain value column counts, totals and helpers don't.
        for b in blocks:
            if b.layout != "wide" or PRICE_SHEET.search(b.sheet):
                continue
            for c in b.columns:
                if c.role == "value" and c.numbers:
                    c.feeds = set(b.months)
        notes.append("No total formula to trace: every value column counts (columns named Total, "
                     "+/- or % are left out). Check the accounts below.")

    if not base:
        if tcells:
            fmt = wb[tcells[-1][0]][tcells[-1][1]].number_format
            from .scan import _currency
            base = _currency(fmt)
        if not base:
            base = _guess_base(wb, blocks)
    base = base.upper()

    slots = []
    for b in blocks:
        if b.layout != "wide":
            continue
        for c in b.columns:
            if not c.feeds:
                continue
            months = sorted(m for m in c.feeds if m)
            s = Slot(f"{b.id}{c.letter}", b, c, months)
            name_slot(s, base, _sheet_currency(wb[b.sheet]))
            slots.append(s)

    _split_by_category(slots, wb)

    # Holdings of one broker in different currencies can't be added up: name them apart.
    by_block: dict = {}
    for s in slots:
        if s.part:
            by_block.setdefault(s.block.id, []).append(s)
    for parts in by_block.values():
        if len({p.currency for p in parts}) > 1:
            for p in parts:
                p.account, p.part = f"{p.account} {p.col.header}".strip(), False

    d = Draft(path, base, slots, blocks, tot, options, tcells, notes=notes)
    d.long_blocks = [b for b in blocks if b.layout == "long" and not PRICE_SHEET.search(b.sheet) and (
        not tot or any(c.feeds for c in b.columns if c.letter == b.long_fields["value"]))]
    if not total and len(options) > 1:
        d.notes.append("Other totals in the workbook: " + "; ".join(str(o) for o in options[1:3])
                       + ". Use --total 'Sheet!B' to pick one.")
    if tcells:
        s, c, m, v = tcells[-1]
        d.check = {"sheet": s, "cell": c, "month": m, "tolerance": max(1.0, round(abs(v) * 1e-4, 2))}
    else:
        d.check_candidates = _total_labels(wb, blocks)
    return d


def _sheet_currency(ws) -> str | None:
    """A currency named in a sheet's heading, e.g. 'Local accounts (USD)'."""
    for row in ws.iter_rows(max_row=3, max_col=6):
        for cell in row:
            if isinstance(cell.value, str) and (code := _codes(cell.value)):
                return code
    return None


def _total_labels(wb, blocks) -> list[tuple[str, str, float]]:
    """Cells next to a 'Total' label, outside the monthly blocks: candidates for a check."""
    inside = {(b.sheet, r, c) for b in blocks for r in range(b.header_row, b.last_row + 1)
              for c in range(1, 200)}
    out = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_row=min(ws.max_row, 60), max_col=min(ws.max_column, 30)):
            for cell in row:
                if (ws.title, cell.row, cell.column) in inside or not isinstance(cell.value, str) \
                        or not TOTAL.search(cell.value):
                    continue
                for nb in (ws.cell(cell.row, cell.column + 1), ws.cell(cell.row + 1, cell.column)):
                    if isinstance(nb.value, (int, float)) and not isinstance(nb.value, bool):
                        out.append((ws.title, nb.coordinate, float(nb.value)))
                        break
    return out


def _guess_base(wb, blocks) -> str:
    # A "Total (EUR)" label anywhere, else the most common currency format, else EUR.
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_row=min(ws.max_row, 40), max_col=min(ws.max_column, 30)):
            for cell in row:
                if isinstance(cell.value, str) and TOTAL.search(cell.value):
                    code = _codes(cell.value)
                    if code:
                        return code
    hints = [c.currency_hint for b in blocks for c in b.columns if c.feeds and c.currency_hint]
    return max(set(hints), key=hints.count) if hints else "EUR"


def _window(months: list[str], block_months: list[str]) -> dict:
    allm = sorted(set(m for m in block_months if m))
    if months == allm:
        return {}
    i = allm.index(months[0])
    if allm[i:i + len(months)] == months:
        out = {}
        if months[0] != allm[0]:
            out["from_month"] = months[0]
        if months[-1] != allm[-1]:
            out["to_month"] = months[-1]
        return out
    return {"months": months}


def _source_name(b: Block, what: str = "") -> str:
    title = b.title if b.title and not _PAIR.match(b.title) and len(b.title) <= 40 else ""
    years = sorted({m[:4] for m in b.months if m})
    span = years[0] if len(years) == 1 else f"{years[0]}-{years[-1]}"
    what = "" if what.lower() in b.sheet.lower() else what
    return " ".join(x for x in (b.sheet + ":" if title else b.sheet, title, what, span) if x)


def _positions(b: Block, slots: list[Slot]) -> dict | None:
    """Each holding of a broker or wallet block (a stock, an ETF line, a coin) as a position, with the
    labels written above it (the ETFs inside, the bond's name) as its note."""
    cols = {}
    for s in slots:
        c = s.col
        head = c.header.strip()
        if c.minus or not (s.part or s.split) or not head or GENERIC.match(head) or TOTAL.search(head) \
                or s.category == "Cash" or category(head) == "Cash" or head.upper() in CURRENCIES:
            continue
        attrs = {"account": s.account, "asset": head[:40], "currency": s.currency}
        notes = [n for n in c.notes if n.lower() != head.lower() and not category(n) == category(head) != ""
                 and n.strip().lower() not in {k.lower() for k in ("Aktien", "Crypto", "Krypto")}]
        if notes:
            attrs["note"] = "; ".join(notes)[:200]
        if s.col.share < 1:
            attrs["share"] = s.col.share
        attrs.update(_window(s.months, b.months))
        cols[c.letter] = attrs
    if len(cols) < 2 and not any("note" in a for a in cols.values()):
        return None
    return {"name": _source_name(b, "holdings"), "sheet": b.sheet, "target": "positions",
            "header": {"row": b.header_row, "in": b.range}, "month_column": b.month_col,
            **({"share": _share(b)} if _share(b) < 1 else {}), "columns": cols}


def assemble(d: Draft) -> dict:
    sources = []
    by_block: dict[str, list[Slot]] = {}
    for s in d.slots:
        by_block.setdefault(s.block.id, []).append(s)
    for b in d.blocks:
        slots = by_block.get(b.id)
        if not slots:
            continue
        cols = {}
        for s in slots:
            attrs = {"account": s.account, "group": s.group, "currency": s.currency}
            if s.col.minus:
                attrs["minus"] = list(s.col.minus)
            attrs.update(_window(s.months, b.months))
            cols[s.col.letter] = attrs
        shares = {s.col.share for s in slots}
        if len(shares) > 1:
            for s in slots:
                if s.col.share < 1:
                    cols[s.col.letter]["share"] = s.col.share
        names = [s.account for s in slots]
        src = {"name": _source_name(b), "sheet": b.sheet,
               "target": "snapshots", "header": {"row": b.header_row, "in": b.range},
               "month_column": b.month_col}
        if len(set(names)) < len(names):
            src["sum"] = True
        if len(shares) == 1 and (share := min(shares)) < 1 or (share := _share(b)) < 1:
            src["share"] = share
        src["columns"] = cols
        sources.append(src)
        if pos := _positions(b, slots):
            sources.append(pos)

    for b in d.long_blocks:
        value = next(c for c in b.columns if c.letter == b.long_fields["value"])
        fields = {"month": b.month_col, **b.long_fields}
        defaults = {"group": b.sheet}
        if "currency" not in fields:
            defaults["currency"] = value.currency_hint or _codes(value.header, b.title) or d.base
        sources.append({"name": _source_name(b), "sheet": b.sheet, "target": "snapshots", "layout": "long",
                        "header": {"row": b.header_row, "in": b.range}, "fields": fields, "defaults": defaults})

    # Exchange rates and prices sit in their own blocks; spreadsheet errors there are skipped.
    seen_pairs = set()
    for b in d.blocks:
        fx = {c.letter: {"from": c.fx[0], "to": c.fx[1]} for c in b.columns if c.role == "fx"}
        if fx:
            sources.append({"name": _source_name(b, "rates"), "sheet": b.sheet, "target": "fx_rates",
                            "header": {"row": b.header_row, "in": b.range}, "month_column": b.month_col,
                            "on_error": "skip", "columns": fx})
            seen_pairs |= {(m, *c.fx) for c in b.columns if c.role == "fx" for m in b.months}
    for b in d.blocks:
        if not PRICE_SHEET.search(b.sheet) or any(c.feeds for c in b.columns):
            continue
        cols = {}
        for c in b.columns:
            name = c.header if c.header and not GENERIC.match(c.header) else c.label
            ccy = _codes(c.label if name == c.header else "", c.header) or c.currency_hint
            if c.role != "value" or not name or _PAIR.match(name) or not ccy:
                continue
            cols[c.letter] = {"instrument": name, "currency": ccy}
        if cols:
            sources.append({"name": _source_name(b, "prices"), "sheet": b.sheet, "target": "prices",
                            "header": {"row": b.header_row, "in": b.range}, "month_column": b.month_col,
                            "on_error": "skip", "columns": cols})

    m = {"base_currency": d.base, "on_error": "skip"}
    if d.check:
        m["checks"] = [d.check]
    m["sources"] = sources
    return m


# --------------------------------------------------------------------------- the model's part

LLM_PROMPT = """You tidy up account names drafted from a personal finance spreadsheet's headers.
Each item is one drafted account with the sheet, years and headers it came from. Return JSON:
{"items": [{"draft": <draft name>, "account": <clean name>, "group": <category>}]}, one per draft.

- account: the bank, broker or wallet, short and readable (e.g. "Commerzbank", "Trade Republic").
  The same real account often has slightly different titles in different years: give those the
  exact same name. Never give two drafts with different currencies the same name.
- group: one short category: Cash, Savings, Bonds, Funds, Stocks, ETFs, Crypto, Gold or Other.
  If an item has "group_from_sheet", use exactly that group. Otherwise: current accounts, e-money
  and multi-currency accounts (Wise, Revolut) are Cash; savings accounts, time deposits and money
  market or savings products are Savings; coin wallets and exchanges (Trezor, Ledger, Coinbase) are
  Crypto; brokers are Stocks. Use Other only when none of these fits.
Return every draft exactly once."""

_SCHEMA = {"type": "object", "properties": {"items": {"type": "array", "items": {
    "type": "object", "properties": {"draft": {"type": "string"}, "account": {"type": "string"},
                                      "group": {"type": "string"}},
    "required": ["draft", "account", "group"]}}}, "required": ["items"]}


def _draft_accounts(d: Draft) -> dict[str, dict]:
    out: dict[str, dict] = {}
    for s in d.slots:
        e = out.setdefault(s.account, {"draft": s.account, "currency": s.currency, "sheet": s.block.sheet,
                                       "years": set(), "titles": set(), "headers": set()})
        e["years"] |= {m[:4] for m in s.months}
        if s.block.title:
            e["titles"].add(s.block.title)
        for h in (s.col.header, s.col.label):
            if h and len(h) <= 40:
                e["headers"].add(h)
        if s.category:
            e["group_from_sheet"] = s.category
    return out


def relabel(d: Draft, client, model: str, feedback: str | None = None, num_ctx: int = 8192) -> list[str]:
    """Let the model clean up account names and pick groups. Which cells count, and their
    currencies, stay as traced. Returns problems with its answer."""
    drafts = _draft_accounts(d)
    items = [{**e, "years": sorted(e["years"]), "titles": sorted(e["titles"]), "headers": sorted(e["headers"])}
             for e in drafts.values()]
    msgs = [{"role": "system", "content": LLM_PROMPT},
            {"role": "user", "content": json.dumps(items, ensure_ascii=False)}]
    if feedback:
        msgs.append({"role": "user", "content": "Those names failed to import:\n" + feedback
                     + "\nGive the accounts involved distinct names."})
    reply = client.chat(model, msgs, format=_SCHEMA, options={"num_ctx": num_ctx, "temperature": 0})
    try:
        got = {str(i["draft"]): i for i in json.loads(reply.get("content") or "{}").get("items", [])}
    except (json.JSONDecodeError, AttributeError, TypeError, KeyError):
        return ["the model did not return valid JSON"]
    problems = [f"no name for {name!r}" for name in drafts if name not in got]
    names: dict[str, set] = {}
    for name, e in drafts.items():
        g = got.get(name, {})
        names.setdefault(str(g.get("account") or name).strip()[:80], set()).add(e["currency"])
    clash = [n for n, ccys in names.items() if len(ccys) > 1]
    if clash:
        problems.append("these names would add up different currencies: " + ", ".join(clash))
        return problems
    for s in d.slots:
        g = got.get(s.account)
        if g:
            s.account = str(g.get("account") or s.account).strip()[:80]
            s.group = str(g.get("group") or s.group).strip()[:40]
        if s.category:   # the sheet itself says what this is: keep that group, and the accounts apart
            s.group = s.category
            if s.split and not s.account.lower().endswith(s.category.lower()):
                s.account = f"{s.account} {s.category}"
    d.classify = "llm"
    return problems


# --------------------------------------------------------------------------- trying the draft

@dataclass
class Trial:
    ok: bool
    problems: list[str]
    summary: str = ""
    months_checked: int = 0
    mismatches: list[str] = field(default_factory=list)
    unconvertible: int = 0
    conn: object = None


def try_import(d: Draft, *, today=None) -> Trial:
    """Import into a throw-away database; compare with the traced total for every month."""
    from .tools import get_total

    try:
        m = validate(yaml.safe_load(to_yaml(d)))
        m["checks"] = []  # compared month by month below instead, so one bad month doesn't hide the rest
    except ValueError as e:
        return Trial(False, [str(e)])
    m["dir"] = str(Path(d.workbook).parent)
    conn = sqlite3.connect(":memory:")
    conn.row_factory = sqlite3.Row
    conn.executescript(dbmod.SCHEMA)
    try:
        res = import_workbook(d.workbook, m, conn, today=today)
    except ImportFailed as e:
        return Trial(False, e.problems if hasattr(e, "problems") else [str(e)])
    t = Trial(True, [], summary=f"{res.months[0]} to {res.months[1]}: "
              + ", ".join(f"{n} {k}" for k, n in res.counts.items() if n))
    if not d.check and d.check_candidates:
        latest = get_total(conn, currency=d.base)
        for s, c, v in d.check_candidates:
            if "error" not in latest and abs(latest["total"] - v) <= max(1.0, abs(v) * 1e-4):
                d.check = {"sheet": s, "cell": c, "month": "latest", "tolerance": 1.0}
                break
    t.conn = conn
    for s, c, month, want in d.total_cells:
        got = get_total(conn, month=month, currency=d.base)
        if "error" in got or got.get("month") != month:
            t.unconvertible += 1
            continue
        t.months_checked += 1
        tol = max(1.0, abs(want) * 1e-4)
        if abs(got["total"] - want) > tol:
            t.mismatches.append(f"{month}: workbook {want:,.2f}, imported {got['total']:,.2f} {d.base} "
                                f"('{s}'!{c})")
    return t


def to_yaml(d: Draft) -> str:
    m = d.mapping()
    head = [f"# Drafted by `umbra init` from {Path(d.workbook).name} on {dt.date.today()}"
            f" (labels: {d.classify}).",
            "# Review the account names, groups and currencies; the cells and months come from",
            "# the workbook's own formulas. See samples/sample_mapping.yaml for every option.", ""]
    return "\n".join(head) + yaml.safe_dump(m, sort_keys=False, allow_unicode=True, width=110)


def relabel_and_try(d: Draft, client, model: str, *, today=None, retries: int = 2,
                    log=lambda msg: None) -> Trial:
    """classify='llm': the model labels, the draft is tried, errors go back to it (twice at most).
    If the labels never import, the deterministic labels are restored."""
    saved = [(s.account, s.group, s.currency) for s in d.slots]
    feedback = None
    for attempt in range(retries + 1):
        problems = relabel(d, client, model, feedback=feedback)
        trial = try_import(d, today=today)
        if trial.ok and not problems:
            return trial
        feedback = "\n".join(problems + trial.problems)
        log(f"attempt {attempt + 1} failed: {feedback.splitlines()[0]}")
    for s, (a, g, c) in zip(d.slots, saved):
        s.account, s.group, s.currency = a, g, c
    d.classify = "none"
    d.notes.append("The model's labels did not import cleanly, so the header-based labels are used.")
    return try_import(d, today=today)
