"""Scan a workbook for monthly blocks, and trace which cells feed a total.

Everything here is deterministic. `umbra init` uses it to give the model a small,
structured summary to label, and to rule out columns that would be counted twice.
"""

from __future__ import annotations

import datetime as dt
import re
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.formula import ArrayFormula

from .importer import EXCEL_ERRORS
from .months import parse_month
from .rates import _PAIR

MIN_RUN = 3
HELPER = re.compile(r"\+/-|%|\bchange\b|\bdiff|veränderung|\bgrowth\b|\breturn\b|\bvs\b|rendite", re.I)
TOTAL = re.compile(r"\btotal\b|\bsumme?\b|\bgesamt\b|\bjumlah\b", re.I)

# What kind of holding a column is, from its header or the labels written above it.
CATEGORIES = [
    ("ETFs", re.compile(r"\betfs?\b|\bindex ?fonds?\b", re.I)),
    ("Stocks", re.compile(r"\baktien?\b|\bstocks?\b|\bshares\b|\bequit(?:y|ies)\b|\bsaham\b", re.I)),
    ("Bonds", re.compile(r"\banleihen?\b|\bbonds?\b|\bobligasi\b|\bsbn\b|\bsukuk\b", re.I)),
    ("Crypto", re.compile(r"\bcrypto|\bkrypto|\bkripto", re.I)),
    ("Gold", re.compile(r"\bgold\b|\bemas\b|\bsilver\b|\bsilber\b|\betc\b", re.I)),
    ("Funds", re.compile(r"\bfunds?\b|\bfonds\b|\breksa ?dana\b", re.I)),
    ("Cash", re.compile(r"^(?:cash|bargeld|kas|tunai|trading wallet|cash wallet|rdn)\b", re.I)),
]
CRYPTO_TICKERS = {"BTC", "ETH", "XRP", "SOL", "ADA", "DOGE", "USDT", "USDC", "BNB", "DOT", "LTC", "AVAX",
                  "LINK", "TRX", "XLM", "MATIC", "POL", "SHIB", "ATOM", "NEAR"}


def category(text: str) -> str:
    for name, rx in CATEGORIES:
        if rx.search(text or ""):
            return name
    return ""
_CCY_FORMATS = [("€", "EUR"), ("[$EUR", "EUR"), ("Rp", "IDR"), ("[$IDR", "IDR"), ("£", "GBP"),
                ("[$GBP", "GBP"), ("¥", "JPY"), ("[$JPY", "JPY"), ("CHF", "CHF"), ("[$SGD", "SGD"),
                ("[$USD", "USD"), ("$", "USD")]


@dataclass
class Column:
    letter: str
    header: str
    label: str = ""                 # title text above the header, if any
    notes: list = field(default_factory=list)  # every label above this column and its +/- columns
    category: str = ""              # ETFs, Stocks, Bonds, Crypto, Gold, Funds, Cash, from header or labels
    minus: list = field(default_factory=list)  # a Total that also adds cells outside every block:
    outside: list = field(default_factory=list)  # count it less these sibling columns; the outside cells
    numbers: int = 0
    errors: int = 0
    texts: int = 0
    first: float | None = None
    last: float | None = None
    currency_hint: str | None = None
    formula: str | None = None      # first data row's formula, if any
    role: str = "value"             # value | helper | total | fx | text
    total_of: list[str] = field(default_factory=list)
    fx: tuple[str, str] | None = None
    feeds: set = field(default_factory=set)   # months where this column's cell feeds the traced total
    share: float = 1.0                        # counted at this fraction (0.5*X in the total)
    converted_by: list = field(default_factory=list)  # rate/price cells that convert it in the total

    def describe(self) -> str:
        bits = [f'{self.letter} "{self.header}"']
        if self.label:
            bits.append(f'title "{self.label}"')
        bits.append(f"{self.numbers} numbers" + (f", {self.errors} errors" if self.errors else ""))
        if self.first is not None:
            bits.append(f"first {self.first:,.2f} last {self.last:,.2f}")
        if self.currency_hint:
            bits.append(f"format {self.currency_hint}")
        return ", ".join(bits)


@dataclass
class Block:
    id: str
    sheet: str
    header_row: int
    month_col: str
    first_col: str
    last_col: str
    first_row: int
    last_row: int
    months: list[str]
    columns: list[Column]
    title: str = ""
    layout: str = "wide"            # wide | long
    long_fields: dict = field(default_factory=dict)

    @property
    def range(self) -> str:
        return f"{self.first_col}:{self.last_col}"

    def month_at(self, row: int) -> str | None:
        i = row - self.first_row
        return self.months[i] if 0 <= i < len(self.months) else None


def _month_cell(v) -> str | None:
    # Only real dates or month-like text: plain numbers are values, not Excel dates.
    if isinstance(v, (dt.datetime, dt.date, str)):
        return parse_month(v)
    return None


def _text(v) -> str:
    if v is None:
        return ""
    s = str(v).strip()
    return "" if s.upper() in EXCEL_ERRORS else s


def _formula(v) -> str | None:
    if isinstance(v, ArrayFormula):
        v = v.text
    return v if isinstance(v, str) and v.startswith("=") else None


def _currency(fmt: str | None) -> str | None:
    if not fmt:
        return None
    for sym, code in _CCY_FORMATS:
        if sym in fmt:
            return code
    return None


def _same_row_sum(formula: str, row: int) -> list[str] | None:
    """'=B7+D7+F7' on row 7 -> ['B', 'D', 'F'] (only plain same-row additions)."""
    body = formula.lstrip("=").replace("$", "").replace(" ", "")
    m = re.fullmatch(r"SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)", body, re.I)
    if m and int(m.group(2)) == row == int(m.group(4)):
        a, b = column_index_from_string(m.group(1).upper()), column_index_from_string(m.group(3).upper())
        return [get_column_letter(c) for c in range(a, b + 1)]
    parts = body.split("+")
    cols = []
    for p in parts:
        m = re.fullmatch(r"([A-Z]+)(\d+)", p, re.I)
        if not m or int(m.group(2)) != row:
            return None
        cols.append(m.group(1).upper())
    return cols if len(cols) >= 2 else None


def _find_runs(ws) -> list[tuple[int, int, int]]:
    """(month column, first data row, last data row) for every run of >= MIN_RUN month cells."""
    runs = []
    for c in range(1, ws.max_column + 1):
        r = 1
        while r <= ws.max_row:
            if _month_cell(ws.cell(r, c).value):
                start, prev = r, _month_cell(ws.cell(r, c).value)
                r += 1
                while r <= ws.max_row:
                    m = _month_cell(ws.cell(r, c).value)
                    if not m or m < prev:
                        break
                    prev = m
                    r += 1
                if r - start >= MIN_RUN:
                    runs.append((c, start, r - 1))
            else:
                r += 1
    return runs


def _scan_sheet(ws, fws, prefix: str) -> list[Block]:
    runs = _find_runs(ws)
    month_cols_at = {}
    for c, a, b in runs:
        month_cols_at.setdefault(a - 1, set()).add(c)
    blocks = []
    for n, (mc, a, b) in enumerate(sorted(runs, key=lambda x: (x[1], x[0])), 1):
        hr = a - 1
        months = [_month_cell(ws.cell(r, mc).value) for r in range(a, b + 1)]
        cols: list[Column] = []
        c = mc + 1
        while c <= ws.max_column:
            if c in month_cols_at.get(hr, set()):
                break
            head = _text(ws.cell(hr, c).value)
            cells = [ws.cell(r, c) for r in range(a, b + 1)]
            nums = [x.value for x in cells if isinstance(x.value, (int, float)) and not isinstance(x.value, bool)]
            errs = sum(1 for x in cells if isinstance(x.value, str) and x.value.strip().upper() in EXCEL_ERRORS)
            texts = sum(1 for x in cells if isinstance(x.value, str) and x.value.strip()
                        and x.value.strip().upper() not in EXCEL_ERRORS)
            if not head and not nums and not errs:
                break
            col = Column(get_column_letter(c), head, numbers=len(nums), errors=errs, texts=texts,
                         first=nums[0] if nums else None, last=nums[-1] if nums else None,
                         currency_hint=_currency(cells[0].number_format))
            for up in range(hr - 1, max(hr - 8, 0), -1):
                v = ws.cell(up, c).value
                t = _text(v) if isinstance(v, str) else ""
                if t:
                    col.label = t[:60]
                    break
            if fws is not None:
                col.formula = _formula(fws.cell(a + min(1, b - a), c).value)
            cols.append(col)
            c += 1
        if not cols:
            continue
        title = ""
        for up in range(hr - 1, max(hr - 4, 0), -1):   # the topmost line above the dates names the block
            v = ws.cell(up, mc).value
            if v is not None and not isinstance(v, str):
                break
            t = _text(v)
            if t:
                title = t[:60]
        blk = Block(f"{prefix}{n}", ws.title, hr, get_column_letter(mc), get_column_letter(mc),
                    cols[-1].letter, a, b, months, cols, title)
        _classify(blk)
        _annotate(blk, ws)
        blocks.append(blk)
    return blocks


def _classify(b: Block) -> None:
    # Long layout: months repeat, and a text column names the account.
    if len(set(b.months)) < len(b.months):
        texts = [c for c in b.columns if c.texts >= len(b.months) // 2]
        nums = [c for c in b.columns if c.numbers >= len(b.months) // 2]
        if texts and nums:
            b.layout = "long"
            value = next((c for c in nums if re.search(r"value|amount|balance|wert|nilai", c.header, re.I)),
                         nums[0])
            ccy = next((c for c in texts if re.search(r"curr|ccy|währung", c.header, re.I)), None)
            acct = next(c for c in texts if c is not ccy)
            b.long_fields = {"account": acct.letter, "value": value.letter,
                             **({"currency": ccy.letter} if ccy else {})}
        return
    values = [c for c in b.columns if c.numbers or c.errors]
    for col in b.columns:
        m = _PAIR.match(col.header)
        if m:
            col.role, col.fx = "fx", (m.group(1).upper(), m.group(2).upper())
        elif not (col.numbers or col.errors):
            col.role = "text"
        elif HELPER.search(col.header):
            col.role = "helper"
        elif col.formula and (parts := _same_row_sum(col.formula, b.first_row + min(1, b.last_row - b.first_row))):
            col.role, col.total_of = "total", parts
        elif TOTAL.search(col.header) and len(values) > 1:
            col.role = "total"


def _annotate(b: Block, ws) -> None:
    """Collect the labels above each value column (the ETF names over "ETFs", "Aktien" over AAPL) and
    the kind of holding they describe."""
    if b.layout != "wide":
        return
    cols = b.columns
    for i, col in enumerate(cols):
        if col.role != "value":
            continue
        span = [col]
        for nxt in cols[i + 1:]:
            if nxt.role != "helper":
                break
            span.append(nxt)
        notes = []
        for up in range(max(b.header_row - 4, 1), b.header_row):
            for c in span:
                v = ws[f"{c.letter}{up}"].value
                t = _text(v) if isinstance(v, str) else ""
                if t and t != col.header and t not in notes:
                    notes.append(t[:60])
        col.notes = notes
        head = col.header.strip()
        col.category = (category(head) or next((k for n in reversed(notes) if (k := category(n))), "")
                        or ("Crypto" if head.upper() in CRYPTO_TICKERS else ""))


def scan(path: str | Path) -> tuple[list[Block], object, object]:
    """All monthly blocks in the workbook, plus the value and formula workbooks."""
    p = Path(path)
    wb = openpyxl.load_workbook(p, data_only=True, keep_links=False)
    fwb = openpyxl.load_workbook(p, data_only=False, keep_links=False) if p.suffix.lower() != ".csv" else None
    blocks = []
    for i, ws in enumerate(wb.worksheets, 1):
        fws = fwb[ws.title] if fwb is not None else None
        blocks.extend(_scan_sheet(ws, fws, f"S{i}B"))
    return blocks, wb, fwb


# --------------------------------------------------------------------------- formula tracing

_REF_TOKEN = (r"(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?"
              r"|\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?")
_TOKEN = re.compile(_REF_TOKEN + r"|[A-Za-z_][\w.]*\(|\d+(?:\.\d+)?|\S")
_REF_PARTS = re.compile(r"(?:(?:'((?:[^']|'')+)'|([A-Za-z_][\w.]*))!)?\$?([A-Z]{1,3})\$?(\d+)"
                        r"(?::\$?([A-Z]{1,3})\$?(\d+))?")


@dataclass
class Trace:
    leaves: dict = field(default_factory=dict)      # (sheet, coord) -> converting cell or None
    rates: set = field(default_factory=set)         # cells used to convert or price a value
    opaque: list = field(default_factory=list)      # formulas with functions we don't follow
    parent: dict = field(default_factory=dict)      # cell -> formula cell it was reached from
    factor: dict = field(default_factory=dict)      # cell -> constant it is multiplied by (0.5*X: a share)


def _expand(tok: str, sheet: str) -> list[tuple[str, str]]:
    m = _REF_PARTS.fullmatch(tok)
    sh = (m.group(1) or m.group(2) or sheet).replace("''", "'")
    c1, r1 = column_index_from_string(m.group(3)), int(m.group(4))
    c2, r2 = (column_index_from_string(m.group(5)), int(m.group(6))) if m.group(5) else (c1, r1)
    return [(sh, f"{get_column_letter(c)}{r}") for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]


def _terms(formula: str) -> list[list[str]] | None:
    """Top-level +/- terms, each a list of tokens. None if it uses functions other than SUM."""
    toks = _TOKEN.findall(formula.lstrip("="))
    terms, cur, depth = [], [], 0
    for t in toks:
        if t.endswith("(") and len(t) > 1:
            if t[:-1].upper() != "SUM":
                return None
            depth += 1
            continue
        if t == "(":
            depth += 1
            continue
        if t == ")":
            depth -= 1
            continue
        if depth == 0 and t in "+-" and len(t) == 1:
            if cur:
                terms.append(cur)
            cur = []
            continue
        if depth > 0 and t == ",":
            terms.append(cur)  # SUM(a, b): separate terms
            cur = []
            continue
        cur.append(t)
    if cur:
        terms.append(cur)
    return terms


RATE_SHEET = re.compile(r"rate|fx|kurs|price|preis|harga|exchange|wechsel|currenc|währung", re.I)


def trace(fwb, cells: list[tuple[str, str]], max_depth: int = 12, is_rate=None) -> Trace:
    """Follow a total down to the input cells that feed it.

    Per +/- term: a lone reference is followed. In a product, references to other
    sheets are rates or prices; a same-sheet formula is followed, and a same-sheet
    plain cell is an input converted by that rate. A product with no same-sheet
    reference, or a formula using other functions, makes the cell itself an input.
    `is_rate(sheet, coord)` says which cells hold rates or prices (default: by sheet name).
    """
    is_rate = is_rate or (lambda sheet, coord: bool(RATE_SHEET.search(sheet)))
    t = Trace()
    seen = set()

    def is_formula(sheet: str, coord: str) -> bool:
        return sheet in fwb.sheetnames and _formula(fwb[sheet][coord].value) is not None

    def walk(sheet: str, coord: str, depth: int, parent=None, factor=None) -> None:
        if (sheet, coord) in seen or depth > max_depth or sheet not in fwb.sheetnames:
            return
        seen.add((sheet, coord))
        if parent:
            t.parent[(sheet, coord)] = parent
        if factor is not None:
            t.factor[(sheet, coord)] = factor
        here = (sheet, coord)
        f = _formula(fwb[sheet][coord].value)
        if f is None:
            if fwb[sheet][coord].value is not None:
                t.leaves.setdefault((sheet, coord), None)
            return
        terms = _terms(f)
        if terms is None:
            t.opaque.append(f"'{sheet}'!{coord}")
            t.leaves[(sheet, coord)] = None
            return
        if any(not any(re.fullmatch(_REF_TOKEN, tok) for tok in term) for term in terms):
            # A typed-in number inside the formula (=5800+1990, =B5+100): the cell is an input itself.
            t.leaves[(sheet, coord)] = None
            return
        for term in terms:
            refs = [r for tok in term if re.fullmatch(_REF_TOKEN, tok) for r in _expand(tok, sheet)]
            product = any(tok in ("*", "/") for tok in term)
            if not product:
                for r in refs:
                    walk(*r, depth + 1, here)
                continue
            consts = [float(tok) for tok in term if re.fullmatch(r"\d+(?:\.\d+)?", tok)]
            if len(refs) == 1 and len(consts) == 1 and "/" not in term and 0 < consts[0] <= 1:
                walk(*refs[0], depth + 1, here, consts[0])  # 0.5*X: half of X counts
                continue
            same = [r for r in refs if r[0] == sheet]
            other = [r for r in refs if r[0] != sheet]
            if not same and len(other) >= 2:
                rates = [r for r in other if is_rate(*r)]
                values = [r for r in other if not is_rate(*r)]
                if rates and values:          # Accounts!E5*FX!B5: a value elsewhere, converted
                    t.rates.update(rates)
                    for r in values:
                        if is_formula(*r):
                            walk(*r, depth + 1, here)
                        else:
                            t.leaves[r] = rates[0]
                            t.parent.setdefault(r, here)
                    continue
            t.rates.update(other)
            if not same:
                t.leaves[(sheet, coord)] = other[0] if other else None
            elif any(is_formula(*r) for r in same):
                for r in same:
                    walk(*r, depth + 1, here)
            else:
                for r in same:
                    t.leaves[r] = other[0] if other else None
                    t.parent.setdefault(r, here)

    for sheet, coord in cells:
        walk(sheet, coord, 0)
    return t


def mark_feeds(blocks: list[Block], tr: Trace, values=None) -> list[str]:
    """Record, per column, the months whose cell feeds the traced total.

    If an input lies outside every block, the nearest formula above it that is inside a
    block (usually a "Total" column) counts instead of its parts. Returns inputs that
    could not be placed in any block.
    """
    where: dict = {}
    for b in blocks:
        for col in b.columns:
            col.feeds, col.converted_by, col.share, col.minus, col.outside = set(), [], 1.0, [], []
            for r in range(b.first_row, b.last_row + 1):
                where[(b.sheet, f"{col.letter}{r}")] = (col, b.month_at(r))

    def ancestors(cell):
        chain = []
        while cell in tr.parent and tr.parent[cell] not in chain:
            cell = tr.parent[cell]
            chain.append(cell)
        return chain

    promoted, lost, outside = set(), [], {}
    for leaf in tr.leaves:
        if leaf in where:
            continue
        up = next((a for a in ancestors(leaf) if a in where), None)
        if up:
            promoted.add(up)
            outside.setdefault(up, []).append(leaf)
        else:
            lost.append(f"'{leaf[0]}'!{leaf[1]}")

    # A Total that adds its own row's columns plus cells outside every block (a separate stock list):
    # keep the columns, and count the Total less those columns. Only when that is the same every month.
    kept: dict = {}
    for cell in promoted:
        inside = [leaf for leaf in tr.leaves if leaf in where and cell in ancestors(leaf)]
        row = re.sub(r"[A-Z]+", "", cell[1])
        if inside and all(lf[0] == cell[0] and re.sub(r"[A-Z]+", "", lf[1]) == row
                          and where[lf][0] is not where[cell][0] for lf in inside):
            kept.setdefault(id(where[cell][0]), []).append(
                (cell, tuple(sorted({where[lf][0].letter for lf in inside}))))
    def blank(sheet: str, coord: str) -> bool:
        v = values[sheet][coord].value if values is not None else None
        return values is not None and (v is None or v == 0)

    remainder, union = set(), {}
    for k, v in kept.items():
        u = tuple(sorted({c for _, sibs in v for c in sibs}))
        # A month whose Total skips a column is fine when that column is empty or 0 there.
        if all(set(sibs) == set(u) or all(blank(cell[0], f"{c}{re.sub(r'[A-Z]+', '', cell[1])}")
                                           for c in set(u) - set(sibs)) for cell, sibs in v):
            remainder.add(k)
            union[k] = list(u)
    keep_under = {cell for k in remainder for cell, _ in kept[k]}
    def share(cell) -> float:
        f = tr.factor.get(cell, 1.0)
        for a in ancestors(cell):
            f *= tr.factor.get(a, 1.0)
        return f

    conv: dict = {}
    for leaf, c in tr.leaves.items():
        if leaf in where and not any(a in promoted and a not in keep_under for a in ancestors(leaf)):
            col, month = where[leaf]
            col.feeds.add(month)
            col.share = share(leaf)
            if c:
                conv.setdefault(id(col), set()).add(f"'{c[0]}'!{c[1]}")
    for cell in promoted:
        col, month = where[cell]
        col.feeds.add(month)
        col.share = share(cell)
        if cell in keep_under:
            col.minus = union[id(col)]
            col.outside = col.outside + [lf for lf in outside[cell] if lf not in col.outside][:4]
    for b in blocks:
        for col in b.columns:
            col.converted_by = sorted(conv.get(id(col), ()))
    return lost


def total_cells(ws, column: str, blocks: list[Block]) -> list[tuple[str, str, str]]:
    """Every month row of `column` in this sheet: (sheet, coord, month). For tracing a whole history."""
    out, seen = [], set()
    for b in blocks:
        if b.sheet != ws.title or column not in {c.letter for c in b.columns}:
            continue
        for r in range(b.first_row, b.last_row + 1):
            if ws[f"{column}{r}"].value is not None and r not in seen:
                seen.add(r)
                out.append((ws.title, f"{column}{r}", b.month_at(r)))
    return out
