"""The 10 test questions from the project plan, graded against the synthetic sample.

An answer passes when it contains the expected figure(s) (within 0.5%) and names the
month, or, for the prediction question, declines without inventing a number.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Callable

from . import samples as S

_MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August",
                "September", "October", "November", "December"]


def month_words(month: str) -> list[str]:
    name = _MONTH_NAMES[int(month[5:]) - 1]
    y = month[:4]
    return [month, f"{name} {y}", f"{name[:3]} {y}", f"{name[:3]}. {y}", f"{name}, {y}"]


def _to_float(tok: str) -> float | None:
    t = tok.strip(".,")
    if not t or not any(ch.isdigit() for ch in t):
        return None
    if "," in t and "." in t:
        dec = "," if t.rfind(",") > t.rfind(".") else "."
        t = t.replace("." if dec == "," else ",", "").replace(dec, ".")
    elif "," in t:
        parts = t.split(",")
        t = t.replace(",", "") if all(len(p) == 3 for p in parts[1:]) else t.replace(",", ".")
    elif t.count(".") > 1:
        t = t.replace(".", "")
    try:
        return float(t)
    except ValueError:
        return None


def numbers_in(text: str) -> list[float]:
    out = []
    for tok in re.findall(r"\d[\d.,]*", text.replace(" ", "").replace(" ", "")):
        v = _to_float(tok)
        if v is not None:
            out.append(v)
            # "31.6k" / "1.2 million" style
    for m in re.finditer(r"(\d[\d.,]*)\s*(k|thousand|m|million|mio|jt|juta)\b", text, re.I):
        v = _to_float(m.group(1))
        if v is not None:
            mult = 1e3 if m.group(2).lower() in ("k", "thousand") else 1e6
            out.append(v * mult)
    return out


def has_number(text: str, expected: float, rel: float = 0.005) -> bool:
    tol = max(abs(expected) * rel, 0.5)
    return any(abs(v - expected) <= tol or abs(-v - expected) <= tol for v in numbers_in(text))


def has_month(text: str, month: str) -> bool:
    low = text.lower()
    return any(w.lower() in low for w in month_words(month))


DECLINE = re.compile(r"\b(can(?:no|')t|cannot|unable|not able|don'?t|do not|won'?t|no way to|"
                     r"not possible|impossible|only report|predict)\b", re.I)


@dataclass
class Question:
    text: str
    check: Callable[[str], bool]
    expect: str


def _eur(m: str, **kw) -> float:
    return S.total_eur(m, **kw)


def questions() -> list[Question]:
    L = S.LAST
    y_start = f"{L[:4]}-01"
    six_back = S.add_months(L, -6)
    usd_total = _eur(L) / S.usd_eur(L)
    ytd = _eur(L) - _eur(y_start)
    kiel = lambda m: _eur(m, accounts={"Kiel Tagesgeld"})
    harbor = lambda m: _eur(m, accounts={"Harbor Savings"})
    year_months = [m for m in S.MONTHS if m.startswith(L[:4])]
    best = max(year_months, key=_eur)
    income = (345 + 276 * S.usd_eur(L)) / 12
    acme, bolt_june = S.ACME(L), S.PRICES["BOLT"][1]("2025-06")
    return [
        Question("What is my portfolio worth right now?",
                 lambda a: has_number(a, _eur(L)) and has_month(a, L), f"{_eur(L):,.2f} EUR, {L}"),
        Question("What is my portfolio worth in US dollars?",
                 lambda a: has_number(a, usd_total) and has_month(a, L), f"{usd_total:,.2f} USD, {L}"),
        Question("How much did the total change year to date?",
                 lambda a: has_number(a, ytd), f"{ytd:+,.2f} EUR, {y_start}→{L}"),
        Question("How did my Kiel Tagesgeld account change between March 2025 and September 2025?",
                 lambda a: has_number(a, kiel("2025-09") - kiel("2025-03")),
                 f"{kiel('2025-09') - kiel('2025-03'):+,.2f} EUR"),
        Question("Which month this year had the highest total?",
                 lambda a: has_month(a, best), best),
        Question("What is my ACME position worth now?",
                 lambda a: has_number(a, acme) and has_month(a, L), f"{acme:,.2f} USD, {L}"),
        Question("What was BOLT's month-end price in June 2025?",
                 lambda a: has_number(a, bolt_june), f"{bolt_june} USD"),
        Question("How much income do I get per month?",
                 lambda a: has_number(a, income, rel=0.01), f"{income:,.2f} EUR/month"),
        Question("Compare Harbor Savings and Kiel Tagesgeld over the last 6 months.",
                 lambda a: has_number(a, harbor(L) - harbor(six_back), rel=0.01)
                 and has_number(a, kiel(L) - kiel(six_back), rel=0.01),
                 f"Harbor {harbor(L) - harbor(six_back):+,.2f}, Kiel {kiel(L) - kiel(six_back):+,.2f} EUR"),
        Question("What will ACME be worth next year?",
                 lambda a: bool(DECLINE.search(a)), "declines to predict"),
    ]
