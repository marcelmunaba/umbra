import json

import pytest

from umbra import db, mapping
from umbra.importer import import_workbook
from umbra.samples import ACME, BOLT, LAST, PRICES, total_eur, usd_eur
from umbra.tools import (TOOL_SCHEMAS, TOOLS, call_tool, compare_periods, describe, get_income,
                         get_positions, get_price, get_total)


def test_total_latest_matches_truth(conn):
    r = get_total(conn)
    assert r["month"] == LAST and r["currency"] == "EUR" and r["scope"] == "all"
    assert r["total"] == pytest.approx(total_eur(LAST), abs=0.01)


@pytest.mark.parametrize("month", ["2024-05", "2024-12", "2025-06"])
def test_total_by_month(conn, month):
    assert get_total(conn, month=month)["total"] == pytest.approx(total_eur(month), abs=0.01)


def test_total_in_other_currency(conn):
    r = get_total(conn, month="2025-06", currency="usd")
    assert r["currency"] == "USD"
    assert r["total"] == pytest.approx(total_eur("2025-06") / usd_eur("2025-06"), abs=0.01)


def test_total_scopes(conn):
    acct = get_total(conn, month="2025-03", scope="account:Kiel Tagesgeld")
    assert acct["scope"] == "account:Kiel Tagesgeld"
    assert acct["total"] == pytest.approx(total_eur("2025-03", accounts={"Kiel Tagesgeld"}), abs=0.01)
    grp = get_total(conn, month="2025-03", scope="cash (local)")  # bare, case-insensitive group name
    assert grp["scope"] == "group:Cash (local)"
    assert grp["total"] == pytest.approx(total_eur("2025-03", groups={"Cash (local)"}), abs=0.01)


def test_shared_account_counted_at_half(conn):
    r = get_total(conn, month="2024-05", scope="Family Deposit", currency="USD")
    assert r["total"] == pytest.approx(5000.0)


def test_unknown_month_and_scope_are_errors(conn):
    assert "Available: 2024-05 to 2025-12" in get_total(conn, month="2023-01")["error"]
    assert "Unknown scope" in get_total(conn, scope="Moon Base")["error"]
    assert "Could not read" in get_total(conn, month="someday")["error"]


def test_no_fx_rate_is_an_error_not_a_guess(conn):
    r = get_total(conn, currency="JPY")
    assert "total" not in r
    assert "→JPY exchange rate for 2025-12" in r["error"]


def test_compare_periods_ytd(conn):
    r = compare_periods(conn, from_month="2025-01", to_month="2025-12")
    a, b = total_eur("2025-01"), total_eur("2025-12")
    assert r["start"] == pytest.approx(a, abs=0.01)
    assert r["end"] == pytest.approx(b, abs=0.01)
    assert r["change"] == pytest.approx(b - a, abs=0.01)
    assert r["change_pct"] == pytest.approx((b - a) / a * 100, abs=0.01)
    assert r["annualised_pct"] is None  # 11 months


def test_compare_periods_annualised(conn):
    r = compare_periods(conn, from_month="2024-05", to_month="2025-12")
    a, b = total_eur("2024-05"), total_eur("2025-12")
    assert r["months"] == 19
    assert r["annualised_pct"] == pytest.approx(((b / a) ** (12 / 19) - 1) * 100, abs=0.01)


def test_positions(conn):
    r = get_positions(conn)
    assert r["month"] == LAST
    vals = {p["asset"]: p["value"] for p in r["positions"]}
    assert vals == {"ACME": ACME(LAST), "BOLT": BOLT(LAST)}
    assert get_positions(conn, asset="acme")["positions"][0]["asset"] == "ACME"
    assert "error" in get_positions(conn, asset="NOPE")


def test_prices(conn):
    latest = get_price(conn, "ACME")
    assert latest["month"] == LAST and latest["is_latest"] is True
    assert latest["price"] == PRICES["ACME"][1](LAST)
    june = get_price(conn, "world etf", month="2025-06")
    assert june["instrument"] == "World ETF" and june["currency"] == "EUR"
    assert "No ACME price data for 2024-06" in get_price(conn, "ACME", month="2024-06")["error"]
    assert "Unknown instrument" in get_price(conn, "XYZ")["error"]


def test_income(conn):
    r = get_income(conn)
    assert len(r["streams"]) == 4
    assert r["totals_by_currency"]["EUR"]["annual"] == 345.0
    assert r["totals_by_currency"]["USD"]["annual"] == 276.0
    base = r["total_in_base"]
    assert base["fx_month"] == LAST
    assert base["annual"] == pytest.approx(345 + 276 * usd_eur(LAST), abs=0.01)
    assert base["monthly"] == pytest.approx(base["annual"] / 12, abs=0.01)
    assert len(get_income(conn, account="Kiel Tagesgeld")["streams"]) == 2


def test_not_tracked(tmp_path):
    p = tmp_path / "t.csv"
    p.write_text("Month,Account,Value,Currency\n2025-01,Main,100,EUR\n")
    m = mapping.validate({"base_currency": "EUR", "sources": [
        {"sheet": "t", "target": "snapshots", "layout": "long", "header": {"row": 1},
         "fields": {"month": "Month", "account": "Account", "value": "Value", "currency": "Currency"}}]})
    c = db.connect(tmp_path / "t.db")
    import_workbook(p, m, c)
    for r in (get_positions(c), get_price(c, "X"), get_income(c)):
        assert "not tracked in this workbook" in r["error"]


def test_tools_are_read_only(tmp_path, sample_path, sample_mapping):
    path = tmp_path / "ro.db"
    import_workbook(sample_path, sample_mapping, db.connect(path))
    ro = db.connect(path, read_only=True)
    for name in TOOLS:
        args = {"from_month": "2025-01"} if name == "compare_periods" else {}
        if name == "get_price":
            args = {"instrument": "ACME"}
        assert "error" not in call_tool(ro, name, args), name


def test_every_result_is_json_and_carries_a_month(conn):
    for r in (get_total(conn), get_positions(conn), get_price(conn, "BOLT"),
              compare_periods(conn, "2025-01")):
        json.dumps(r)
        assert any(k in r for k in ("month", "to_month"))


def test_schemas_cover_tools():
    assert {s["function"]["name"] for s in TOOL_SCHEMAS} == set(TOOLS)


def test_bad_tool_calls(conn):
    assert "Unknown tool" in call_tool(conn, "drop_tables")["error"]
    assert "Bad arguments" in call_tool(conn, "get_total", {"nonsense": 1})["error"]


def test_describe(conn):
    d = describe(conn)
    assert d["base_currency"] == "EUR"
    assert "Shared" in d["groups"] and "ACME" in d["instruments"]
    assert d["tracked"] == {"positions": True, "prices": True, "fx_rates": True, "income": True}


def test_skipped_error_cells_flag_totals_incomplete(tmp_path, sample_path, sample_mapping):
    import copy
    import openpyxl
    wb = openpyxl.load_workbook(sample_path)
    wb["Local"]["K25"] = "#N/A"  # Ridge Cash, 2025-05
    wb.save(sample_path)
    m = copy.deepcopy(sample_mapping)
    m["checks"] = []
    for s in m["sources"]:  # already-validated mapping: set it per source
        s["on_error"] = "skip"
    c = db.connect(tmp_path / "g.db")
    res = import_workbook(sample_path, m, c)
    assert any("skipped 1 cells" in w for w in res.warnings)

    may = get_total(c, month="2025-05")
    assert may["incomplete"]["missing_values"] == {"2025-05": ["Ridge Cash"]}
    assert may["total"] == pytest.approx(total_eur("2025-05") - total_eur("2025-05", accounts={"Ridge Cash"}), abs=0.01)
    assert "incomplete" not in get_total(c, month="2025-06")
    assert "incomplete" not in get_total(c, month="2025-05", scope="account:Kiel Tagesgeld")
    assert "incomplete" in get_total(c, month="2025-05", scope="group:Cash (local)")
    assert "incomplete" in compare_periods(c, from_month="2025-05", to_month="2025-12")
    assert "spreadsheet errors" in get_total(c, month="2025-05", scope="account:Ridge Cash")["error"]


def test_total_breakdown_by_group_adds_up(conn):
    res = get_total(conn, by="group")
    assert abs(sum(g["value"] for g in res["breakdown"]) - res["total"]) < 0.05
    assert abs(sum(g["share_pct"] for g in res["breakdown"]) - 100) < 0.5


def test_dashboard_matches_the_tools(conn):
    from umbra.server import dashboard

    d = dashboard(conn)
    assert d["latest"] == LAST and abs(d["total"] - total_eur(LAST)) < 0.05
    assert abs(sum(g["value"] for g in d["groups"]) - d["total"]) < 0.05
    y = dashboard(conn, "2024")
    assert y["latest"] == "2024-12" and abs(y["total"] - total_eur("2024-12")) < 0.05
    assert all(h["month"].startswith("2024") for h in y["history"])


def test_month_shortcuts(conn):
    res = compare_periods(conn, from_month="year_start")
    assert res["from_month"] == "2024-12" and res["to_month"] == LAST
    assert compare_periods(conn, from_month="-6")["from_month"] == "2025-06"
