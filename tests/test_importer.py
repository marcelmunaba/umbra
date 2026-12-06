import copy

import openpyxl
import pytest

from umbra import db, mapping
from umbra.importer import ImportFailed, import_workbook
from umbra.samples import FIRST, LAST, MONTHS, truth


def _import(tmp_path, path, m):
    c = db.connect(tmp_path / "t.db")
    return c, import_workbook(path, m, c)


def test_sample_imports_every_month(conn):
    months = [r[0] for r in conn.execute("SELECT DISTINCT month FROM snapshots ORDER BY month")]
    assert months == MONTHS
    assert months[0] == FIRST and months[-1] == LAST


def test_snapshots_match_truth(conn):
    rows = {(r["month"], r["account"]): r for r in conn.execute("SELECT * FROM snapshots")}
    t = truth()["snapshots"]
    assert len(rows) == len(t)
    for s in t:
        r = rows[(s["month"], s["account"])]
        assert r["value"] == pytest.approx(s["native"] * s["share"])
        assert r["currency"] == s["currency"]
        assert r["group_name"] == s["group"]


def test_stacked_block_with_new_column(conn):
    bonds = conn.execute("SELECT min(month), count(*) FROM snapshots WHERE account='Harbor Bonds'").fetchone()
    assert tuple(bonds) == ("2025-01", 12)


def test_cells_are_traceable(conn):
    cell = conn.execute("SELECT cell FROM snapshots WHERE account='Harbor Savings' AND month=?",
                        (FIRST,)).fetchone()[0]
    assert cell == "'Local'!B7"


def test_other_tables(conn):
    counts = {t: conn.execute(f"SELECT count(*) FROM {t}").fetchone()[0]
              for t in ("positions", "prices", "fx_rates", "income")}
    assert counts == {"positions": 24, "prices": 12 + 12 + 20, "fx_rates": 20, "income": 4}
    latest = conn.execute("SELECT month FROM prices WHERE instrument='ACME' AND is_latest=1").fetchall()
    assert [r[0] for r in latest] == [LAST]


def test_check_cell_mismatch_stops_and_keeps_old_data(tmp_path, sample_path, sample_mapping):
    c, _ = _import(tmp_path, sample_path, sample_mapping)
    before = c.execute("SELECT count(*) FROM snapshots").fetchone()[0]
    wb = openpyxl.load_workbook(sample_path)
    wb["Overview"]["B8"] = 1.0
    wb.save(sample_path)
    with pytest.raises(ImportFailed, match="Check 'Overview'!B8"):
        import_workbook(sample_path, sample_mapping, c)
    assert c.execute("SELECT count(*) FROM snapshots").fetchone()[0] == before


def test_mapping_total_column_twice_is_caught(tmp_path, sample_path, sample_mapping):
    m = copy.deepcopy(sample_mapping)
    src = next(s for s in m["sources"] if s["name"] == "Harbor 2024")
    src["columns"]["F"] = {"account": "Harbor Savings", "group": "Cash (local)", "currency": "USD"}
    with pytest.raises(ImportFailed, match="appears twice"):
        _import(tmp_path, sample_path, m)


def test_error_in_mapped_cell_is_fatal(tmp_path, sample_path, sample_mapping):
    wb = openpyxl.load_workbook(sample_path)
    wb["Local"]["B9"] = "#REF!"
    wb.save(sample_path)
    with pytest.raises(ImportFailed, match=r"'Local'!B9 is a spreadsheet error \(#REF!\)"):
        _import(tmp_path, sample_path, sample_mapping)


def test_error_in_unmapped_column_is_ignored(conn):
    # The sample's Prices!H column is all #NAME? and is not mapped.
    assert conn.execute("SELECT count(*) FROM prices").fetchone()[0] > 0


def test_formula_without_saved_value(tmp_path, sample_path, sample_mapping):
    wb = openpyxl.load_workbook(sample_path)
    wb["Local"]["B10"] = "=B9+100"  # openpyxl saves no cached value
    wb.save(sample_path)
    with pytest.raises(ImportFailed, match="formula with no saved value"):
        _import(tmp_path, sample_path, sample_mapping)


def test_missing_month_is_caught(tmp_path, sample_path, sample_mapping):
    # Drop the 2024 Harbor block entirely for one month by blanking every source's row for 2024-08.
    wb = openpyxl.load_workbook(sample_path)
    lo, ab = wb["Local"], wb["Abroad"]
    for col in ("B", "D", "K", "O"):
        lo[f"{col}10"] = None
    ab["B10"] = None
    wb.save(sample_path)
    m = copy.deepcopy(sample_mapping)
    m["checks"] = []
    with pytest.raises(ImportFailed, match="not continuous: no snapshot values for 2024-08"):
        _import(tmp_path, sample_path, m)


def test_ambiguous_header_text(tmp_path, sample_path, sample_mapping):
    m = copy.deepcopy(sample_mapping)
    src = next(s for s in m["sources"] if s["name"] == "Harbor 2024")
    src["header"].pop("in")
    src["columns"] = {"Value": {"account": "X", "currency": "USD"}}
    with pytest.raises(ImportFailed, match="appears 4 times; use a column letter"):
        _import(tmp_path, sample_path, m)


def test_mapping_validation():
    with pytest.raises(mapping.MappingError, match="base_currency"):
        mapping.validate({"sources": []})
    with pytest.raises(mapping.MappingError, match="missing currency"):
        mapping.validate({"base_currency": "EUR", "sources": [
            {"sheet": "S", "target": "snapshots", "header": {"row": 1}, "month_column": "A",
             "columns": {"B": {"account": "x"}}}]})
    with pytest.raises(mapping.MappingError, match="must target 'snapshots'"):
        mapping.validate({"base_currency": "EUR", "sources": [
            {"sheet": "S", "target": "prices", "header": {"row": 1}, "month_column": "A",
             "columns": {"B": {"instrument": "x", "currency": "EUR"}}}]})


def test_csv_long_layout(tmp_path):
    p = tmp_path / "simple.csv"
    p.write_text("Month,Account,Value,Currency\n2025-01,Main,100,EUR\n2025-02,Main,110,EUR\n"
                 "2025-03,Main,125.5,EUR\n")
    m = mapping.validate({"base_currency": "EUR", "sources": [
        {"sheet": "simple", "target": "snapshots", "layout": "long", "header": {"row": 1},
         "fields": {"month": "Month", "account": "Account", "value": "Value", "currency": "Currency"}}]})
    c, res = _import(tmp_path, p, m)
    assert res.months == ("2025-01", "2025-03")
    assert c.execute("SELECT value FROM snapshots WHERE month='2025-03'").fetchone()[0] == 125.5


def test_sum_columns_into_one_account_and_month_window(tmp_path, sample_path, sample_mapping):
    m = copy.deepcopy(sample_mapping)
    m["checks"] = []
    src = next(s for s in m["sources"] if s["name"] == "Harbor 2025")
    src["sum"] = True
    src["columns"] = {
        "B": {"account": "Harbor", "group": "Cash (local)", "currency": "USD"},
        "D": {"account": "Harbor", "group": "Cash (local)", "currency": "USD"},
        "F": {"account": "Harbor", "group": "Cash (local)", "currency": "USD", "from_month": "2025-07"},
    }
    m = mapping.validate(m)
    c, _ = _import(tmp_path, sample_path, m)
    get = lambda month: c.execute(
        "SELECT value, cell FROM snapshots WHERE account='Harbor' AND month=?", (month,)).fetchone()
    from umbra.samples import ACCOUNTS
    hs, hf, hb = (ACCOUNTS[n][3] for n in ("Harbor Savings", "Harbor Flex", "Harbor Bonds"))
    assert get("2025-06")[0] == pytest.approx(hs("2025-06") + hf("2025-06"))
    assert get("2025-07")[0] == pytest.approx(hs("2025-07") + hf("2025-07") + hb("2025-07"))
    assert get("2025-07")[1] == "'Local'!B27+D27+F27"


def test_bad_month_window_rejected(sample_mapping):
    m = copy.deepcopy(sample_mapping)
    m["sources"][0]["columns"]["B"]["from_month"] = "soon"
    with pytest.raises(mapping.MappingError, match="'from_month' must be a month"):
        mapping.validate(m)


def test_on_error_skip_and_future_rows(tmp_path, sample_path, sample_mapping):
    import datetime as dt
    wb = openpyxl.load_workbook(sample_path)
    wb["FX"]["B10"] = "#N/A"
    wb.save(sample_path)
    m = copy.deepcopy(sample_mapping)
    m["checks"] = []
    fx = next(s for s in m["sources"] if s["target"] == "fx_rates")
    fx["on_error"] = "skip"
    c = db.connect(tmp_path / "t.db")
    res = import_workbook(sample_path, m, c, today=dt.date(2025, 6, 15))
    assert c.execute("SELECT max(month) FROM snapshots").fetchone()[0] == "2025-06"
    assert c.execute("SELECT count(*) FROM fx_rates").fetchone()[0] == 14 - 1
    assert any("skipped 1 cells with spreadsheet errors" in w for w in res.warnings)
    assert any("ignored 6 rows dated after 2025-06" in w for w in res.warnings)


def test_top_level_on_error_is_the_default_for_sources():
    m = mapping.validate({"base_currency": "EUR", "on_error": "skip", "sources": [
        {"sheet": "S", "target": "snapshots", "header": {"row": 1}, "month_column": "A",
         "columns": {"B": {"account": "x", "currency": "EUR"}}},
        {"sheet": "S", "target": "snapshots", "header": {"row": 1}, "month_column": "A", "on_error": "stop",
         "columns": {"C": {"account": "y", "currency": "EUR"}}}]})
    assert [s["on_error"] for s in m["sources"]] == ["skip", "stop"]
