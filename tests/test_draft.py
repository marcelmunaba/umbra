import yaml

from umbra.cli import main
from umbra.draft import build, try_import
from umbra.samples import SINGLE_MONTHS, build_long_sample, build_single_total_sample

TODAY = "2026-12-06"


def test_traced_draft_matches_the_total_every_month(tmp_path):
    d = build(build_single_total_sample(tmp_path / "single.xlsx"), today=TODAY)
    assert d.total == ("Summary", "B")
    t = try_import(d, today=TODAY)
    assert t.ok and t.months_checked == len(SINGLE_MONTHS) and not t.mismatches
    got = {s.account: (s.currency, s.col.share) for s in d.slots}
    # the sub-total is not counted, the USD account is converted, the joint one is halved
    assert got == {"Girokonto": ("EUR", 1.0), "Tagesgeld": ("EUR", 1.0), "Broker": ("USD", 1.0),
                   "Joint Savings": ("EUR", 0.5)}


def test_init_writes_a_mapping_that_imports_with_a_check(tmp_path, monkeypatch):
    monkeypatch.setenv("UMBRA_HOME", str(tmp_path))
    wb = build_long_sample(tmp_path / "tracker.xlsx")
    assert main(["init", str(wb), "--yes", "--classify", "none"]) == 0
    m = yaml.safe_load((tmp_path / "mapping.yaml").read_text())
    assert m["checks"] and m["base_currency"] == "EUR"
    assert main(["--db", str(tmp_path / "p.db"), "import", str(wb)]) == 0


def test_broker_block_splits_by_kind_and_keeps_holdings(tmp_path):
    """A broker block with ETFs, cash and a coin side by side, labelled above, plus single stocks kept
    in a list elsewhere that only its Total adds (synthetic)."""
    import datetime as dt

    import openpyxl

    from umbra.samples import _save_with_values

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Broker"
    ws["A1"], ws["B1"] = "Acme Broker", "World Index EUR"
    ws["B2"], ws["D2"], ws["F2"] = "Europe Index EUR", "Cash", "Crypto"
    for c, h in zip("ABCDEFGH", ["Date", "ETFs", "+/-", "Cash", "+/-", "BTC", "+/-", "Total"]):
        ws[f"{c}3"] = h
    ws["K2"], ws["K3"], ws["L3"] = "Aktien", "Ticker", "Value"
    s = wb.create_sheet("Summary")
    s["A1"], s["B1"] = "Month", "Total"
    values = {}
    for i in range(6):
        r = 4 + i
        ws[f"A{r}"] = s[f"A{2 + i}"] = dt.datetime(2025, 1 + i, 1)
        ws[f"B{r}"], ws[f"D{r}"], ws[f"F{r}"] = 1000.0 + 10 * i, 200.0, 50.0
        ws[f"K{r}"], ws[f"L{r}"] = "ACME", 300.0   # that month's stock list, outside the block
        ws[f"H{r}"] = f"=B{r}+D{r}+F{r}+L{r}"
        values["Broker", f"H{r}"] = values["Summary", f"B{2 + i}"] = 1000.0 + 10 * i + 200 + 50 + 300
        s[f"B{2 + i}"] = f"=Broker!H{r}"
    path = tmp_path / "broker.xlsx"
    _save_with_values(wb, path, values)

    d = build(path, base="EUR", total="Summary!B", today=TODAY)
    t = try_import(d, today=TODAY)
    assert t.ok and t.months_checked == 6 and not t.mismatches
    got = {(s.account, s.group) for s in d.slots}
    assert got == {("Acme Broker ETFs", "ETFs"), ("Acme Broker Cash", "Cash"), ("Acme Broker Crypto", "Crypto"),
                   ("Acme Broker Stocks", "Stocks")}
    stocks = t.conn.execute("SELECT value FROM snapshots WHERE account = 'Acme Broker Stocks' "
                            "AND month = '2025-06'").fetchone()[0]
    assert abs(stocks - 300) < 0.01
    note = t.conn.execute("SELECT value FROM meta WHERE key = 'position_notes'").fetchone()[0]
    assert "World Index EUR; Europe Index EUR" in note
