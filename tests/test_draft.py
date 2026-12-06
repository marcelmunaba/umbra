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
