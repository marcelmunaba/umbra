import copy

import openpyxl
import pytest

from umbra import db
from umbra.importer import import_workbook
from umbra.samples import MONTHS, total_eur, usd_eur
from umbra.tools import get_total


def _no_fx_source(m: dict, tmp_path) -> dict:
    m = copy.deepcopy(m)
    m["sources"] = [s for s in m["sources"] if s["target"] != "fx_rates"]
    m["dir"] = str(tmp_path)  # where rates.csv is looked for
    return m


def test_rates_sheet_is_found_without_a_mapping(tmp_path, sample_path, sample_mapping):
    # The sample's "FX" sheet (Date | USD/EUR | EUR/USD) is picked up automatically.
    c = db.connect(tmp_path / "a.db")
    import_workbook(sample_path, _no_fx_source(sample_mapping, tmp_path), c)
    r = get_total(c, month="2025-06")
    assert r["total"] == pytest.approx(total_eur("2025-06"), abs=0.01)
    assert r["rates_used"][0]["source"] == "sheet 'FX'"


def test_rates_csv_fills_missing_months(tmp_path, sample_path, sample_mapping):
    wb = openpyxl.load_workbook(sample_path)
    del wb["FX"]
    wb.save(sample_path)
    (tmp_path / "rates.csv").write_text(
        "month,from,to,rate\n" + "".join(f"{m},USD,EUR,{usd_eur(m)}\n" for m in MONTHS))
    c = db.connect(tmp_path / "b.db")
    import_workbook(sample_path, _no_fx_source(sample_mapping, tmp_path), c)
    r = get_total(c, month="2024-08")
    assert r["total"] == pytest.approx(total_eur("2024-08"), abs=0.01)
    assert r["rates_used"][0]["source"] == "file 'rates.csv'"
