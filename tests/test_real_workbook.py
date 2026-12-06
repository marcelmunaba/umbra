"""Optional check against your own tracker. Skipped unless both variables are set:

    UMBRA_REAL_WORKBOOK=/path/to/tracker.xlsx UMBRA_REAL_MAPPING=~/.umbra/mapping.yaml uv run pytest

Nothing from the real workbook is stored in the repo; the database goes to a temp folder.
"""

import os
from pathlib import Path

import pytest

from umbra import db, mapping
from umbra.importer import import_workbook
from umbra.tools import get_total

WB = os.environ.get("UMBRA_REAL_WORKBOOK")
MAP = os.environ.get("UMBRA_REAL_MAPPING")

pytestmark = pytest.mark.skipif(not (WB and MAP), reason="UMBRA_REAL_WORKBOOK/UMBRA_REAL_MAPPING not set")


def test_real_workbook_imports_and_checks_pass(tmp_path):
    m = mapping.load(Path(MAP).expanduser())
    assert m["checks"], "add at least one check cell to the real mapping"
    c = db.connect(tmp_path / "real.db")
    res = import_workbook(Path(WB).expanduser(), m, c)
    assert res.checks  # every check cell matched, or import_workbook would have raised
    assert "error" not in get_total(c)
