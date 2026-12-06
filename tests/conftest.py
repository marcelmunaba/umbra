from pathlib import Path

import pytest

from umbra import db, mapping
from umbra.importer import import_workbook
from umbra.samples import build_sample

ROOT = Path(__file__).resolve().parents[1]
SAMPLE_MAPPING = ROOT / "samples" / "sample_mapping.yaml"


@pytest.fixture
def sample_path(tmp_path):
    return build_sample(tmp_path / "sample_tracker.xlsx")


@pytest.fixture
def sample_mapping():
    return mapping.load(SAMPLE_MAPPING)


@pytest.fixture
def conn(tmp_path, sample_path, sample_mapping):
    c = db.connect(tmp_path / "portfolio.db")
    import_workbook(sample_path, sample_mapping, c)
    return c
