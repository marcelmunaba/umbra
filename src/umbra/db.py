"""The canonical data model, stored in a local SQLite file."""

from __future__ import annotations

import os
import sqlite3
from pathlib import Path

SCHEMA = """
CREATE TABLE IF NOT EXISTS snapshots (
    month       TEXT NOT NULL,
    account     TEXT NOT NULL,
    group_name  TEXT,
    value       REAL NOT NULL,
    currency    TEXT NOT NULL,
    share       REAL NOT NULL DEFAULT 1.0,
    source      TEXT,
    cell        TEXT,
    PRIMARY KEY (month, account)
);
CREATE TABLE IF NOT EXISTS positions (
    month     TEXT NOT NULL,
    account   TEXT NOT NULL,
    asset     TEXT NOT NULL,
    quantity  REAL,
    value     REAL,
    currency  TEXT NOT NULL,
    source    TEXT,
    cell      TEXT,
    PRIMARY KEY (month, account, asset)
);
CREATE TABLE IF NOT EXISTS prices (
    month       TEXT NOT NULL,
    instrument  TEXT NOT NULL,
    price       REAL NOT NULL,
    currency    TEXT NOT NULL,
    is_latest   INTEGER NOT NULL DEFAULT 0,
    source      TEXT,
    cell        TEXT,
    PRIMARY KEY (month, instrument)
);
CREATE TABLE IF NOT EXISTS fx_rates (
    month     TEXT NOT NULL,
    from_ccy  TEXT NOT NULL,
    to_ccy    TEXT NOT NULL,
    rate      REAL NOT NULL,   -- units of to_ccy per 1 from_ccy
    source    TEXT,
    cell      TEXT,
    PRIMARY KEY (month, from_ccy, to_ccy)
);
CREATE TABLE IF NOT EXISTS income (
    name           TEXT NOT NULL,
    account        TEXT,
    annual_amount  REAL NOT NULL,
    currency       TEXT NOT NULL,
    source         TEXT,
    cell           TEXT
);
CREATE TABLE IF NOT EXISTS gaps (     -- snapshot cells skipped because of spreadsheet errors
    month    TEXT NOT NULL,
    account  TEXT NOT NULL,
    source   TEXT,
    cell     TEXT
);
CREATE TABLE IF NOT EXISTS meta (
    key    TEXT PRIMARY KEY,
    value  TEXT
);
"""

TABLES = ("snapshots", "positions", "prices", "fx_rates", "income", "gaps")


def data_dir() -> Path:
    """Default data folder, outside common cloud-sync folders. Override with UMBRA_HOME."""
    return Path(os.environ.get("UMBRA_HOME", Path.home() / ".umbra"))


def default_db_path() -> Path:
    return data_dir() / "portfolio.db"


def connect(path: str | os.PathLike | None = None, *, read_only: bool = False,
            any_thread: bool = False) -> sqlite3.Connection:
    p = Path(path) if path else default_db_path()
    if read_only:
        if not p.exists():
            raise FileNotFoundError(f"No database at {p}. Run 'umbra import' first.")
        conn = sqlite3.connect(f"file:{p}?mode=ro", uri=True, check_same_thread=not any_thread)
    else:
        p.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(p, check_same_thread=not any_thread)
        conn.executescript(SCHEMA)
    conn.row_factory = sqlite3.Row
    return conn


def get_meta(conn: sqlite3.Connection, key: str, default: str | None = None) -> str | None:
    row = conn.execute("SELECT value FROM meta WHERE key = ?", (key,)).fetchone()
    return row["value"] if row else default
