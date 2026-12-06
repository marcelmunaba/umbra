"""Command-line entry point: `umbra import`, `umbra tool`, `umbra describe`, `umbra sample`."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import db as dbmod
from . import mapping as mappingmod
from .importer import ImportFailed, import_workbook
from .tools import TOOLS, call_tool, describe


def _parse_kv(pairs: list[str]) -> dict:
    out = {}
    for p in pairs:
        if "=" not in p:
            raise SystemExit(f"Expected key=value, got {p!r}")
        k, v = p.split("=", 1)
        out[k] = v
    return out


def cmd_import(a: argparse.Namespace) -> int:
    try:
        m = mappingmod.load(a.mapping)
    except (mappingmod.MappingError, OSError) as e:
        print(f"Mapping problem: {e}", file=sys.stderr)
        return 2
    conn = dbmod.connect(a.db)
    try:
        res = import_workbook(a.workbook, m, conn)
    except ImportFailed as e:
        print(e, file=sys.stderr)
        print("Nothing was imported; the previous data is unchanged.", file=sys.stderr)
        return 1
    print(f"Imported {res.months[0]} to {res.months[1]}: "
          + ", ".join(f"{n} {t}" for t, n in res.counts.items() if n))
    for c in res.checks:
        print(f"  check ok: {c}")
    for w in res.warnings:
        print(f"  note: {w}")
    return 0


def cmd_tool(a: argparse.Namespace) -> int:
    conn = dbmod.connect(a.db, read_only=True)
    res = call_tool(conn, a.name, _parse_kv(a.args))
    print(json.dumps(res, indent=2, ensure_ascii=False))
    return 1 if "error" in res else 0


def cmd_describe(a: argparse.Namespace) -> int:
    conn = dbmod.connect(a.db, read_only=True)
    print(json.dumps(describe(conn), indent=2, ensure_ascii=False))
    return 0


def cmd_sample(a: argparse.Namespace) -> int:
    from .samples import build_sample

    p = build_sample(Path(a.folder) / "sample_tracker.xlsx")
    print(f"Wrote {p}")
    return 0


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(prog="umbra", description=__doc__)
    ap.add_argument("--db", help=f"database path (default {dbmod.default_db_path()})")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("import", help="read a workbook into the local database")
    p.add_argument("workbook")
    p.add_argument("--mapping", "-m", default=str(dbmod.data_dir() / "mapping.yaml"))
    p.set_defaults(func=cmd_import)

    p = sub.add_parser("tool", help="run one tool directly, e.g. umbra tool get_total month=2025-06")
    p.add_argument("name", choices=sorted(TOOLS))
    p.add_argument("args", nargs="*", help="key=value arguments")
    p.set_defaults(func=cmd_tool)

    p = sub.add_parser("describe", help="show accounts, groups and instruments found at import")
    p.set_defaults(func=cmd_describe)

    p = sub.add_parser("sample", help="write the synthetic sample workbook")
    p.add_argument("folder", nargs="?", default="samples")
    p.set_defaults(func=cmd_sample)

    a = ap.parse_args(argv)
    try:
        return a.func(a)
    except FileNotFoundError as e:
        print(e, file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
