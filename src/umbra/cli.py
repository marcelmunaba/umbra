"""Command-line entry point: umbra init, import, chat, ask, doctor and helpers."""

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


def missing_rates(conn) -> list[tuple[str, str, str]]:
    """(month, from, to) for every month with a non-base-currency value but no rate to the base."""
    from .tools import ToolError, convert

    base = dbmod.get_meta(conn, "base_currency", "EUR")
    need = conn.execute("SELECT DISTINCT month, currency FROM snapshots WHERE currency != ? "
                        "ORDER BY month, currency", (base,)).fetchall()
    out = []
    for r in need:
        try:
            convert(conn, 1.0, r["currency"], base, r["month"])
        except ToolError:
            out.append((r["month"], r["currency"], base))
    return out


def cmd_rates_template(a: argparse.Namespace) -> int:
    import csv

    out = Path(a.out).expanduser()
    if out.exists() and not a.force:
        print(f"{out} already exists. Use --force to overwrite it.", file=sys.stderr)
        return 1
    conn = dbmod.connect(a.db, read_only=True)
    rows = missing_rates(conn)
    if not rows:
        print("Every month already has the rates it needs. Nothing to fill in.")
        return 0
    out.parent.mkdir(parents=True, exist_ok=True)
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["month", "from", "to", "rate"])
        for month, frm, to in rows:
            w.writerow([month, frm, to, ""])
    print(f"Wrote {len(rows)} missing rates to {out}. Fill in the rate column "
          f"(1 {rows[0][1]} in {rows[0][2]}) and run 'umbra import' again. Blank rows are ignored.")
    return 0


def _print_answer(ans, show_sources: bool = True) -> None:
    print(ans.text or "(no answer)")
    if show_sources and ans.calls:
        dim = "\033[2m" if sys.stdout.isatty() else ""
        reset = "\033[0m" if dim else ""
        print(f"{dim}  from: " + "; ".join(c.label() for c in ans.calls) + reset)


def _stream(bot, question: str) -> None:
    """Ask, printing the reply token by token and each tool lookup as it happens."""
    tty = sys.stdout.isatty()
    dim, reset = ("\033[2m", "\033[0m") if tty else ("", "")
    state = {"text": False}

    def on_token(t: str) -> None:
        if not state["text"]:
            t = t.lstrip()
            if not t:
                return
            state["text"] = True
        print(t, end="", flush=True)

    def on_tool(call) -> None:
        if state["text"]:          # the model wrote something before calling a tool
            print()
            state["text"] = False
        print(f"{dim}  · {call.label()}{reset}", flush=True)

    ans = bot.ask(question, on_token=on_token, on_tool=on_tool)
    if not ans.text:
        print("(no answer)", end="")
    print()


def _assistant(a: argparse.Namespace):
    from .assistant import Assistant
    from .llm import load_config

    cfg = load_config()
    if getattr(a, "model", None):
        cfg.model = a.model
    if getattr(a, "mode", None):
        cfg.mode = a.mode
    return Assistant(dbmod.connect(a.db, read_only=True), cfg)


def cmd_ask(a: argparse.Namespace) -> int:
    from .llm import LLMError

    try:
        _stream(_assistant(a), " ".join(a.question))
    except LLMError as e:
        print(e, file=sys.stderr)
        return 2
    return 0


def cmd_chat(a: argparse.Namespace) -> int:
    from .llm import LLMError

    try:
        bot = _assistant(a)
    except LLMError as e:
        print(e, file=sys.stderr)
        return 2
    print(f"umbra · {bot.model} · {bot.cfg.mode} mode · offline. Ask about your tracker. "
          "/reset clears the conversation, /quit exits.")
    while True:
        try:
            q = input("\nyou › ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            return 0
        if not q:
            continue
        if q in ("/quit", "/exit", "/q"):
            return 0
        if q == "/reset":
            bot.reset()
            print("Conversation cleared.")
            continue
        try:
            print()
            _stream(bot, q)
        except LLMError as e:
            print(e, file=sys.stderr)


def cmd_doctor(a: argparse.Namespace) -> int:
    import tempfile
    import time

    from .assistant import Assistant
    from .evals import questions
    from .llm import LLMError, Ollama, load_config
    from .samples import build_sample

    ok = lambda m: print(f"  ✓ {m}")
    bad = lambda m: print(f"  ✗ {m}")
    cfg = load_config()
    if a.model:
        cfg.model = a.model
    if a.mode:
        cfg.mode = a.mode
    print("Checking setup")
    try:
        client = Ollama(cfg)
        model = client.resolve_model()
        ok(f"Ollama reachable at {cfg.host}, model {model}")
        caps = client.capabilities(model)
    except LLMError as e:
        bad(str(e))
        return 2
    if "tools" in caps:
        ok("model supports tool calling")
    else:
        bad("model does not list tool calling; use 'mode: stuffed' in ~/.umbra/config.yaml")
        cfg.mode = "stuffed"
    if dbmod.default_db_path().exists() or a.db:
        ok("your portfolio database exists")
    else:
        print("  · no portfolio imported yet (run 'umbra import')")
    if a.quick:
        return 0

    mapping_path = Path(__file__).resolve().parents[2] / "samples" / "sample_mapping.yaml"
    print(f"\nRunning the 10 test questions on the sample workbook ({cfg.mode} mode)")
    with tempfile.TemporaryDirectory() as tmp:
        wb = build_sample(Path(tmp) / "sample.xlsx")
        conn = dbmod.connect(Path(tmp) / "sample.db")
        import_workbook(wb, mappingmod.load(mapping_path), conn)
        passed = 0
        for i, q in enumerate(questions(), 1):
            bot = Assistant(conn, cfg, client)  # fresh conversation per question
            t0 = time.time()
            try:
                ans = bot.ask(q.text)
            except LLMError as e:
                bad(f"{i}. {q.text}  ({e})")
                continue
            good = q.check(ans.text)
            passed += good
            (ok if good else bad)(f"{i}. {q.text}  [{time.time() - t0:.0f}s]")
            if not good or a.verbose:
                print(f"      expected: {q.expect}")
                print("      answer:   " + ans.text.replace("\n", "\n                "))
                print("      tools:    " + ("; ".join(c.label() for c in ans.calls) or "none"))
    verdict = "PASS" if passed >= 8 else "FAIL"
    print(f"\n{passed}/10 correct — {verdict} (needs 8)")
    return 0 if passed >= 8 else 1


def cmd_init(a: argparse.Namespace) -> int:
    import time

    from . import draft as dr
    from .scan import scan

    wb_path = Path(a.workbook).expanduser()
    if not wb_path.exists():
        print(f"No such file: {wb_path}", file=sys.stderr)
        return 2
    ask = sys.stdin.isatty() and not a.yes
    t0 = time.time()
    print(f"Reading {wb_path.name} …", flush=True)
    scanned = scan(wb_path)
    try:
        d = dr.build(wb_path, base=a.base, total=a.total, scanned=scanned)
    except ValueError as e:
        print(e, file=sys.stderr)
        return 2

    # Which number is the total? Ask when the workbook has more than one candidate.
    if d.total_options and not a.total and len(d.total_options) > 1 and ask:
        opts = d.total_options[:4]
        print("\nYour workbook has several totals. Which one is your overall total?\n"
              "umbra will count exactly the accounts that add up to it. Pick one.")
        for i, o in enumerate(opts, 1):
            print(f"  {i}. {o}")
        while True:
            pick = input(f"Number 1-{len(opts)} [1]: ").strip() or "1"
            if pick.isdigit() and 1 <= int(pick) <= len(opts):
                break
            print(f"  Please type one number from 1 to {len(opts)}.")
        if pick != "1":
            o = opts[int(pick) - 1]
            d = dr.build(wb_path, base=a.base, total=f"{o.sheet}!{o.column}", scanned=scanned)

    if a.classify == "llm":
        from .llm import LLMError, Ollama, load_config

        cfg = load_config()
        if a.model:
            cfg.model = a.model
        try:
            client = Ollama(cfg)
            model = client.resolve_model()
            print(f"Asking {model} to name the {len({s.account for s in d.slots})} accounts …", flush=True)
            trial = dr.relabel_and_try(d, client, model, log=lambda m: print(f"  {m}"))
        except LLMError as e:
            print(f"{e}\nFalling back to header-based labels (--classify none).", file=sys.stderr)
            trial = dr.try_import(d)
    else:
        trial = dr.try_import(d)

    print(f"\nDrafted in {time.time() - t0:.0f}s. Base currency {d.base}; labels: {d.classify}.")
    for n in d.notes:
        print(f"  note: {n}")
    accounts: dict = {}
    for s in d.slots:
        e = accounts.setdefault((s.account, s.currency), [s.group, s.months[0], s.months[-1], 0])
        e[1], e[2], e[3] = min(e[1], s.months[0]), max(e[2], s.months[-1]), e[3] + 1
    print(f"\n{len(accounts)} accounts:")
    for (acct, ccy), (group, first, last, n) in sorted(accounts.items(), key=lambda x: (x[1][0], x[0])):
        print(f"  {acct[:44]:44} {ccy}  {group[:18]:18} {first}..{last}")

    if not trial.ok:
        print("\nThe draft does not import yet:", file=sys.stderr)
        for p_ in trial.problems[:10]:
            print(f"  {p_}", file=sys.stderr)
    else:
        print(f"\nTrial import: {trial.summary}")
        if trial.months_checked:
            same = trial.months_checked - len(trial.mismatches)
            print(f"Matches the workbook's total in {same} of {trial.months_checked} months"
                  + (f" ({trial.unconvertible} more had no exchange rate)" if trial.unconvertible else "") + ".")
            for x in trial.mismatches[:6]:
                print(f"  differs {x}")
            if len(trial.mismatches) > 6:
                print(f"  … and {len(trial.mismatches) - 6} more")
            if trial.mismatches:
                print("  Differences can come from the workbook itself (e.g. a rate cell pointing at the wrong "
                      "month); compare a few by hand.")
        elif d.check:
            print(f"The latest total matches '{d.check['sheet']}'!{d.check['cell']}; added as a check.")
        else:
            print("No total in the workbook to compare with: check a few accounts by hand.")

    out = Path(a.out).expanduser() if a.out else dbmod.data_dir() / "mapping.yaml"
    if out.exists() and not a.force:
        out = out.with_name("mapping.draft.yaml")
    if ask and input(f"\nWrite the mapping to {out}? [Y/n] ").strip().lower() in ("n", "no"):
        print("Nothing written.")
        return 1
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(dr.to_yaml(d), encoding="utf-8")
    print(f"Wrote {out}")
    if out.name == "mapping.draft.yaml":
        print(f"(your existing mapping.yaml was kept; use --force to replace it)")
    elif trial.ok:
        print(f"Next: umbra import \"{wb_path}\"")
    return 0 if trial.ok else 1


def cmd_serve(a: argparse.Namespace) -> int:
    from .server import serve

    serve(port=a.port, db_path=Path(a.db) if a.db else None, mapping=Path(a.mapping) if a.mapping else None,
          model=a.model, open_browser=not a.no_browser)
    return 0


def cmd_sample(a: argparse.Namespace) -> int:
    from .samples import build_long_sample, build_sample, build_single_total_sample

    folder = Path(a.folder)
    for p in (build_sample(folder / "sample_tracker.xlsx"),
              build_single_total_sample(folder / "single_total_tracker.xlsx"),
              build_long_sample(folder / "long_tracker.xlsx")):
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

    for name, helptext in (("chat", "chat with your tracker"), ("ask", "ask one question")):
        p = sub.add_parser(name, help=helptext)
        if name == "ask":
            p.add_argument("question", nargs="+")
        p.add_argument("--model", help="Ollama model (default: config.yaml or first installed)")
        p.add_argument("--mode", choices=["tools", "stuffed"])
        p.set_defaults(func=cmd_ask if name == "ask" else cmd_chat)

    p = sub.add_parser("doctor", help="check Ollama and the model, then run the 10 test questions")
    p.add_argument("--model")
    p.add_argument("--mode", choices=["tools", "stuffed"])
    p.add_argument("--quick", action="store_true", help="only check the setup")
    p.add_argument("--verbose", "-v", action="store_true", help="show every answer")
    p.set_defaults(func=cmd_doctor)

    p = sub.add_parser("rates-template", help="write a rates.csv listing the exchange rates still missing")
    p.add_argument("--out", default=str(dbmod.data_dir() / "rates.csv"))
    p.add_argument("--force", action="store_true", help="overwrite an existing file")
    p.set_defaults(func=cmd_rates_template)

    p = sub.add_parser("init", help="draft a mapping.yaml for your workbook")
    p.add_argument("workbook")
    p.add_argument("--classify", choices=["llm", "none"], default="llm",
                   help="llm: the local model names accounts and groups (default; falls back to none if "
                        "Ollama isn't running); none: names from headers, no model")
    p.add_argument("--total", help="the column holding your total, e.g. 'Summary!B' (default: found from formulas)")
    p.add_argument("--base", help="base currency, e.g. EUR (default: from the total's format)")
    p.add_argument("--out", help="where to write (default ~/.umbra/mapping.yaml, or mapping.draft.yaml next "
                                 "to it if that exists)")
    p.add_argument("--force", action="store_true", help="replace an existing mapping.yaml")
    p.add_argument("--yes", "-y", action="store_true", help="don't ask; take the defaults")
    p.add_argument("--model", help="Ollama model for --classify llm")
    p.set_defaults(func=cmd_init)

    p = sub.add_parser("serve", help="open the dashboard and chat in your browser (local only)")
    p.add_argument("--port", type=int, default=8765)
    p.add_argument("--mapping", "-m", help="mapping used by the Re-import button (default: the one last imported)")
    p.add_argument("--model", help="Ollama model (default: config.yaml or first installed)")
    p.add_argument("--no-browser", action="store_true", help="don't open a browser window")
    p.set_defaults(func=cmd_serve)

    p = sub.add_parser("sample", help="write the three synthetic sample workbooks")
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
