"""`umbra serve`: a small local web page with a dashboard and the chat.

Standard library only. It listens on 127.0.0.1, answers only requests addressed to
localhost, and the page loads nothing from the internet.
"""

from __future__ import annotations

import json
import sqlite3
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from importlib import resources
from pathlib import Path

from . import db as dbmod
from .months import add_months
from .tools import ToolError, _total, convert


# --------------------------------------------------------------------------- dashboard data

def _value(conn, month: str, base: str, **kw) -> float | None:
    try:
        return _total(conn, month, base, kw.get("kind", "all"), kw.get("name"))[0]
    except ToolError:
        return None  # a rate or value is missing this month


def _change(conn, base: str, start: str | None, end: str, end_value: float | None) -> dict | None:
    if not start or end_value is None:
        return None
    a = _value(conn, start, base)
    if a is None:
        return None
    return {"from": start, "value": round(end_value - a, 2), "pct": round((end_value - a) / a * 100, 2) if a else None}


def dashboard(conn: sqlite3.Connection, year: str | None = None) -> dict:
    """Everything the page shows, as of the latest month, or as of the last month of `year` (charts limited
    to that year)."""
    meta = {r["key"]: r["value"] for r in conn.execute("SELECT key, value FROM meta")}
    base = meta.get("base_currency", "EUR")
    all_months = [r[0] for r in conn.execute("SELECT DISTINCT month FROM snapshots ORDER BY month")]
    if not all_months:
        return {"empty": True}
    years = sorted({m[:4] for m in all_months}, reverse=True)
    if year not in years:
        year = None
    months = [m for m in all_months if m[:4] == year] if year else all_months
    latest = months[-1]
    history = [{"month": m, "total": (round(v, 2) if (v := _value(conn, m, base)) is not None else None)}
               for m in months]
    total = history[-1]["total"]
    i = all_months.index(latest)
    prev = all_months[i - 1] if i else None
    months = all_months[: i + 1]  # for the year-start lookup below
    year_start = next((m for m in months if m >= f"{latest[:4]}-01"), None)
    year_start = add_months(year_start, -1) if year_start and add_months(year_start, -1) in months else year_start

    warnings = []
    accounts, groups, currencies = [], {}, {}
    rows = conn.execute("SELECT account, group_name, currency, value FROM snapshots WHERE month = ? "
                        "ORDER BY account", (latest,)).fetchall()
    prev_vals = {r["account"]: r for r in conn.execute(
        "SELECT account, currency, value FROM snapshots WHERE month = ?", (prev,)).fetchall()} if prev else {}
    for r in rows:
        try:
            v = convert(conn, r["value"], r["currency"], base, latest)
        except ToolError:
            v = None
            warnings.append(f"No {r['currency']}→{base} rate for {latest}: {r['account']} is left out of the "
                            "charts.")
        p = prev_vals.get(r["account"])
        pv = None
        if p is not None:
            try:
                pv = convert(conn, p["value"], p["currency"], base, prev)
            except ToolError:
                pass
        accounts.append({"account": r["account"], "group": r["group_name"] or "", "currency": r["currency"],
                         "native": round(r["value"], 2), "value": None if v is None else round(v, 2),
                         "change": None if v is None or pv is None else round(v - pv, 2)})
        if v is not None:
            g = r["group_name"] or "(no group)"
            groups[g] = groups.get(g, 0.0) + v
            c = currencies.setdefault(r["currency"], [0.0, 0.0])
            c[0] += r["value"]
            c[1] += v
    counted = sum(groups.values()) or 1.0
    notes = json.loads(meta.get("position_notes") or "{}")
    holdings: dict = {}
    for p in conn.execute("SELECT account, asset, value, currency FROM positions WHERE month = ? "
                          "ORDER BY account, value DESC", (latest,)):
        try:
            v = None if p["value"] is None else convert(conn, p["value"], p["currency"], base, latest)
        except ToolError:
            v = None
        holdings.setdefault(p["account"], []).append({
            "asset": p["asset"], "currency": p["currency"],
            "native": None if p["value"] is None else round(p["value"], 2),
            "value": None if v is None else round(v, 2), "note": notes.get(f"{p['account']}|{p['asset']}")})
    for a in accounts:
        if a["account"] in holdings:
            a["holdings"] = holdings[a["account"]]
    gaps = conn.execute("SELECT DISTINCT account FROM gaps WHERE month = ?", (latest,)).fetchall()
    if gaps:
        warnings.append(f"Spreadsheet errors in {latest} for {', '.join(g[0] for g in gaps)}: those values are "
                        "missing, so the total is too low.")
    missing = [h["month"] for h in history if h["total"] is None]
    if missing:
        warnings.append(f"{len(missing)} month(s) have no total because an exchange rate is missing "
                        f"(e.g. {missing[-1]}). Run 'umbra rates-template' to fill them.")
    return {
        "base": base, "latest": latest, "first": history[0]["month"], "year": year, "years": years,
        "workbook": meta.get("workbook"), "imported_at": meta.get("imported_at"),
        "can_reimport": bool(meta.get("workbook_path")),
        "total": total,
        "month_change": _change(conn, base, prev, latest, total),
        "ytd": _change(conn, base, year_start if year_start != latest else None, latest, total),
        "history": history,
        "groups": [{"name": k, "value": round(v, 2), "pct": round(v / counted * 100, 1)}
                   for k, v in sorted(groups.items(), key=lambda x: -x[1])],
        "currencies": [{"currency": k, "native": round(n, 2), "value": round(v, 2), "pct": round(v / counted * 100, 1)}
                       for k, (n, v) in sorted(currencies.items(), key=lambda x: -x[1][1])],
        "accounts": sorted(accounts, key=lambda a: -(a["value"] or 0)),
        "warnings": warnings,
    }


# --------------------------------------------------------------------------- server

class App:
    """State shared by requests: the database path, the chat, and a lock so one thing runs at a time."""

    def __init__(self, db_path: Path | None, mapping: Path | None = None, model: str | None = None):
        from .llm import load_config

        self.db_path = db_path or dbmod.default_db_path()
        self.mapping = mapping
        self.cfg = load_config()
        if model:
            self.cfg.model = model
        self.lock = threading.Lock()
        self.bot = None
        self.last_upload: Path | None = None

    def conn(self):
        return dbmod.connect(self.db_path, read_only=True)

    def assistant(self):
        from .assistant import Assistant

        if self.bot is None:
            self.bot = Assistant(dbmod.connect(self.db_path, read_only=True, any_thread=True), self.cfg)
        return self.bot

    def reimport(self) -> dict:
        from . import mapping as mappingmod
        from .importer import ImportFailed, import_workbook

        with self.conn() as c:
            path = dbmod.get_meta(c, "workbook_path")
            mdir = dbmod.get_meta(c, "mapping_dir")
        if not path:
            return {"ok": False, "lines": ["Import once with 'umbra import <workbook>' first."]}
        mpath = self.mapping or (Path(mdir) / "mapping.yaml" if mdir else dbmod.data_dir() / "mapping.yaml")
        try:
            m = mappingmod.load(mpath)
            conn = dbmod.connect(self.db_path)
            res = import_workbook(path, m, conn)
        except ImportFailed as e:
            return {"ok": False, "lines": [str(e), "Nothing was imported; the previous data is unchanged."]}
        except (mappingmod.MappingError, OSError) as e:
            return {"ok": False, "lines": [str(e)]}
        self.bot = None  # the chat should see the new data
        return {"ok": True, "lines": [f"Imported {res.months[0]} to {res.months[1]}."]
                + [f"check ok: {x}" for x in res.checks] + [f"note: {w}" for w in res.warnings]}


    # ---------------------------------------------------------------- uploads

    def save_upload(self, name: str, data: bytes) -> Path:
        name = Path(name).name
        if Path(name).suffix.lower() not in (".xlsx", ".xlsm"):
            raise ValueError("Upload an Excel workbook (.xlsx or .xlsm).")
        safe = "".join(ch if ch.isalnum() or ch in " ._-()" else "_" for ch in name).strip() or "tracker.xlsx"
        folder = dbmod.data_dir() / "workbooks"
        folder.mkdir(parents=True, exist_ok=True)
        path = folder / safe
        path.write_bytes(data)
        self.last_upload = path
        return path

    def mapping_path(self) -> Path:
        return self.mapping or dbmod.data_dir() / "mapping.yaml"

    def import_with_mapping(self, path: Path) -> dict:
        from . import mapping as mappingmod
        from .importer import ImportFailed, import_workbook

        try:
            res = import_workbook(path, mappingmod.load(self.mapping_path()), dbmod.connect(self.db_path))
        except ImportFailed as e:
            return {"ok": False, "lines": [str(e), "Nothing was imported; the previous data is unchanged."]}
        except (mappingmod.MappingError, OSError) as e:
            return {"ok": False, "lines": [str(e)]}
        self.bot = None
        return {"ok": True, "lines": [f"Imported {res.months[0]} to {res.months[1]}."]
                + [f"check ok: {x}" for x in res.checks] + [f"note: {w}" for w in res.warnings[:12]]}

    def draft_and_import(self, path: Path, total: str | None = None) -> dict:
        """Like `umbra init` then `umbra import`. An existing mapping is kept as a backup."""
        import datetime as dt

        from . import draft as dr
        from .llm import LLMError, Ollama

        try:
            d = dr.build(path, total=total)
        except (ValueError, OSError) as e:
            return {"ok": False, "lines": [str(e)]}
        try:
            client = Ollama(self.cfg)
            trial = dr.relabel_and_try(d, client, client.resolve_model())
        except LLMError:
            trial = dr.try_import(d)
        lines = [f"Drafted a mapping ({len({s.account for s in d.slots})} accounts, labels: {d.classify})."]
        lines += [f"note: {n}" for n in d.notes if not n.startswith("Other totals")]  # the page offers a picker
        if not trial.ok:
            return {"ok": False, "lines": lines + ["The draft does not import:"] + trial.problems[:8],
                    "totals": [_opt(o) for o in d.total_options[:4]], "total": _cur(d)}
        if trial.months_checked:
            lines.append(f"Matches the workbook's total in {trial.months_checked - len(trial.mismatches)} of "
                         f"{trial.months_checked} months.")
        mp = self.mapping_path()
        if mp.exists():
            backup = mp.with_name(f"mapping.backup-{dt.datetime.now():%Y%m%d-%H%M%S}.yaml")
            mp.rename(backup)
            lines.append(f"Your previous mapping was kept as {backup.name}.")
        mp.parent.mkdir(parents=True, exist_ok=True)
        mp.write_text(dr.to_yaml(d), encoding="utf-8")
        lines.append(f"Wrote {mp}.")
        res = self.import_with_mapping(path)
        return {**res, "lines": lines + res["lines"], "totals": [_opt(o) for o in d.total_options[:4]],
                "total": _cur(d)}


def _opt(o) -> dict:
    return {"id": f"{o.sheet}!{o.column}", "label": str(o)}


def _cur(d) -> str | None:
    return f"{d.total[0]}!{d.total[1]}" if d.total else None


def _handler(app: App, port: int):
    # Read once, so a running server always serves the page that matches its own code.
    page = resources.files("umbra").joinpath("web/index.html").read_bytes()
    allowed_hosts = {f"localhost:{port}", f"127.0.0.1:{port}"}

    class Handler(BaseHTTPRequestHandler):
        def log_message(self, *args):  # keep the terminal quiet
            pass

        def _send(self, code: int, body: bytes, ctype: str) -> None:
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(body)

        def _json(self, obj, code: int = 200) -> None:
            self._send(code, json.dumps(obj, ensure_ascii=False).encode(), "application/json")

        def _guard(self, post: bool = False) -> bool:
            # Refuse other hosts (DNS rebinding) and cross-site POSTs (they can't set this header).
            if self.headers.get("Host") not in allowed_hosts or (post and self.headers.get("X-Umbra") != "1"):
                self._send(403, b"forbidden", "text/plain")
                return False
            return True

        def _upload(self) -> None:
            from urllib.parse import unquote

            n = int(self.headers.get("Content-Length") or 0)
            if not 0 < n <= 100 * 1024 * 1024:
                self._json({"ok": False, "lines": ["The file is empty or larger than 100 MB."]})
                return
            data = self.rfile.read(n)
            mode = self.headers.get("X-Mode", "auto")
            with app.lock:
                try:
                    path = app.save_upload(unquote(self.headers.get("X-Filename", "tracker.xlsx")), data)
                except ValueError as e:
                    self._json({"ok": False, "lines": [str(e)]})
                    return
                try:
                    if mode == "import" or (mode == "auto" and app.mapping_path().exists()):
                        res = app.import_with_mapping(path)
                        res["can_draft"] = not res["ok"]
                    else:
                        res = app.draft_and_import(path)
                except Exception as e:  # a broken or unusual file must not kill the request
                    res = {"ok": False, "lines": [f"Could not read {path.name}: {e}"]}
            self._json(res)

        def _body(self) -> dict:
            n = int(self.headers.get("Content-Length") or 0)
            try:
                return json.loads(self.rfile.read(n) or b"{}")
            except json.JSONDecodeError:
                return {}

        def do_GET(self):
            if not self._guard():
                return
            if self.path in ("/", "/index.html"):
                self._send(200, page, "text/html; charset=utf-8")
            elif self.path == "/api/status":
                self._json({"has_mapping": app.mapping_path().exists()})
            elif self.path.split("?")[0] == "/api/dashboard":
                from urllib.parse import parse_qs, urlsplit

                year = (parse_qs(urlsplit(self.path).query).get("year") or [None])[0]
                try:
                    with app.conn() as c:
                        self._json(dashboard(c, year))
                except FileNotFoundError as e:
                    self._json({"empty": True, "error": str(e)})
            elif self.path == "/api/models":
                from .llm import LLMError, Ollama
                try:
                    client = Ollama(app.cfg)
                    self._json({"models": client.models(), "current": client.resolve_model()})
                except LLMError as e:
                    self._json({"models": [], "current": None, "error": str(e)})
            else:
                self._send(404, b"not found", "text/plain")

        def do_POST(self):
            if not self._guard(post=True):
                return
            if self.path == "/api/upload":
                self._upload()
                return
            body = self._body()
            if self.path == "/api/chat":
                self._chat(str(body.get("question", "")).strip())
            elif self.path == "/api/reset":
                with app.lock:
                    if app.bot:
                        app.bot.reset()
                self._json({"ok": True})
            elif self.path == "/api/import":
                with app.lock:
                    self._json(app.reimport())
            elif self.path == "/api/draft":
                with app.lock:
                    if not app.last_upload:
                        self._json({"ok": False, "lines": ["Upload a workbook first."]})
                    else:
                        try:
                            self._json(app.draft_and_import(app.last_upload, total=body.get("total") or None))
                        except Exception as e:
                            self._json({"ok": False, "lines": [f"Could not draft: {e}"]})
            elif self.path == "/api/model":
                with app.lock:
                    app.cfg.model = str(body.get("model") or "") or None
                    app.bot = None
                self._json({"ok": True})
            else:
                self._send(404, b"not found", "text/plain")

        def _chat(self, question: str) -> None:
            """Newline-delimited JSON events: token, tool, done, error. Ends when the connection closes."""
            from .llm import LLMError

            self.send_response(200)
            self.send_header("Content-Type", "application/x-ndjson")
            self.send_header("Cache-Control", "no-store")
            self.end_headers()

            def emit(ev: dict) -> None:
                self.wfile.write((json.dumps(ev, ensure_ascii=False) + "\n").encode())
                self.wfile.flush()

            if not question:
                emit({"type": "error", "text": "Ask a question."})
                return
            with app.lock:
                try:
                    bot = app.assistant()
                    bot.ask(question, on_token=lambda t: emit({"type": "token", "text": t}),
                            on_tool=lambda call: emit({"type": "tool", "text": call.label()}))
                    emit({"type": "done"})
                except (LLMError, FileNotFoundError) as e:
                    emit({"type": "error", "text": str(e)})
                except (BrokenPipeError, ConnectionResetError):
                    pass  # the page was closed mid-answer

    return Handler


def serve(port: int = 8765, db_path: Path | None = None, mapping: Path | None = None,
          model: str | None = None, open_browser: bool = True) -> None:
    app = App(db_path, mapping, model)
    server = ThreadingHTTPServer(("127.0.0.1", port), _handler(app, port))
    url = f"http://localhost:{port}/"
    print(f"umbra is running at {url}  (only on this computer; Ctrl+C to stop)")
    if open_browser:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
    finally:
        server.server_close()
