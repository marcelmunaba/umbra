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


def dashboard(conn: sqlite3.Connection) -> dict:
    meta = {r["key"]: r["value"] for r in conn.execute("SELECT key, value FROM meta")}
    base = meta.get("base_currency", "EUR")
    months = [r[0] for r in conn.execute("SELECT DISTINCT month FROM snapshots ORDER BY month")]
    if not months:
        return {"empty": True}
    latest = months[-1]
    history = [{"month": m, "total": (round(v, 2) if (v := _value(conn, m, base)) is not None else None)}
               for m in months]
    total = history[-1]["total"]
    prev = months[-2] if len(months) > 1 else None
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
    gaps = conn.execute("SELECT DISTINCT account FROM gaps WHERE month = ?", (latest,)).fetchall()
    if gaps:
        warnings.append(f"Spreadsheet errors in {latest} for {', '.join(g[0] for g in gaps)}: those values are "
                        "missing, so the total is too low.")
    missing = [h["month"] for h in history if h["total"] is None]
    if missing:
        warnings.append(f"{len(missing)} month(s) have no total because an exchange rate is missing "
                        f"(e.g. {missing[-1]}). Run 'umbra rates-template' to fill them.")
    return {
        "base": base, "latest": latest, "first": months[0],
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


def _handler(app: App, port: int):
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
                page = resources.files("umbra").joinpath("web/index.html").read_bytes()
                self._send(200, page, "text/html; charset=utf-8")
            elif self.path == "/api/dashboard":
                try:
                    with app.conn() as c:
                        self._json(dashboard(c))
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
