"""The local app: one small server that keeps the files in memory, shows a page, and passes work to an assistant.

It listens on this computer only. The page and the command line both need the key in results/.server.json, so other
websites and programs that do not have it cannot use the server.
"""
from __future__ import annotations

import hashlib
import hmac
import io
import json
import os
import re
import secrets
import sys
import threading
import time
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from socketserver import TCPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from .books import split_name
from .delivery import deliver
from .findings import WRONG
from .report import build
from .tools import ToolError, Workspace, call, check_plan, show_figure, unknown_figures

PAGE = Path(__file__).parent / "data" / "app.html"
IDLE_HOURS = 12
CHOICES = {"yes", "fine", "unsure"}


def finding_key(f):
    """A name for a finding that survives new months and new rows, so 'meant to be like that' is remembered."""
    if f.kind in {"name_mismatch", "not_in_list"}:
        place = f.detail
    else:
        file, _, rest = f.cells[0].partition(" › ")
        series, period = split_name(Path(file).stem)
        if f.kind == "buried_number":  # the cell moves as the list grows
            rest = re.sub(r"\d+$", "", rest)
        once = f.kind in {"typed_over", "stale_copy", "error_cell"}  # last month's answer says nothing about this month
        place = f"{series}{f' {period}' if once else ''} › {rest}"
    return f"{f.kind}: {place}"


def activity_text(name, a):
    """What the assistant is doing, in plain words."""
    return {"overview": "Listing the files and how they connect", "problems": "Going through the problems found",
            "effect": f"Working out what changes if {a.get('finding')} is corrected",
            "read": f"Reading {a.get('sheet')} in {a.get('file')}",
            "trace": f"Following {a.get('sheet')} {a.get('cell')} in {a.get('file')}",
            "calc": f"Calculating from {a.get('sheet')} in {a.get('file')}",
            "search": f"Looking for “{a.get('text')}”",
            "compare": f"Comparing the months of {a.get('report')}"}.get(name, name)


class App:
    def __init__(self, folder, results):
        self.folder = Path(folder).resolve()
        tag = hashlib.sha256(str(self.folder).encode()).hexdigest()[:6]
        self.out = Path(results).resolve() / f"{re.sub(r'[^A-Za-z0-9_-]+', '-', self.folder.name) or 'files'}-{tag}"
        self.out.mkdir(parents=True, exist_ok=True)
        self.lock, self.news = threading.RLock(), threading.Condition()
        self.ws, self.stage, self.error, self.signature = None, "Starting", "", None
        self.activity, self.listening, self.used = [], 0, time.time()
        saved = self._load("session.json", {})
        self.decisions, self.chat = saved.get("decisions", {}), saved.get("chat", [])
        self.seen = saved.get("seen", [])
        self.view = {}
        self.plan = self.done = None
        threading.Thread(target=self.refresh, daemon=True).start()

    # ---- files on disk ----

    def _load(self, name, default):
        try:
            return json.loads((self.out / name).read_text("utf-8"))
        except (OSError, ValueError):
            return default

    def _save(self, name, data):
        tmp = self.out / (name + ".tmp")
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), "utf-8")
        tmp.replace(self.out / name)

    def save(self):
        self._save("session.json", {"decisions": self.decisions, "chat": self.chat, "seen": self.seen[-400:]})

    def _signature(self):
        out = []
        for f in sorted(self.folder.rglob("*")):
            try:
                if f.suffix.lower() in {".xlsx", ".xlsm"} and not f.name.startswith("~$"):
                    st = f.stat()
                    out.append([str(f.relative_to(self.folder)), st.st_mtime_ns, st.st_size])
            except OSError:
                pass  # removed while we looked
        return out

    def refresh(self):
        """Read the folder, and read it again whenever a file changes."""
        with self.lock:
            now = self._signature()
            if now == self.signature:
                return
            changed, self.signature, self.error, self.ws, self.view = self.signature is not None, now, "", None, {}
            if changed:
                self.seen, self.activity = [], []
            try:
                self.stage = "Reading your files"
                ws = Workspace(self.folder)
                self.stage = "Looking for problems"
                view = self._describe(ws)
                self.ws, self.view = ws, view
                old = self._load("plan.json", None)
                self.plan = old["plan"] if old and old.get("signature") == now and not [
                    b for b in check_plan(ws, old["plan"], "") if not b.startswith("The figure")] else None
                made = self._load("delivery.json", None)
                self.done = made["record"] if made and made.get("signature") == now and (self.out / "delivered").is_dir() else None
                self.stage = "Checking the sums"
                view["proof"] = {"cells": sum(p.cells for p in ws.proof), "matched": sum(p.matched for p in ws.proof),
                                 "untranslated": sum(p.untranslated for p in ws.proof)}
                (self.out / "pipeline.py").write_text(ws.pipeline[0], "utf-8")
                self.stage = "ready"
            except SystemExit:
                self.stage, self.error = "error", "There are no .xlsx files in this folder yet. Put some in and this page will read them."
            except Exception as e:
                self.stage, self.error = "error", f"Something went wrong while reading the files ({type(e).__name__}: {e})"

    def _describe(self, ws):
        reports = [{"name": s, "files": [b.name for b in v.values()]} for s, v in ws.folder.series.items()]
        return {
            "reports": reports,
            "links": [vars(x) for x in ws.links],
            "findings": [{"id": f.id, "key": finding_key(f), "kind": f.kind, "title": f.title, "detail": f.detail, "cells": f.cells[:12],
                          "wrong": f.kind in WRONG, "fixable": bool(f.fixes)} for f in ws.findings],
            "skipped": [list(x) for x in ws.folder.skipped] + [[b.name, p] for b in ws.folder.books for p in b.problems],
        }

    # ---- the page ----

    def state(self):
        if self.stage in {"ready", "error"} and self._signature() != self.signature and self.lock.acquire(blocking=False):
            self.lock.release()
            threading.Thread(target=self.refresh, daemon=True).start()
        return {"folder": self.folder.name, "stage": self.stage, "error": self.error, **self.view, "plan": self.plan, "delivery": self.done,
                "approved": sorted(k for k in {i[0] for i in self.items().values()} if self.decisions.get(k, {}).get("choice") == "yes"),
                "decisions": self.decisions, "chat": self.chat[-60:], "activity": self.activity[-8:],
                "listening": self.listening > 0, "busy": bool(self.activity) and time.time() - self.activity[-1]["at"] < 45}

    def effect(self, fid):
        with self.lock:
            f = self.ready().finding(fid)
            if f is None:
                raise ToolError("That finding is no longer there")
            return [[f"{lab} ({p})" if p else lab, cell, show_figure(a), show_figure(z)] for p, cell, lab, a, z in self.ws.impact(f)]

    def items(self):
        """{id: (key, title, detail)} of everything a person can decide on: findings, and plan ideas that have none."""
        out = {f["id"]: (f["key"], f["title"], f["detail"]) for f in self.view.get("findings", [])}
        for i in (self.plan or {}).get("improvements", []):
            if not i["findings"]:
                out["idea: " + i["title"]] = ("idea: " + i["title"], i["title"], i["how"])
        return out

    def decide(self, ids, choice):
        if choice and choice not in CHOICES:
            raise ToolError("Unknown choice")
        for i, (key, title, detail) in self.items().items():
            if i in ids:
                if choice:
                    self.decisions[key] = {"choice": choice, "title": title, "detail": detail}
                else:
                    self.decisions.pop(key, None)
        self.save()

    def deliver(self, plan):
        self.refresh()
        with self.lock:
            approved = sorted(k for k, d in self.decisions.items() if d["choice"] == "yes" and k in {i[0] for i in self.items().values()})
            keys = {f["id"]: f["key"] for f in self.view.get("findings", [])}
            for ch in plan.get("changes", []) if isinstance(plan, dict) else []:
                for s in ch.get("steps", []) if isinstance(ch, dict) else []:
                    if isinstance(s, dict) and s.get("do") == "correct" and keys.get(s.get("finding"), "") not in approved:
                        raise ToolError(f"{s.get('finding')} is not approved. Only make the changes the person said yes to")
            self.done = {**deliver(self.ready(), plan, self.out / "delivered", self.known()), "approved": approved}
            self._save("delivery.json", {"signature": self.signature, "record": self.done, "plan": plan})
            self.activity, d = [], self.done
        calculated = [f for f in d["figures"] if f[4]]
        lines = [f"Delivered on the page: {', '.join(d['files'])}", f"{d['edited']} cells edited. {len(calculated)} calculated figures changed, "
                 f"{d['kept']} figures are exactly as before.", "Check that every change below is intended. If not, correct the steps and deliver again:"]
        lines += [f"  {b} ({a}): {x} -> {y}" for a, b, x, y, _ in calculated[:80]]
        lines += [f"  and {len(calculated) - 80} more"] * (len(calculated) > 80)
        lines += [f"Could not be recalculated here: {u}" for u in d["unchecked"][:20]] + [f"Not carried over: {x}" for x in d["losses"]]
        self.seen.append("\n".join(lines))
        self.save()
        return "\n".join(lines)

    def package(self):
        """The delivered files as one zip."""
        folder = self.out / "delivered"
        if not self.done or not folder.is_dir():
            raise ToolError("Nothing has been delivered yet")
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for f in sorted(folder.iterdir()):
                z.write(f, f.name)
        return buf.getvalue()

    def say(self, who, text):
        with self.news:
            self.chat.append({"who": who, "text": text, "sent": who != "you"})
            self.save()
            self.news.notify_all()

    # ---- the assistant ----

    def ready(self):
        if self.ws is None:
            raise ToolError(self.error or f"{self.stage}. Try again in a moment")
        return self.ws

    def tool(self, name, args):
        self.refresh()
        with self.lock:
            text, error = call(self.ready(), name, args)
            if not error:
                self.activity = [*self.activity[-60:], {"text": activity_text(name, args), "at": time.time()}]
                if text not in self.seen:
                    self.seen.append(text)
                    self.save()
            return text, error

    def known(self):
        return "\n".join([*self.seen, *(m["text"] for m in self.chat if m["who"] == "you")])

    def submit(self, plan):
        self.refresh()
        with self.lock:
            bad = check_plan(self.ready(), plan, self.known())
            if bad:
                return "Not accepted. Correct these and submit again:\n- " + "\n- ".join(bad), True
            self.plan, self.activity = plan, []
            self._save("plan.json", {"signature": self.signature, "plan": plan})
            (self.out / "report.html").write_text(build(self.ws, plan, "your assistant"), "utf-8")
            return f"Accepted. The page now shows the plan. A copy is in {self.out / 'report.html'}", False

    def reply(self, text):
        if bad := unknown_figures([text], self.known()):
            return "Not sent. Correct these and reply again:\n- " + "\n- ".join(bad), True
        self.activity = []
        self.say("assistant", text)
        return "Sent. The page shows it", False

    def decided(self):
        names = {"yes": "APPROVED, make this change", "fine": "leave it, it is meant to be like that", "unsure": "not sure yet, do not change it"}
        rows = [f"{i}: {names[d['choice']]} ({title})" for i, (key, title, _) in self.items().items() if (d := self.decisions.get(key))]
        return "\n".join(rows) or "nothing decided yet"

    def wait(self, seconds):
        """Hold until the person sends something. Returns "" if they have not."""
        end = time.time() + seconds
        with self.news:
            self.listening += 1
            try:
                while True:
                    new = [m for m in self.chat if m["who"] == "you" and not m["sent"]]
                    if new:
                        for m in new:
                            m["sent"] = True
                        self.save()
                        return "The person wrote on the page:\n" + "\n---\n".join(m["text"] for m in new) + \
                            f"\n\nTheir decisions so far:\n{self.decided()}"
                    if (left := end - time.time()) <= 0:
                        return ""
                    self.news.wait(left)
            finally:
                self.listening -= 1


class Handler(BaseHTTPRequestHandler):
    app: App
    key: str
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass

    def _send(self, code, body, kind="application/json"):
        data = body if isinstance(body, bytes) else (body if isinstance(body, str) else json.dumps(body, ensure_ascii=False)).encode()
        self.send_response(code)
        for k, v in {"Content-Type": kind + ("; charset=utf-8" if "zip" not in kind else ""), "Content-Length": str(len(data)),
                     "Cache-Control": "no-store", "X-Content-Type-Options": "nosniff", "X-Frame-Options": "DENY", "Referrer-Policy": "no-referrer",
                     "Content-Security-Policy": "default-src 'none'; style-src 'unsafe-inline'; script-src 'unsafe-inline'; connect-src 'self'; "
                                                "img-src data:; base-uri 'none'; form-action 'none'; frame-ancestors 'none'"}.items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def _refused(self, needs_key=True):
        port = self.server.server_address[1]
        if self.headers.get("Host") not in {f"127.0.0.1:{port}", f"localhost:{port}"}:
            return "Wrong address"
        if needs_key and not hmac.compare_digest(self.headers.get("X-Finsheet", "").encode(), self.key.encode()):
            return "Open the page again from the link your assistant gave you"
        return ""

    def do_GET(self):
        url = urlparse(self.path)
        if url.path == "/":
            why = self._refused(needs_key=False)
            return self._send(403, why, "text/plain") if why else self._send(200, PAGE.read_bytes(), "text/html")
        if why := self._refused():
            return self._send(403, {"error": why})
        self.app.used = time.time()
        try:
            if url.path == "/api/state":
                return self._send(200, self.app.state())
            if url.path == "/api/effect":
                return self._send(200, self.app.effect(parse_qs(url.query).get("id", [""])[0]))
        except ToolError as e:
            return self._send(400, {"error": str(e)})
        except Exception as e:
            return self._send(500, {"error": f"{type(e).__name__}: {e}"})
        self._send(404, {"error": "Not found"})

    def do_POST(self):
        try:
            size = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            size = -1
        why = self._refused() or ("" if 0 <= size <= 5_000_000 else "Too large")
        if why:
            self.close_connection = True
            return self._send(403, {"error": why})
        app, app.used = self.app, time.time()
        try:
            a = json.loads(self.rfile.read(size) or b"{}")
            text = lambda k: str(a.get(k) or "").strip()  # noqa: E731
            if self.path == "/api/decide":
                app.decide(set(a["ids"]), a.get("choice"))
                return self._send(200, {})
            if self.path == "/api/message":
                if text("text"):
                    app.say("you", text("text")[:20_000])
                return self._send(200, {})
            if self.path == "/api/package":
                return self._send(200, app.package(), "application/zip")
            if self.path in {"/cli/tool", "/cli/submit", "/cli/reply"}:
                out, error = (app.tool(a["name"], a["args"]) if self.path == "/cli/tool" else
                              app.submit(a["plan"]) if self.path == "/cli/submit" else app.reply(text("text")))
                return self._send(200, {"text": out, "error": error})
            if self.path == "/cli/deliver":
                return self._send(200, {"text": app.deliver(a["plan"]), "error": False})
            if self.path == "/cli/wait":
                return self._send(200, {"text": app.wait(min(float(a.get("seconds", 20)), 60))})
            if self.path == "/cli/decided":
                return self._send(200, {"text": app.decided()})
            if self.path == "/cli/stop":
                self._send(200, {})
                threading.Thread(target=self.server.shutdown, daemon=True).start()
                return None
        except ToolError as e:
            return self._send(400, {"error": str(e)})
        except (ValueError, KeyError, TypeError) as e:
            return self._send(400, {"error": f"Bad request: {e}"})
        except Exception as e:
            return self._send(500, {"error": f"{type(e).__name__}: {e}"})
        self._send(404, {"error": "Not found"})


class Server(ThreadingHTTPServer):
    def server_bind(self):
        """Python's own version also looks up the computer's name, which nothing here uses and which took 35 seconds on one Mac."""
        TCPServer.server_bind(self)
        self.server_name, self.server_port = self.server_address[:2]


def run(folder, results, port=0):
    """Serve until stopped or left alone. Writes the address and key to results/.server.json."""
    results = Path(results).resolve()
    results.mkdir(parents=True, exist_ok=True)
    app, key = App(folder, results), secrets.token_urlsafe(24)
    handler = type("LocalHandler", (Handler,), {"app": app, "key": key})
    server = Server(("127.0.0.1", port), handler)
    server.daemon_threads = True
    info, tmp = results / ".server.json", results / ".server.tmp"
    tmp.unlink(missing_ok=True)
    fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    with os.fdopen(fd, "w") as f:
        json.dump({"port": server.server_address[1], "key": key, "folder": str(app.folder), "pid": os.getpid()}, f)
    tmp.replace(info)

    def idle():
        while time.time() - app.used < IDLE_HOURS * 3600:
            time.sleep(60)
        server.shutdown()
    threading.Thread(target=idle, daemon=True).start()
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        try:
            if json.loads(info.read_text())["key"] == key:
                info.unlink()
        except (OSError, ValueError, KeyError):
            pass


if __name__ == "__main__":
    run(sys.argv[1], sys.argv[2])
