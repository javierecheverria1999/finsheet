"""The commands an assistant uses to drive the local app."""
from __future__ import annotations

import http.client
import json
import os
import subprocess
import sys
import time
import webbrowser
from pathlib import Path

from .tools import TOOLS, ToolError

RESULTS = "results"
ME = os.environ.get("FINSHEET_COMMAND", "finsheet")  # what the person types: ./finsheet in a clone


def _info():
    try:
        return json.loads((Path(RESULTS) / ".server.json").read_text("utf-8"))
    except (OSError, ValueError):
        return None


def _send(path, body, timeout=600):
    info = _info()
    if not info:
        raise ToolError(f"The app is not running. Start it with: {ME} start FOLDER")
    try:
        c = http.client.HTTPConnection("127.0.0.1", info["port"], timeout=timeout)
        c.request("POST" if body is not None else "GET", path, None if body is None else json.dumps(body), {"X-Finsheet": info["key"]})
        r = c.getresponse()
        out = json.loads(r.read())
    except (OSError, ValueError, http.client.HTTPException):
        raise ToolError(f"The app is not answering. Start it again with: {ME} start FOLDER") from None
    if r.status != 200:
        raise ToolError(out.get("error", "The app refused that"))
    return out


def stop():
    try:
        _send("/cli/stop", {}, timeout=10)
    except ToolError:
        return "The app was not running"
    for _ in range(50):
        if not _info():
            break
        time.sleep(0.1)
    return "Stopped"


def start(folder, browser=True):
    folder = Path(folder).expanduser()
    if not folder.is_dir():
        raise ToolError(f"{folder} is not a folder")
    info = _info()
    if not (info and info["folder"] == str(folder.resolve()) and _alive()):
        stop()
        Path(RESULTS).mkdir(exist_ok=True)
        (Path(RESULTS) / ".server.json").unlink(missing_ok=True)
        with open(Path(RESULTS) / "server.log", "w") as log:
            flags = {"creationflags": 0x00000008 | 0x00000200} if sys.platform == "win32" else {"start_new_session": True}
            # Not "-m": it would let Python load a json.py lying in the current folder, which holds someone's files.
            run = "import sys; sys.path[:] = [p for p in sys.path if p]; from finsheet.app import run; run(*sys.argv[1:])"
            subprocess.Popen([sys.executable, "-c", run, str(folder), RESULTS], stdin=subprocess.DEVNULL, stdout=log, stderr=log, **flags)
        for _ in range(150):
            if _info() and _alive():
                break
            time.sleep(0.1)
        else:
            raise ToolError(f"The app did not start. See {RESULTS}/server.log")
    info = _info()
    url = f"http://127.0.0.1:{info['port']}/#{info['key']}"
    if browser:
        webbrowser.open(url)
    end = time.time() + 90
    while (state := _send("/api/state", None))["stage"] not in {"ready", "error"} and time.time() < end:
        time.sleep(0.3)
    out = [f"Page: {url}"]
    if state["stage"] == "error":
        out.append(state["error"])
    elif state["stage"] != "ready":
        out.append(f"Still working: {state['stage']}. Large files take a few minutes")
    else:
        f = state["findings"]
        out += [f"Read {sum(len(r['files']) for r in state['reports'])} files in {len(state['reports'])} reports. {len(f)} findings, "
                f"{sum(x['wrong'] for x in f)} of which can make a figure wrong",
                "A plan from last time is already on the page" if state["plan"] else "No plan yet"]
        out += [f"Not read: {n}: {why}" for n, why in state["skipped"]]
    return "\n".join(out)


def _alive():
    try:
        _send("/api/state", None, timeout=10)
        return True
    except ToolError:
        return False


def wait():
    """Block until the person writes on the page."""
    while True:
        if text := _send("/cli/wait", {"seconds": 25})["text"]:
            return text


def tool(name, values):
    fields = list(TOOLS[name][2]["properties"])
    if len(values) > len(fields):
        raise ToolError(f"Too many values. Use: {ME} {name} {' '.join(x.upper() for x in fields)}. Put quotes around names with spaces")
    out = _send("/cli/tool", {"name": name, "args": dict(zip(fields, values))})
    if out["error"]:
        raise ToolError(out["text"])
    return out["text"]


def submit(path, to="/cli/submit"):
    try:
        plan = json.loads(Path(path).read_text("utf-8"))
    except (OSError, ValueError) as e:
        raise ToolError(f"{path} could not be read as JSON: {e}") from None
    out = _send(to, {"plan": plan})
    if out["error"]:
        raise ToolError(out["text"])
    return out["text"]


def reply(text):
    out = _send("/cli/reply", {"text": text})
    if out["error"]:
        raise ToolError(out["text"])
    return out["text"]


def decisions():
    return _send("/cli/decided", {})["text"]
