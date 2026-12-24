"""Serve the read-only tools over MCP (stdio), so an assistant you already use can be the agent."""
from __future__ import annotations

import json
import sys
from pathlib import Path

from .agents import EXPLORER, IMPROVER
from .tools import PLAN_SCHEMA, TOOLS, Workspace, call, check_plan, plan_text


def serve(folder, out):
    ws, seen = Workspace(folder), []
    tools = [{"name": n, "description": d, "inputSchema": s, "annotations": {"readOnlyHint": True}} for n, (_, d, s) in TOOLS.items()]
    tools.append({"name": "submit_plan", "inputSchema": PLAN_SCHEMA,
                  "description": f"Hand in the finished improvement plan. It is checked, then saved as plan.json in {Path(out).name}."})

    def handle(method, params):
        if method == "initialize":
            return {"protocolVersion": params.get("protocolVersion", "2025-06-18"), "capabilities": {"tools": {}},
                    "serverInfo": {"name": "finsheet", "version": "0.1.0"},
                    "instructions": f"First: {EXPLORER}\n\nThen: {IMPROVER}"}
        if method == "ping":
            return {}
        if method == "tools/list":
            return {"tools": tools}
        if method == "tools/call":
            name, args = params.get("name"), params.get("arguments") or {}
            if name == "submit_plan":
                bad = check_plan(ws, args, "\n".join(seen))
                if not bad:
                    Path(out).mkdir(parents=True, exist_ok=True)
                    (Path(out) / "plan.json").write_text(plan_text(args), "utf-8")
                text, error = ("Not accepted:\n- " + "\n- ".join(bad), True) if bad else ("Accepted and saved", False)
            else:
                text, error = call(ws, name, args)
                if not error:
                    seen.append(text)
            return {"content": [{"type": "text", "text": text}], "isError": error}
        raise LookupError(method)

    for line in sys.stdin:
        try:
            msg = json.loads(line)
        except ValueError:
            continue
        if "id" not in msg:
            continue
        reply = {"jsonrpc": "2.0", "id": msg["id"]}
        try:
            reply["result"] = handle(msg.get("method"), msg.get("params") or {})
        except LookupError as e:
            reply["error"] = {"code": -32601, "message": f"Unknown method {e}"}
        except Exception as e:
            reply["error"] = {"code": -32603, "message": f"{type(e).__name__}: {e}"}
        sys.stdout.write(json.dumps(reply, ensure_ascii=False) + "\n")
        sys.stdout.flush()
