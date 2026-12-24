from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path


def _workspace(folder):
    from .tools import Workspace
    if not Path(folder).is_dir():
        sys.exit(f"{folder} is not a folder")
    return Workspace(folder)


def explore(a):
    from .agents import MODEL, AgentError, ClaudeBackend, LocalBackend, run_agents
    from .findings import WRONG
    from .report import build
    from .tools import check_plan, plan_text
    ws = _workspace(a.folder)
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    print(f"{len(ws.folder.books)} files in {len(ws.folder.series)} reports, {len(ws.links)} connections")
    wrong = sum(f.kind in WRONG for f in ws.findings)
    print(f"{len(ws.findings)} findings, {wrong} of which can make a figure wrong")

    plan, author, failed = None, "", False
    if a.plan:
        plan, author = json.loads(Path(a.plan).read_text("utf-8")), "from a saved plan"
        # The figures were checked when the plan was made; cells and findings must still exist.
        if bad := [b for b in check_plan(ws, plan, "") if not b.startswith("The figure")]:
            sys.exit("This plan does not fit these files:\n- " + "\n- ".join(bad))
    elif a.ai:
        try:
            if a.ai == "claude":
                author = a.model or MODEL
                print(f"Cell contents will be sent to Claude ({author})")
                backend = ClaudeBackend(author)
            else:
                if not (a.model_url and a.model):
                    sys.exit("--ai local needs --model-url and --model")
                author, backend = a.model, LocalBackend(a.model_url, a.model, os.getenv("FINSHEET_API_KEY"))
            notes, plan = run_agents(ws, backend)
            (out / "notes.md").write_text(notes, "utf-8")
            (out / "plan.json").write_text(plan_text(plan), "utf-8")
        except AgentError as e:
            print(f"Agents stopped: {e}\nThe report below has the code's findings only.", file=sys.stderr)
            failed = True

    source, skipped, _ = ws.pipeline
    (out / "pipeline.py").write_text(source, "utf-8")
    (out / "report.html").write_text(build(ws, plan, author), "utf-8")
    cells, ok = sum(p.cells for p in ws.proof), sum(p.matched for p in ws.proof)
    print(f"Pipeline: {ok:,} of {cells:,} formulas give Excel's result" + (f", {len(skipped)} not translated" if skipped else ""))
    print(f"-> {out / 'report.html'}\n-> {out / 'pipeline.py'}")
    return 1 if failed else 0


def fix(a):
    """Write corrected copies. The originals are never changed."""
    from .corrections import write_copies
    from .tools import ToolError
    try:
        files = write_copies(_workspace(a.folder), [i.strip() for i in a.only.split(",")], a.out)
    except ToolError as e:
        sys.exit(str(e))
    for f in files:
        print(f"-> {f}")
    print("Corrected cells are yellow, with the old value in a comment. Open and save each file in Excel to recalculate it.\n"
          "Charts and images are not carried over to these copies.")
    return 0


def convert(a):
    from . import Chart, ModelMapper, write_all
    from . import convert as run
    if a.model_url and not a.model:
        sys.exit("--model-url needs --model")
    chart = Chart.load(a.chart)
    mapper = ModelMapper(chart, a.model_url, a.model, os.getenv("FINSHEET_API_KEY")) if a.model_url else None
    bad, used = 0, set()
    for path in a.files:
        try:
            r = run(path, chart, mapper, a.scale)
        except Exception as e:
            print(f"{path}: could not be read ({type(e).__name__}: {e})", file=sys.stderr)
            bad += 1
            continue
        stem = base = Path(path).stem
        n = 2
        while stem in used:  # two inputs with the same name
            stem, n = f"{base}-{n}", n + 1
        used.add(stem)
        files = write_all(r, chart, a.out, stem)
        errors = [i for i in r.issues if i.severity == "error"]
        warnings = [i for i in r.issues if i.severity == "warning"]
        print(f"{path}: {len(r.facts)} figures, {sum(c.ok for c in r.checks)}/{len(r.checks)} checks pass, "
              f"{len(errors)} errors and {len(warnings)} warnings to review")
        for i in (errors + warnings)[:8]:
            print(f"  [{i.severity}] {i.message}" + (f"  ({i.ref})" if i.ref else ""))
        print(f"  -> {files[0]}")
    return 1 if bad else 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="finsheet", description="Agents that work out what a company's Excel files do, and improve them.")
    sub = ap.add_subparsers(dest="command", required=True)

    from . import client
    from .tools import TOOLS, ToolError

    def show(fn):
        def go(a):
            try:
                print(fn(a))
                return 0
            except ToolError as e:
                print(e, file=sys.stderr)
                return 1
        return go

    p = sub.add_parser("start", help="open the local app on a folder of Excel files")
    p.add_argument("folder")
    p.add_argument("--no-browser", action="store_true")
    p.set_defaults(run=show(lambda a: client.start(a.folder, not a.no_browser)))
    for name, (_, text, schema) in TOOLS.items():
        p = sub.add_parser(name, help=text)
        p.add_argument("values", nargs="*", metavar=" ".join(k.upper() for k in schema["properties"]) or "")
        p.set_defaults(run=show(lambda a: client.tool(a.command, a.values)))
    p = sub.add_parser("submit", help="hand in the improvement plan (a JSON file)")
    p.add_argument("plan")
    p.set_defaults(run=show(lambda a: client.submit(a.plan)))
    p = sub.add_parser("deliver", help="make the approved changes in copies (a JSON file of steps)")
    p.add_argument("changes")
    p.set_defaults(run=show(lambda a: client.submit(a.changes, "/cli/deliver")))
    p = sub.add_parser("reply", help="answer the person on the page")
    p.add_argument("text")
    p.set_defaults(run=show(lambda a: client.reply(a.text)))
    sub.add_parser("wait", help="hold until the person writes on the page").set_defaults(run=show(lambda a: client.wait()))
    sub.add_parser("decisions", help="what the person has decided so far").set_defaults(run=show(lambda a: client.decisions()))
    sub.add_parser("stop", help="stop the local app").set_defaults(run=show(lambda a: client.stop()))

    p = sub.add_parser("explore", help="map a folder of Excel files, find problems, and write the replacement pipeline")
    p.add_argument("folder")
    p.add_argument("-o", "--out", default="out")
    p.add_argument("--ai", choices=["claude", "local"], help="run the agents; without this no AI is used and nothing is sent anywhere")
    p.add_argument("--model")
    p.add_argument("--model-url", default=os.getenv("FINSHEET_MODEL_URL"), help="OpenAI-compatible address for --ai local")
    p.add_argument("--plan", help="use a saved plan.json instead of running the agents")
    p.set_defaults(run=explore)

    p = sub.add_parser("fix", help="write corrected copies for the findings you choose")
    p.add_argument("folder")
    p.add_argument("--only", required=True, help="finding ids, such as F1,F4")
    p.add_argument("-o", "--out", default="fixed")
    p.set_defaults(run=fix)

    p = sub.add_parser("serve", help="offer the read-only tools to an assistant over MCP")
    p.add_argument("folder")
    p.add_argument("-o", "--out", default="out")
    p.set_defaults(run=lambda a: __import__("finsheet.mcp", fromlist=["serve"]).serve(a.folder, a.out) or 0)

    p = sub.add_parser("convert", help="turn single P&L workbooks into one standard format")
    p.add_argument("files", nargs="+")
    p.add_argument("-o", "--out", default="out")
    p.add_argument("--chart", help="your own chart of accounts (JSON)")
    p.add_argument("--scale", type=int, help="override the detected multiplier, e.g. 1000")
    p.add_argument("--model-url", default=os.getenv("FINSHEET_MODEL_URL"), help="OpenAI-compatible address for unclear labels")
    p.add_argument("--model", default=os.getenv("FINSHEET_MODEL"))
    p.set_defaults(run=convert)
    a = ap.parse_args(argv)
    return a.run(a)


if __name__ == "__main__":
    sys.exit(main())
