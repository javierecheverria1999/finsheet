"""What an agent may do with the workbooks. Everything here only reads.

One registry serves every way of running the agents: Claude, a local model, or any MCP client.
"""
from __future__ import annotations

import json
import re
from functools import cached_property

from openpyxl.utils import range_boundaries

from . import runtime
from .books import Folder
from .connections import connections
from .findings import WRONG, analyse
from .formula import Unsupported, a1, parse, refs, to_python
from .pipeline import generate, impact, load_rules, prove
from .runtime import ExcelError, Run, clean

MAX_CELLS = 400
_CELL = re.compile(r"^(?P<file>.+?\.xls[xm])\s*(?:›|>|/|!)\s*(?P<rest>.+)$", re.I)


class ToolError(Exception):
    """Shown to the agent so it can correct itself."""


class Workspace:
    """A folder with everything code can work out about it, computed once."""

    def __init__(self, path):
        self.path = path
        self.folder = Folder(path)
        if not self.folder.books:
            raise SystemExit(f"No .xlsx files found in {path}")

    @cached_property
    def _analysis(self):
        return analyse(self.folder)

    @property
    def findings(self):
        return self._analysis[0]

    @property
    def handoffs(self):
        return self._analysis[1]

    @cached_property
    def links(self):
        return connections(self.folder, self.handoffs)

    @cached_property
    def pipeline(self):
        """(source, untranslated cells, rules)"""
        source, skipped = generate(self.folder, self.handoffs)
        return source, skipped, load_rules(source)

    @cached_property
    def proof(self):
        return prove(self.folder, self.pipeline[2])

    def impact(self, finding):
        return impact(self.folder, self.pipeline[2], finding.fixes) if finding.fixes else []

    def finding(self, fid):
        return next((f for f in self.findings if f.id == fid.strip().upper()), None)

    def where(self, file, sheet=None):
        b = self.folder.book(file)
        if b is None:
            raise ToolError(f"No file {file!r}. Files: {', '.join(x.name for x in self.folder.books)}")
        if sheet is None:
            return b, None
        sh = next((s for n, s in b.sheets.items() if n.lower() == sheet.lower()), None)
        if sh is None:
            raise ToolError(f"No sheet {sheet!r} in {file}. Sheets: {', '.join(b.sheets)}")
        return b, sh

    def has_cell(self, ref):
        """Does 'file.xlsx › Sheet!B4' (or a range) point at something that exists?"""
        m = _CELL.match(ref.strip())
        if not m or "!" not in m["rest"]:
            return False
        sheet, area = m["rest"].rsplit("!", 1)
        try:
            _, sh = self.where(m["file"], sheet.strip().strip("'"))
            c1, r1, c2, r2 = range_boundaries(area.replace("$", "").strip())
        except (ToolError, ValueError, TypeError):
            return False
        return None not in (c1, r1, c2, r2) and any(r1 <= r <= r2 and c1 <= c <= c2 for r, c in sh.values)


def _show(v):
    if hasattr(v, "strftime"):
        return v.strftime("%Y-%m-%d")
    return f"{v:,.4f}".rstrip("0").rstrip(".") if isinstance(v, float) else f"{v:,}" if isinstance(v, int) and not isinstance(v, bool) else str(v)


def show_figure(v):
    """Two decimals for money, four for small numbers such as margins and rates."""
    return _show(round(v, 2 if abs(v) >= 10 else 4)) if isinstance(v, float) else "empty" if v is None else _show(v)


def overview(ws):
    out = []
    for series, versions in ws.folder.series.items():
        latest = list(versions.values())[-1]
        out.append(f"REPORT {series!r}: {len(versions)} file(s), {', '.join(b.name for b in versions.values())}")
        for name, sh in latest.sheets.items():
            out.append(f"  sheet {name!r}{'' if sh.visible else ' (hidden)'}: {sh.rows} rows x {sh.cols} columns, "
                       f"{len(sh.formulas)} formulas{', a list with headers' if sh.is_list else ''}")
    out.append("\nCONNECTIONS")
    out += [f"  [{x.kind}, {x.basis}] {x.a} -> {x.b}: {x.why}" for x in ws.links] or ["  none found"]
    out += [f"\nNOT READ: {n}: {why}" for n, why in ws.folder.skipped]
    out += [f"\nWARNING {b.name}: {p}" for b in ws.folder.books for p in b.problems]
    return "\n".join(out)


def read(ws, file, sheet, area="A1:J40"):
    _, sh = ws.where(file, sheet)
    try:
        c1, r1, c2, r2 = range_boundaries(area.replace("$", ""))
    except (ValueError, TypeError):
        raise ToolError(f"{area!r} is not a range such as A1:F20") from None
    if None in (c1, r1, c2, r2):
        raise ToolError("Give a range with rows, such as A1:F20")
    r2, c2 = min(r2, sh.rows), min(c2, sh.cols)
    if (r2 - r1 + 1) * (c2 - c1 + 1) > MAX_CELLS:
        raise ToolError(f"That is over {MAX_CELLS} cells. Ask for a smaller range")
    out = []
    for r in range(r1, r2 + 1):
        cells = []
        for c in range(c1, c2 + 1):
            if (v := sh.values.get((r, c))) is not None or (r, c) in sh.formulas:
                f = sh.formulas.get((r, c))
                cells.append(f"{a1(r, c)}: {_show(v)}" + (f"  {{{f}}}" if f else ""))
        if cells:
            out.append(" | ".join(cells))
    return "\n".join(out) or "Those cells are empty"


def trace(ws, file, cell, sheet):
    b, sh = ws.where(file, sheet)
    try:
        c, r, *_ = range_boundaries(cell.replace("$", ""))
    except (ValueError, TypeError):
        raise ToolError(f"{cell!r} is not a cell such as B12") from None
    if (r, c) not in sh.values and (r, c) not in sh.formulas:
        raise ToolError(f"{sheet}!{cell} is empty")
    out = [f"{b.cell(sh.name, r, c)} = {_show(sh.values.get((r, c)))}  ({sh.label(r, c)})"]
    if (r, c) in sh.formulas:
        out += [f"formula: {sh.formulas[r, c]}", f"in words: {ws.folder.words(b, sh.name, r, c)}", "uses:"]
        tree = ws.folder.tree(sh.formulas[r, c], b)
        for t in refs(tree) if tree else ():
            if t[0] == "ref" and not t[1]:
                other = b.sheets.get(t[2] or sh.name)
                if other:
                    out.append(f"  {other.name}!{a1(*t[3][:2])} = {_show(other.values.get(t[3][:2]))}  ({other.label(*t[3][:2])})")
    else:
        out.append("typed or pasted, not calculated")
    users = []
    for name, s in b.sheets.items():
        for key, text in s.formulas.items():
            tree = ws.folder.tree(text, b)
            for t in refs(tree) if tree else ():
                if t[1] or (t[2] or name).lower() != sh.name.lower():
                    continue
                (r1, c1, *_), (r2, c2, *_) = t[3], t[4] if t[0] == "range" else t[3]
                if r1 <= r <= (r2 or 10**7) and c1 <= c <= c2:
                    users.append(f"  {name}!{a1(*key)} ({s.label(*key)})")
                    break
    out += ["used by:"] + (users[:20] + ([f"  and {len(users) - 20} more"] if len(users) > 20 else []) or ["  nothing in this file"])
    return "\n".join(out)


def search(ws, text):
    out = []
    for b in ws.folder.books:
        for name, sh in b.sheets.items():
            for (r, c), v in sh.values.items():
                if isinstance(v, str) and text.lower() in v.lower():
                    out.append(f"{b.cell(name, r, c)}: {v}")
    return "\n".join(out[:40]) + (f"\nand {len(out) - 40} more" if len(out) > 40 else "") or f"{text!r} was not found"


def problems(ws):
    if not ws.findings:
        return "No problems found by the checks"
    return "\n".join(f"{f.id} [{'can make figures wrong' if f.kind in WRONG else 'process or risk'}] {f.title}: {f.detail}\n"
                     f"    cells: {'; '.join(f.cells[:6])}" for f in ws.findings)


def effect(ws, finding):
    f = ws.finding(finding)
    if f is None:
        raise ToolError(f"No finding {finding!r}. Use an id from problems, such as F1")
    if not f.fixes:
        return f"{f.id} has no automatic correction, so there is no before and after"
    changes = ws.impact(f)
    return "\n".join([f"Correcting {f.id} changes {len(changes)} calculated cells:"] + [
        f"  {cell} ({label}): {_show(a)} -> {_show(z)}" for _, cell, label, a, z in changes[:40]])


def calc(ws, file, sheet, formula):
    """Work out an Excel formula over the saved values, for one file or for every period of a report."""
    versions = ws.folder.series.get(file.lower())
    books = list(versions.values()) if versions else [ws.where(file, sheet)[0]]
    formula, out = "=" + formula.strip().lstrip("="), []
    for b in books:
        sh = next((x for n, x in b.sheets.items() if n.lower() == sheet.lower()), None)
        if sh is None:
            out.append(f"{b.name}: no sheet {sheet!r}. Sheets: {', '.join(b.sheets)}")
            continue
        home = (b.series, sh.name, 1_000_000, 1)  # an empty cell well below the data
        try:
            names = {n.lower() for n in b.sheets}
            tree = parse(formula, b.names)
            if lost := [t[2] for t in refs(tree) if t[0] in {"ref", "range"} and t[2] and t[2].lower() not in names]:
                raise ToolError(f"No sheet {lost[0]!r} in {b.name}. A formula can only use sheets of one file")
            fn = eval(f"lambda x, r, c: {to_python(tree, *home[2:], b.series)}", dict(vars(runtime)))
        except Unsupported as e:
            raise ToolError(f"Cannot calculate that: {e}") from None
        run = Run({(b.series, n): x.values for n, x in b.sheets.items()}, [])
        run.logic[home] = fn
        v = run.value(*home)
        out.append(f"{b.name}: {v.code if isinstance(v, ExcelError) else _show(v)}")
    return f"{formula} on {sheet}\n" + "\n".join(out)


def compare(ws, report, sheet):
    versions = ws.folder.series.get(report.lower())
    if versions is None:
        raise ToolError(f"No report {report!r}. Reports: {', '.join(ws.folder.series)}")
    books = [b for b in versions.values() if sheet in b.sheets]
    if len(books) < 2:
        raise ToolError(f"{sheet!r} is not in two or more versions of {report!r}")
    out, keys = [], sorted(set().union(*(b.sheets[sheet].values for b in books)))
    for k in keys:
        vals = [b.sheets[sheet].values.get(k) for b in books]
        typed = [k not in b.sheets[sheet].formulas for b in books]
        if len({str(clean(v)) for v in vals}) > 1 and any(typed):
            out.append(f"{a1(*k)} ({books[-1].sheets[sheet].label(*k)}): " + " | ".join(
                f"{b.period} {_show(v)}{'' if t else ' (calculated)'}" for b, v, t in zip(books, vals, typed)))
    if len(out) > 60:
        return f"{len(out)} typed cells change every period; this sheet is mostly new data. First 15:\n" + "\n".join(out[:15])
    return "Typed or pasted cells that change between periods:\n" + "\n".join(out or ["  none"])


def _schema(**props):
    return {"type": "object", "properties": {k: {"type": "string", "description": d} for k, d in props.items()},
            "required": [k for k in props if k != "area"], "additionalProperties": False}


TOOLS = {
    "overview": (overview, "List every report, its files and sheets, and how the files connect. Start here.", _schema()),
    "problems": (problems, "List the problems the code found, each with an id and exact cells.", _schema()),
    "effect": (effect, "Show which figures change, before and after, if a finding is corrected.",
               _schema(finding="Finding id, such as F1")),
    "read": (read, "Read cells with their formulas. At most 400 cells at a time.",
             _schema(file="File name, such as costs_2025-01.xlsx", sheet="Sheet name", area="Range such as A1:F20; default A1:J40")),
    "trace": (trace, "Explain one cell: its formula in words, what it uses and what uses it.",
              _schema(file="File name", sheet="Sheet name", cell="Cell such as B12")),
    "calc": (calc, "Do any sum: work out an Excel formula over the files. Use this for every figure you need that no cell holds.",
             _schema(file="File name, or a report name such as costs to get every period", sheet="Sheet name",
                     formula='Excel formula, such as =SUMIF(C:C,"Nordic Freight",E:E). Other sheets of the same file are allowed')),
    "search": (search, "Find text in any file.", _schema(text="Text to look for")),
    "compare": (compare, "Show which typed cells change between versions of a report. These are the manual inputs.",
                _schema(report="Report name from overview, such as costs", sheet="Sheet name")),
}


def call(ws, name, args):
    """Run a tool. Returns (text, is_error)."""
    if name not in TOOLS:
        return f"No tool {name!r}", True
    fn, _, schema = TOOLS[name]
    args = args if isinstance(args, dict) else {}
    missing = [k for k in schema["required"] if not isinstance(args.get(k), str)]
    if missing:
        return f"Missing: {', '.join(missing)}", True
    try:
        return fn(ws, **{k: str(v) for k, v in args.items() if k in schema["properties"]}), False
    except ToolError as e:
        return str(e), True


# ---- the agents' final answer, and the checks it must pass ----

PLAN_SCHEMA = {
    "type": "object", "additionalProperties": False,
    "required": ["summary", "reports", "improvements", "questions"],
    "properties": {
        "summary": {"type": "string", "description": "What these files do for the business and the main point for the owner. Three sentences at most."},
        "reports": {"type": "array", "items": {
            "type": "object", "additionalProperties": False, "required": ["name", "purpose", "monthly_steps"],
            "properties": {"name": {"type": "string", "description": "Report name from overview"},
                           "purpose": {"type": "string"},
                           "monthly_steps": {"type": "array", "items": {"type": "string"}, "description": "What a person does by hand each time"}}}},
        "improvements": {"type": "array", "description": "Most valuable first", "items": {
            "type": "object", "additionalProperties": False, "required": ["title", "why", "how", "kind", "effort", "findings", "evidence"],
            "properties": {"title": {"type": "string"}, "why": {"type": "string", "description": "What goes wrong today, with real figures"},
                           "how": {"type": "string", "description": "The change, concretely"},
                           "kind": {"type": "string", "enum": ["correct", "automate", "standardise", "simplify"]},
                           "effort": {"type": "string", "enum": ["minutes", "hours", "days"]},
                           "findings": {"type": "array", "items": {"type": "string"}, "description": "Ids such as F1"},
                           "evidence": {"type": "array", "items": {"type": "string"}, "description": "Cells written as file.xlsx › Sheet!B4"}}}},
        "questions": {"type": "array", "items": {"type": "string"}, "description": "What only the people who use the files can answer"},
    },
}


def _numbers(text):
    return {float(n.replace(",", "")) for n in re.findall(r"(?<![\w.])\d[\d,]*(?:\.\d+)?", text) if n.strip(",")}


def unknown_figures(texts, seen_text):
    """Figures of 1,000 or more, or with decimals, that no tool returned."""
    known, bad = _numbers(seen_text), []
    for t in texts:
        for n in sorted(_numbers(t)):
            places = 0 if n == int(n) else len(str(n).split(".")[1])
            # A bare year is not a figure.
            if (n >= 1000 or places) and not any(round(k, places) == n for k in known) and not re.search(rf"(?<![\d,.]){int(n)}(?![\d,.]*\d)", t if 1990 <= n <= 2100 else ""):
                bad.append(f"The figure {n:,.10g} in {t[:60]!r} did not come from any tool. Use figures the tools gave you, and calc for sums")
    return bad


def check_plan(ws, plan, seen_text):
    """Reasons to send a plan back: made-up cells, findings, reports or figures. Empty means it passes."""
    bad = []
    if not isinstance(plan, dict) or any(k not in plan for k in PLAN_SCHEMA["required"]):
        return [f"The plan needs: {', '.join(PLAN_SCHEMA['required'])}"]
    try:
        for r in plan["reports"]:
            if r["name"].lower() not in ws.folder.series:
                bad.append(f"There is no report called {r['name']!r}")
        for i in plan["improvements"]:
            if not i["evidence"]:
                bad.append(f"{i['title']!r} cites no cells")
            bad += [f"{i['title']!r} cites {e!r}, which is not a filled cell in these files" for e in i["evidence"] if not ws.has_cell(e)]
            bad += [f"{i['title']!r} cites {f!r}, which is not a finding" for f in i["findings"] if ws.finding(f) is None]
        bad += unknown_figures(
            [plan["summary"], *plan["questions"], *(t for r in plan["reports"] for t in (r["purpose"], *r["monthly_steps"])),
             *(t for i in plan["improvements"] for t in (i["title"], i["why"], i["how"]))], seen_text)
    except (KeyError, TypeError, AttributeError) as e:
        bad.append(f"The plan does not follow the format: {type(e).__name__} {e}")
    return bad


def plan_text(plan):
    return json.dumps(plan, indent=2, ensure_ascii=False)
