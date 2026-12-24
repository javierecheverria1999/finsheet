"""Make approved changes in copies of the workbooks, then recalculate everything and list what moved.

The assistant describes the changes as a list of simple steps. It cannot run code on the files, and the originals are
never written to. Every formula in the changed copies is worked out again and compared with the original figures.
"""
from __future__ import annotations

import re
import shutil
import zipfile
from html import escape as e
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formula.translate import Translator
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation

from . import runtime
from .books import Folder, same, split_name
from .corrections import write_copies
from .formula import a1
from .runtime import ExcelError, Run
from .tools import ToolError, show_figure, unknown_figures

YELLOW = PatternFill("solid", fgColor="FFF2CC")
STEPS = {  # what each step needs
    "correct": {"finding"}, "set": {"file", "sheet", "cell", "value"}, "fill": {"file", "sheet", "range", "formula"},
    "replace": {"file", "sheet", "range", "find", "with"}, "add_sheet": {"file", "sheet", "rows"},
    "copy": {"file", "sheet", "range", "to_file", "to_sheet", "to_cell"}, "dropdown": {"file", "sheet", "range", "source"},
    "new_file": {"file", "from"},
}


def _area(text):
    try:
        c1, r1, c2, r2 = range_boundaries(str(text).replace("$", ""))
    except (ValueError, TypeError):
        raise ToolError(f"{text!r} is not a cell or range such as B4 or B4:B11") from None
    if None in (c1, r1, c2, r2):
        raise ToolError(f"{text!r} needs row numbers, such as B4:B11")
    if (r2 - r1 + 1) * (c2 - c1 + 1) > 200_000:
        raise ToolError(f"{text!r} is too large")
    return r1, c1, r2, c2


class _Copies:
    """The open copies. Files are only opened when a step touches them."""

    def __init__(self, ws, out):
        self.ws, self.out, self.open, self.touched = ws, out, {}, {}

    def files(self, name):
        """A file name, or a report name for every period of it."""
        if (self.out / name).is_file() and Path(name).name == name:
            return [name]
        versions = self.ws.folder.series.get(name.lower())
        if not versions:
            raise ToolError(f"No file or report {name!r}")
        return [b.name for b in versions.values()]

    def book(self, name):
        if name not in self.open:
            self.open[name] = openpyxl.load_workbook(self.out / name, keep_vba=name.lower().endswith(".xlsm"))
        return self.open[name]

    def sheet(self, name, sheet):
        wb = self.book(name)
        found = next((s for s in wb.sheetnames if s.lower() == str(sheet).lower()), None)
        if found is None:
            raise ToolError(f"No sheet {sheet!r} in {name}. Sheets: {', '.join(wb.sheetnames)}")
        return wb[found]

    def write(self, name, sh, r, c, value, note=""):
        cell = sh.cell(r, c)
        if type(cell).__name__ == "MergedCell":
            raise ToolError(f"{sh.title}!{a1(r, c)} in {name} is inside a merged cell. Use its top left cell")
        old = cell.value
        if old == value and type(old) is type(value):
            return
        cell.value, cell.fill = value, YELLOW
        if note:
            cell.comment = Comment(f"{note}. Was: {old if old is not None else 'empty'}", "finsheet")
        self.touched[name, sh.title, r, c] = True

    def save(self):
        for name, wb in self.open.items():
            wb.save(self.out / name)
        self.open.clear()


def _step(copies, step, note):
    do = step["do"]
    if do == "new_file":
        name = step["file"]
        if Path(name).name != name or not re.fullmatch(r"[^/\\:*?\"<>|]+\.xls[xm]", name, re.I) or (copies.out / name).exists():
            raise ToolError(f"{name!r} must be a new .xlsx file name")
        source, = copies.files(step["from"])[-1:]
        if Path(source).suffix.lower() != Path(name).suffix.lower():
            raise ToolError(f"{name!r} must end like {source!r}")
        copies.save()
        shutil.copyfile(copies.out / source, copies.out / name)
        return
    for name in copies.files(step["file"]):
        if do == "add_sheet":
            wb = copies.book(name)
            if step["sheet"].lower() in {s.lower() for s in wb.sheetnames}:
                raise ToolError(f"{name} already has a sheet {step['sheet']!r}")
            sh = wb.create_sheet(step["sheet"])
            for r, row in enumerate(step["rows"], 1):
                for c, v in enumerate(row, 1):
                    if v is not None:
                        copies.write(name, sh, r, c, v)
                        if r == 1:
                            sh.cell(r, c).font = Font(bold=True)
            for c in range(1, max(map(len, step["rows"]), default=1) + 1):
                sh.column_dimensions[a1(1, c)[:-1]].width = 24
            continue
        sh = copies.sheet(name, step["sheet"])
        r1, c1, r2, c2 = _area(step["cell"] if do == "set" else step["range"])
        cells = [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        if do == "set":
            copies.write(name, sh, r1, c1, step["value"], note)
        elif do == "fill":
            formula = "=" + str(step["formula"]).lstrip("=")
            for r, c in cells:
                copies.write(name, sh, r, c, Translator(formula, origin=a1(r1, c1)).translate_formula(a1(r, c)), note if (r, c) == cells[0] else "")
        elif do == "replace":
            find, new, hits = str(step["find"]), str(step["with"]), 0
            # 1.08 must not match inside 11.08 or 1.085, nor Nordic inside Nordics.
            edge = lambda ch: r"(?<![\w.])" if ch else r"(?![\w]|\.\d)"  # noqa: E731
            pattern = (edge(1) if re.match(r"\w", find) else "") + re.escape(find) + (edge(0) if re.search(r"\w$", find) else "")
            for r, c in cells:
                v = sh.cell(r, c).value if r <= sh.max_row else None
                if isinstance(v, str) and re.search(pattern, v):
                    hits += 1
                    copies.write(name, sh, r, c, re.sub(pattern, lambda _: new, v), note if hits == 1 else "")
            if not hits and len(copies.files(step["file"])) == 1:
                raise ToolError(f"{find!r} is not in {sh.title}!{step['range']} of {name}")
        elif do == "dropdown":
            rule = DataValidation(type="list", formula1="=" + str(step["source"]).lstrip("="), allow_blank=True, showErrorMessage=True,
                                  errorTitle="Not on the list", error="Choose a name from the list, or add it to the list first.")
            rule.add(step["range"])
            sh.add_data_validation(rule)


def calculate(folder, original=None):
    """Work out every cell of a folder. Returns ({(file, sheet, r, c): value}, [cells that could not be worked out])."""
    values, unknown, compiled = {}, [], {}
    env = dict(vars(runtime))
    for period in folder.periods:
        run, here = Run(folder.saved_sheets(period), []), []
        for series in folder.series:
            b = folder.at(series, period)
            if b is None:
                continue
            count = b.period == period or period == folder.periods[0]
            for name, sh in b.sheets.items():
                for (r, c), text in sh.formulas.items():
                    src, _ = folder.python(b, name, r, c)
                    if src is None:
                        # Keep Excel's own result when the formula is untouched; otherwise say it is unknown.
                        o = original.book(b.name) if original else None
                        o = o.sheets.get(name) if o else None
                        if o and o.formulas.get((r, c)) == text:
                            run.sheets[series, name] = {**run.sheets[series, name], (r, c): o.values.get((r, c))}
                        if count:
                            unknown.append((b.name, name, r, c))
                        continue
                    if src not in compiled:
                        compiled[src] = eval(f"lambda x, r, c: {src}", env)
                    run.logic[series, name, r, c] = compiled[src]
                if count:
                    here.append((b, name, sh))
        for b, name, sh in here:
            for r, c in sh.values.keys() | sh.formulas.keys():
                v = run.value(b.series, name, r, c)
                values[b.name, name, r, c] = v.code if isinstance(v, ExcelError) else v
    return values, unknown


def _losses(path):
    """Things openpyxl does not carry over, so the person can be told."""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
    kinds = {"charts": "xl/charts/", "pictures": "xl/media/", "pivot tables": "xl/pivotTables/", "slicers": "xl/slicers/"}
    return [k for k, prefix in kinds.items() if any(n.startswith(prefix) for n in names)]


def deliver(ws, plan, out, known):
    """Carry out the steps. `plan` is {"changes": [{"title", "steps": [...]}], "handover": [...]}. Returns the record for the page."""
    if not isinstance(plan, dict) or not isinstance(plan.get("changes"), list) or not plan["changes"]:
        raise ToolError('Give {"changes": [{"title": "...", "steps": [...]}], "handover": ["..."]}')
    texts = [str(t) for t in plan.get("handover", [])]
    for ch in plan["changes"]:
        if not isinstance(ch, dict) or not ch.get("title") or not isinstance(ch.get("steps"), list):
            raise ToolError("Each change needs a title and a list of steps")
        texts.append(str(ch["title"]))
        for s in ch["steps"]:
            do = s.get("do") if isinstance(s, dict) else None
            if do not in STEPS:
                raise ToolError(f"Unknown step {do!r}. Steps: {', '.join(STEPS)}")
            if missing := STEPS[do] - s.keys():
                raise ToolError(f"The step {do!r} in {ch['title']!r} needs: {', '.join(sorted(missing))}")
            texts += [str(s[k]) for k in ("value", "formula", "with", "rows") if k in s]
    if bad := unknown_figures(texts, known):
        raise ToolError("\n- ".join(["Some figures are not from the files:", *bad]))

    out, draft = Path(out), Path(out).with_name("draft")
    shutil.rmtree(draft, ignore_errors=True)
    draft.mkdir(parents=True)
    try:
        for b in ws.folder.books:
            shutil.copyfile(b.path, draft / b.name)
        copies, steps = _Copies(ws, draft), [(ch["title"], s) for ch in plan["changes"] for s in ch["steps"]]
        ids = [s["finding"] for _, s in steps if s["do"] == "correct"]
        if ids:
            write_copies(ws, ids, draft)
            for i in ids:
                for series, period, sheet, r, c, _ in ws.finding(i).fixes:
                    copies.touched[ws.folder.series[series][period].name, sheet, r, c] = True
        for title, s in steps:
            if s["do"] not in {"correct", "copy"}:
                try:
                    _step(copies, s, title)
                except (KeyError, TypeError, ValueError, AttributeError) as x:
                    raise ToolError(f"The step {s['do']!r} in {title!r} did not work: {type(x).__name__}: {x}") from None
        copies.save()

        # Copied figures come last, from the recalculated files. Repeat until nothing moves, as one copy can feed another.
        pastes = [(t, s) for t, s in steps if s["do"] == "copy"]
        values, unknown = calculate(Folder(draft), ws.folder)
        for _ in range(4 if pastes else 0):
            moved = False
            for title, s in pastes:
                source, target = copies.files(s["file"]), copies.files(s["to_file"])
                if len(source) != 1 or len(target) != 1:
                    # Report names: pair the files of the same period.
                    by = {split_name(Path(f).stem)[1]: f for f in source}
                    pairs = [(by[p], f) for f in target if (p := split_name(Path(f).stem)[1]) in by]
                else:
                    pairs = [(source[0], target[0])]
                if not pairs:
                    raise ToolError(f"No files of the same month to copy between in {title!r}")
                r1, c1, r2, c2 = _area(s["range"])
                tr, tc, *_ = _area(s["to_cell"])
                for a, b in pairs:
                    from_sheet = copies.sheet(a, s["sheet"]).title
                    to = copies.sheet(b, s["to_sheet"])
                    for r in range(r1, r2 + 1):
                        for c in range(c1, c2 + 1):
                            v, k = values.get((a, from_sheet, r, c)), (b, to.title, tr + r - r1, tc + c - c1)
                            if (a, from_sheet, r, c) in unknown or isinstance(v, str) and v in runtime.ERRORS:
                                raise ToolError(f"{from_sheet}!{a1(r, c)} in {a} has no usable result to copy")
                            if v is not None and not same(v, values.get(k)):
                                copies.write(b, to, *k[2:], str(v) if isinstance(v, str) else v, title if (r, c) == (r1, c1) else "")
                                moved = True
            copies.save()
            if not moved:
                break
            values, unknown = calculate(Folder(draft), ws.folder)

        changed, errors, kept, new_folder = [], [], 0, Folder(draft)
        for (file, sheet, r, c), v in sorted(values.items(), key=lambda x: str(x[0])):
            o = ws.folder.book(file)
            o = o.sheets.get(sheet) if o else None
            old = o.values.get((r, c)) if o else None
            if isinstance(v, str) and v in runtime.ERRORS and not (isinstance(old, str) and old in runtime.ERRORS):
                errors.append(f"{file} › {sheet}!{a1(r, c)} now shows {v}")
            if o is None:
                continue
            is_figure = (r, c) in o.formulas or isinstance(old, (int, float))
            if same(old, v):
                kept += is_figure
            elif (file, sheet, r, c) not in unknown:
                label = new_folder.book(file).sheets[sheet].label(r, c) if new_folder.book(file) else a1(r, c)
                changed.append([label, f"{file} › {sheet}!{a1(r, c)}", show_figure(old), show_figure(v),
                                (r, c) in o.formulas])
        if errors:
            raise ToolError("Not delivered, because these cells would show errors:\n- " + "\n- ".join(errors[:20]))
        used = {k[0] for k in copies.touched} | {p.name for p in draft.iterdir()} - {b.name for b in ws.folder.books}
        if not used:
            raise ToolError("These steps change nothing")
        unchecked = [f"{f} › {s}!{a1(r, c)}" for f, s, r, c in unknown if (f, s, r, c) in copies.touched]
        losses = [f"{b.name}: {', '.join(x)}" for b in ws.folder.books if b.name in used and (x := _losses(b.path))]
        for p in draft.iterdir():
            if p.name not in used:
                p.unlink()
        record = {"changes": [c["title"] for c in plan["changes"]], "handover": [str(t) for t in plan.get("handover", [])],
                  "files": sorted(used), "figures": changed, "kept": kept, "edited": len(copies.touched), "unchecked": unchecked, "losses": losses}
        (draft / "What changed.html").write_text(summary(record), "utf-8")
        shutil.rmtree(out, ignore_errors=True)
        draft.replace(out)
        return record
    finally:
        shutil.rmtree(draft, ignore_errors=True)


def summary(rec):
    from .report import CSS, _table
    items = lambda xs: "<ul>" + "".join(f"<li>{e(x)}</li>" for x in xs) + "</ul>"  # noqa: E731
    out = [f"<!DOCTYPE html><html lang=en><head><meta charset=utf-8><meta name=viewport content='width=device-width,initial-scale=1'><title>What changed</title><style>{CSS}</style></head><body><main>",
           "<h1>What changed in your Excel files</h1>", f"<p class=soft>{len(rec['figures']):,} figures changed. {rec['kept']:,} were recalculated or compared and are exactly as before.</p>",
           "<h2>Changes made</h2>", items(rec["changes"])]
    if rec["handover"]:
        out += ["<h2>What to do from now on</h2>", items(rec["handover"])]
    if rec["figures"]:
        out += ["<h2>Every figure that changed</h2>", _table(["Figure", "Where", "Before", "After"],
                [(e(a), f"<code>{e(b)}</code>", e(x), e(y)) for a, b, x, y, _ in rec["figures"]], (2, 3))]
    if rec["unchecked"]:
        out += ["<h2>Check these yourself</h2><p>These formulas use something that could not be recalculated here.</p>", items(rec["unchecked"])]
    if rec["losses"]:
        out += ["<h2>Not carried over</h2><p>These are missing from the changed copies. Copy them across from your originals.</p>", items(rec["losses"])]
    out.append("<p class=soft>Changed cells are yellow. Open each file in Excel and save it once so it stores the new results. Your original files were not touched.</p></main></body></html>")
    return "\n".join(out)
