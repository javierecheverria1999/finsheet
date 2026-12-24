"""Test the formula engine on real workbooks: recalculate every formula and compare with Excel's saved result.

    python bench/real_files.py FOLDER_OF_XLSX

Each file is taken on its own, so links to other files cannot be followed; those cells are counted apart.
"""
from __future__ import annotations

import multiprocessing as mp
import sys
import time
import warnings
from collections import Counter
from pathlib import Path

from finsheet import books, runtime
from finsheet.books import load_book, same
from finsheet.findings import analyse
from finsheet.formula import a1, refs
from finsheet.runtime import ExcelError, Run

LIMIT = 90  # seconds per file


def one(path, q):
    warnings.simplefilter("ignore")
    n, why, wrong = Counter(), Counter(), []
    try:
        b = load_book(path)
    except Exception as e:
        return q.put(("unreadable", {f"{type(e).__name__}: {str(e)[:80]}": 1}, [], []))
    f = books.Folder.__new__(books.Folder)
    f.series, f.skipped, f._python, f.path = {b.series: {"x": b}}, [], {}, Path(path).parent
    b.period = "x"
    env, compiled, rules = dict(vars(runtime)), {}, {}
    try:
        for name, sh in b.sheets.items():
            for (r, c), text in sh.formulas.items():
                n["formulas"] += 1
                src, reason = f.python(b, name, r, c)
                if src is None:
                    n["untranslated"] += 1
                    why[reason[:50]] += 1
                    continue
                if any(t[1] for t in refs(f.tree(text, b))):
                    n["external"] += 1
                    continue
                if src not in compiled:
                    compiled[src] = eval(f"lambda x, r, c: {src}", env)
                rules[b.series, name, r, c] = compiled[src]
        run = Run({(b.series, s): sh.values for s, sh in b.sheets.items()}, [])
        run.logic = rules
        for (s, name, r, c) in rules:
            saved = b.sheets[name].values.get((r, c))
            if saved is None:
                n["no saved result"] += 1
                continue
            ours = run.value(s, name, r, c)
            ours = ours.code if isinstance(ours, ExcelError) else ours
            ok = same(ours, saved, 1e-7)
            n["matched" if ok else "different"] += 1
            if not ok and len(wrong) < 6:
                wrong.append((Path(path).parent.name + "/" + Path(path).name, f"{name}!{a1(r, c)}", b.sheets[name].formulas[r, c][:90], str(ours)[:24], str(saved)[:24]))
        found, _ = analyse(f)
        q.put((n, why, wrong, [(x.kind, x.cells[0], x.detail[:230]) for x in found]))
    except Exception as e:
        import traceback
        q.put(("crash", {f"{type(e).__name__}: {str(e)[:60]} at {traceback.extract_tb(e.__traceback__)[-1].name}:{traceback.extract_tb(e.__traceback__)[-1].line}": 1}, [(str(path),)], []))


def main():
    files = sorted(Path(sys.argv[1]).rglob(sys.argv[2] if len(sys.argv) > 2 else "*.xlsx"))
    tot, why, bad, status, kinds = Counter(), Counter(), [], Counter(), Counter()
    perfect = with_formulas = 0
    samples = {}
    ctx = mp.get_context("spawn")
    todo, live = list(files), []
    while todo or live:
        while todo and len(live) < 6:
            q = ctx.Queue()
            p = ctx.Process(target=one, args=(str(todo.pop(0)), q))
            p.start()
            live.append((p, q, time.time()))
        for item in list(live):
            p, q, t = item
            res = None
            try:
                res = q.get(timeout=0.02)
            except Exception:
                if time.time() - t > LIMIT:
                    p.kill()
                    status["too slow"] += 1
                elif p.is_alive():
                    continue
                else:
                    status["process died"] += 1
            live.remove(item)
            if res is None:
                continue
            n, w, wrong, found = res
            if isinstance(n, str):
                status[n] += 1
                status.update({f"  {k}": v for k, v in w.items()})
                continue
            status["read"] += 1
            tot += n
            why += w
            bad += wrong
            with_formulas += n["formulas"] > 0
            perfect += n["formulas"] > 0 and n["matched"] == n["formulas"]
            for k, cell, d in found:
                kinds[k] += 1
                samples.setdefault(k, []).append((cell, d))
    print(f"{len(files)} files: {dict(status)}")
    compared = tot["matched"] + tot["different"]
    print(f"{with_formulas} files have formulas, {tot['formulas']:,} in all: {dict(tot)}")
    if compared:
        print(f"translated {1 - tot['untranslated'] / tot['formulas']:.2%}; of {compared:,} compared, {tot['matched'] / compared:.3%} match Excel")
        print(f"files where every formula matches: {perfect}/{with_formulas}")
    print("not translated:", why.most_common(18))
    print("findings:", dict(kinds))
    for b in bad[:45]:
        print("  DIFF", b)
    for k, v in samples.items():
        for s in v[:: max(1, len(v) // 4)][:4]:
            print("  FOUND", k, s)


if __name__ == "__main__":
    main()
