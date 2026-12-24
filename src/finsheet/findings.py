"""Find problems and manual steps by comparing cells. No AI: every finding is a fact about named cells."""
from __future__ import annotations

import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field

from .books import Folder, same
from .formula import a1, constants, refs
from .connections import name_findings_data, shared_lists
from .mapper import normalise
from .runtime import ERRORS

TITLES = {
    "typed_over": "Formula replaced by a typed number",
    "odd_formula": "Formula differs from its neighbours",
    "short_total": "Total misses a row",
    "stale_copy": "Pasted figure no longer matches its source",
    "manual_copy": "Figures copied by hand between files",
    "two_definitions": "Same name, different numbers",
    "name_mismatch": "Same thing, spelled differently",
    "not_in_list": "Missing from the master list",
    "buried_number": "Fixed number buried in a formula",
    "error_cell": "Cell shows an error",
    "unused_sheet": "Sheet nothing uses",
}
WRONG = {"typed_over", "odd_formula", "short_total", "stale_copy", "error_cell"}  # these can make a figure wrong


@dataclass
class Finding:
    kind: str
    cells: list          # "file › Sheet!A1"
    detail: str
    fixes: list = field(default_factory=list)  # (series, period, sheet, row, col, formula text or ("copy", ...))
    id: str = ""

    @property
    def title(self):
        return TITLES[self.kind]


@dataclass
class Handoff:
    """A block pasted every period from one file into another."""
    src: tuple  # (series, sheet, row, col) of the first cell
    dst: tuple
    size: int   # rows


def _translate(folder, book, sheet, src, dst):
    """The formula at src, moved to dst as Excel's copy and paste would."""
    from openpyxl.formula.translate import Translator
    return Translator(book.sheets[sheet].formulas[src], origin=a1(*src)).translate_formula(a1(*dst))


def _fmt(v):
    return f"{v:,.2f}".rstrip("0").rstrip(".") if isinstance(v, (int, float)) else str(v)


def handoffs(folder: Folder) -> list[Handoff]:
    votes, checked = Counter(), {}
    for period in folder.periods:
        index = defaultdict(list)
        books = [(s, b) for s in folder.series if (b := folder.at(s, period))]
        for s, b in books:
            for name, sh in b.sheets.items():
                for (r, c), v in sh.values.items():
                    run = tuple(sh.values.get((r + i, c)) for i in range(3))
                    if all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in run) and len(set(run)) == 3:
                        index[tuple(round(x, 6) for x in run)].append((s, name, r, c))
        for s, b in books:
            for name, sh in b.sheets.items():
                for (r, c) in sh.values:
                    run = tuple(sh.typed(r + i, c) for i in range(3))
                    if None in run or len(set(run)) < 3:
                        continue
                    for (s2, n2, r2, c2) in index.get(tuple(round(x, 6) for x in run), ()):
                        if s2 != s:
                            votes[(s2, n2, r2 - r, c2 - c), (s, name, c)] += 1
                            checked.setdefault(((s2, n2, r2 - r, c2 - c), (s, name, c)), set()).add((period, r))
    out, taken = [], set()
    for (src, dst), n in votes.most_common():
        s2, n2, dr, dc = src
        s, name, c = dst
        shared = [p for p in folder.periods if folder.at(s, p) and folder.at(s2, p)]
        seen = {p for p, _ in checked[src, dst]}
        if len(seen) * 2 < len(shared) or (s, name, c) in taken:
            continue
        # When both files hold typed copies, call the one with formulas (or the longer list) the source.
        rows = {r + i for _, r in checked[src, dst] for i in range(3)}
        latest = folder.at(s, shared[-1]).sheets.get(name)
        source = folder.at(s2, shared[-1]).sheets.get(n2)
        if latest is None or source is None:
            continue
        top, bottom = min(rows), max(rows)

        def pair(r):
            return latest.typed(r, c) is not None and isinstance(source.values.get((r + dr, c + dc)), (int, float))
        while pair(top - 1):
            top -= 1
        while pair(bottom + 1):
            bottom += 1
        if (s2, n2, c + dc) in taken and not source.formulas:
            continue
        taken.add((s, name, c))
        out.append(Handoff((s2, n2, top + dr, c + dc), (s, name, top, c), bottom - top + 1))
    return out


def analyse(folder: Folder):
    """All findings, most serious first, plus the hand-offs between files."""
    links = handoffs(folder)
    found = (_typed_over(folder) + _odd_formulas(folder) + _short_totals(folder) + _copies(folder, links)
             + name_findings(folder, shared_lists(folder)) + _errors(folder) + _definitions(folder, links) + _buried(folder) + _unused(folder, links))
    order = list(TITLES)
    found.sort(key=lambda f: (f.kind not in WRONG, order.index(f.kind)))
    for i, f in enumerate(found, 1):
        f.id = f"F{i}"
    return found, links


def _typed_over(folder):
    out = []
    for series, versions in folder.series.items():
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                for (r, c) in sh.values:
                    v = sh.typed(r, c)
                    if v is None:
                        continue
                    others = [(p, o) for p, o in versions.items() if p != period and name in o.sheets]
                    had = [(p, o) for p, o in others if (r, c) in o.sheets[name].formulas]
                    if had and len(had) * 2 > len(others):
                        near = had[-1][1]
                        if near.sheets[name].label(r, c) != sh.label(r, c):
                            continue  # the layout moved; this is a different line
                        out.append(Finding("typed_over", [b.cell(name, r, c)],
                                           f'"{sh.label(r, c)}" is typed in as {_fmt(v)}. In {", ".join(p for p, _ in had)} '
                                           f"it was calculated: {folder.words(near, name, r, c)}",
                                           [(series, period, name, r, c, near.sheets[name].formulas[r, c])]))
                if len(versions) == 1:
                    out += _typed_in_line(folder, series, period, b, name, sh)
    return out


def _typed_in_line(folder, series, period, b, name, sh):
    """A few typed numbers inside a long line of one repeated formula."""
    out, done = [], set()
    for dr, dc in ((0, 1), (1, 0)):
        for start in sorted(sh.formulas):
            src = folder.python(b, name, *start)[0]
            if src is None or (start, dr) in done:
                continue
            same_, typed, (r, c) = [start], [], start
            while True:
                r, c = r + dr, c + dc
                if (r, c) in sh.formulas and folder.python(b, name, r, c)[0] == src:
                    same_.append((r, c))
                elif sh.typed(r, c) is not None:
                    typed.append((r, c))
                else:
                    break
            done |= {(k, dr) for k in same_}
            typed = [k for k in typed if start < k < same_[-1] and sh.values[k] != 0]
            if len(same_) < 6 or not typed or len(typed) > max(1, len(same_) // 6):
                continue
            k = typed[0]
            out.append(Finding("typed_over", [b.cell(name, *t) for t in typed],
                               f'"{sh.label(*k)}" is typed in as {_fmt(sh.values[k])}, but the {len(same_)} cells in line with it '
                               f"are calculated: {folder.words(b, name, *same_[0])}"
                               + (f". {len(typed) - 1} more on this line" if len(typed) > 1 else ""),
                               [(series, period, name, *t, _translate(folder, b, name, same_[0], t)) for t in typed]))
    return out


def _lines(sh, folder, b, name):
    """Runs of neighbouring formula cells, across and down."""
    for dr, dc in ((0, 1), (1, 0)):
        for (r, c) in sorted(sh.formulas):
            if (r - dr, c - dc) in sh.formulas:
                continue
            run = []
            while (r, c) in sh.formulas:
                run.append((r, c))
                r, c = r + dr, c + dc
            if len(run) >= 4:
                yield run


def _odd_formulas(folder):
    hits = defaultdict(list)
    for series, versions in folder.series.items():
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                for run in _lines(sh, folder, b, name):
                    src = [folder.python(b, name, *cell)[0] for cell in run]
                    common, n = Counter(src).most_common(1)[0]
                    odd = [i for i, s in enumerate(src) if s != common]
                    if common is None or len(odd) != 1 or n < 4:
                        continue
                    i = odd[0]
                    tree = folder.tree(sh.formulas[run[i]], b)
                    # The first and last cells of a line are often meant to be different: an opening balance, a total.
                    if i in (0, len(run) - 1) or n < 5 or tree is None or "#REF!" in sh.formulas[run[i]]:
                        continue
                    if re.search(r"total|ytd|sum|average", sh.label(*run[i]), re.I):
                        continue
                    model = run[i - 1] if i else run[1]
                    hits[series, name, run[i]].append((period, b, model))
    out = []
    for (series, name, cell), seen in hits.items():
        _, b, model = seen[-1]
        sh = b.sheets[name]
        fixes = [(series, p, name, *cell, _translate(folder, bk, name, m, cell)) for p, bk, m in seen]
        out.append(Finding("odd_formula", [bk.cell(name, *cell) for _, bk, _ in seen],
                           f'"{sh.label(*cell)}" is calculated as {folder.words(b, name, *cell)}, while the cells next to it '
                           f"use {folder.words(b, name, *model)}", fixes))
    return out


def _short_totals(folder):
    hits = defaultdict(list)
    for series, versions in folder.series.items():
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                for (r, c), text in sh.formulas.items():
                    tree = folder.tree(text, b)
                    if not tree or tree[:2] != ("fn", "SUM") or len(tree[2]) != 1 or tree[2][0][0] != "range":
                        continue
                    _, book, sheet, (r1, c1, *_), (r2, c2, *_) = tree[2][0]
                    if book or sheet or c1 != c or c2 != c or r2 is None or not r2 < r - 1:
                        continue
                    missed = [q for q in range(r2 + 1, r) if isinstance(sh.values.get((q, c)), (int, float))]
                    if not 1 <= len(missed) <= 3 or missed != list(range(r2 + 1, r)) or r2 - r1 < 1:
                        continue
                    if not all(sh.row_label(q, c) for q in missed) or not any(sh.values[q, c] for q in missed):
                        continue
                    if any(re.match(r"(sub)?total", sh.row_label(q, c), re.I) for q in missed):
                        continue
                    hits[series, name, r, c].append((period, b, r1, missed))
    out = []
    for (series, name, r, c), seen in hits.items():
        _, b, _, missed = seen[-1]
        sh = b.sheets[name]
        what = ", ".join(f'"{sh.row_label(q, c)}" ({_fmt(sh.values[q, c])})' for q in missed)
        out.append(Finding("short_total", [bk.cell(name, r, c) for _, bk, _, _ in seen],
                           f'"{sh.label(r, c)}" adds {sh.formulas[r, c][5:-1]} and leaves out {what}',
                           [(series, p, name, r, c, f"=SUM({a1(r1, c)}:{a1(m[-1], c)})") for p, _, r1, m in seen]))
    return out


def _copies(folder, links):
    out = []
    for h in links:
        (s2, n2, r2, c2), (s, n, r, c) = h.src, h.dst
        cells, stale = [], []
        for period, b in folder.series[s].items():
            src = folder.at(s2, period or folder.periods[-1])
            if not src or n not in b.sheets or n2 not in src.sheets:
                continue
            cells.append(f"{b.cell(n, r, c)}:{a1(r + h.size - 1, c)}")
            for i in range(h.size):
                have, want = b.sheets[n].typed(r + i, c), src.sheets[n2].values.get((r2 + i, c2))
                if have is not None and isinstance(want, (int, float)) and not same(have, want, 1e-6):
                    stale.append((period, b, src, i, have, want))
        first = next(iter(folder.series[s].values()))
        out.append(Finding("manual_copy", cells,
                           f'Every period {h.size} figures ("{first.sheets[n].label(r, c)}" and below) are pasted from '
                           f"{s2} › {n2}!{a1(r2, c2)}:{a1(r2 + h.size - 1, c2)} into {s} › {n}"))
        for period, b, src, i, have, want in stale:
            out.append(Finding("stale_copy", [b.cell(n, r + i, c), src.cell(n2, r2 + i, c2)],
                               f'"{b.sheets[n].label(r + i, c)}" is {_fmt(have)} in {b.name}, but its source now says {_fmt(want)}',
                               [(s, period, n, r + i, c, ("copy", s2, n2, r2 + i, c2))]))
    return out


def name_findings(folder, shared):
    return [Finding(kind, cells, detail) for kind, cells, detail in name_findings_data(folder, shared)]


def _errors(folder):
    out = []
    for b in folder.books:
        for name, sh in b.sheets.items():
            bad = [k for k, v in sh.values.items() if isinstance(v, str) and v in ERRORS]
            if bad:
                r, c = bad[0]
                out.append(Finding("error_cell", [b.cell(name, *k) for k in bad],
                                   f'"{sh.label(r, c)}" shows {sh.values[r, c]}'
                                   + (f" and {len(bad) - 1} more cells on {name} show errors" if len(bad) > 1 else "")))
    return out


def _definitions(folder, links):
    """The same label calculated in two files, giving different numbers for the same period."""
    pasted = {(h.dst[0], h.dst[1], h.dst[2] + i, h.dst[3]) for h in links for i in range(h.size)}
    where = defaultdict(lambda: defaultdict(dict))
    for series, versions in folder.series.items():
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                if sh.is_list:
                    continue
                for (r, c) in sorted(sh.formulas):
                    v, label = sh.values.get((r, c)), normalise(sh.row_label(r, c))
                    if isinstance(v, (int, float)) and label not in {"", "total", "subtotal", "difference", "check"} \
                            and (series, name, r, c) not in pasted:
                        # The first calculated figure on a line is the headline one.
                        where[label][series, name].setdefault(period, (v, b, r, c))
    out = []
    for label, places in where.items():
        keys = list(places)
        for i, a in enumerate(keys):
            for z in keys[i + 1:]:
                shared = sorted(set(places[a]) & set(places[z]))
                differ = [p for p in shared if not same(places[a][p][0], places[z][p][0], 1e-6)]
                if a[0] == z[0] or not differ or len(differ) < len(shared):
                    continue
                p = differ[-1]
                (va, ba, ra, ca), (vz, bz, rz, cz) = places[a][p], places[z][p]
                out.append(Finding("two_definitions", [ba.cell(a[1], ra, ca), bz.cell(z[1], rz, cz)],
                                   f'"{ba.sheets[a[1]].row_label(ra, ca)}" for {p} is {_fmt(va)} in {ba.name} '
                                   f"({folder.words(ba, a[1], ra, ca)}) but {_fmt(vz)} in {bz.name} "
                                   f"({folder.words(bz, z[1], rz, cz)})"))
    return out


def _buried(folder, enough=5):
    """A rate or price typed inside many formulas, so changing it means editing each one."""
    seen = defaultdict(list)
    for series, versions in folder.series.items():
        for period, b in versions.items():
            for name, sh in b.sheets.items():
                for (r, c), text in sh.formulas.items():
                    tree = folder.tree(text, b)
                    for k in set(constants(tree)) if tree else ():
                        if k not in {0, 1, 2, 4, 10, 12, 52, 100, 365, 360, 1000, 1_000_000}:
                            seen[series, name, k].append((period, b, r, c))
    out = []
    for (series, name, k), cells in seen.items():
        _, b, r, c = cells[-1]
        n = Counter(p for p, *_ in cells)
        if max(n.values()) < enough:
            continue
        out.append(Finding("buried_number", [b.cell(name, r, c)],
                           f"{k:g} is typed inside {max(n.values())} formula{'s' if max(n.values()) > 1 else ''} on {series} › {name} "
                           f'("{b.sheets[name].label(r, c)}" = {folder.words(b, name, r, c)})'
                           + (f" and has not changed in {len(n)} periods" if len(n) > 1 else "")))
    return out


def _unused(folder, links):
    out = []
    for series, versions in folder.series.items():
        used = {h.src[1] for h in links if h.src[0] == series} | {h.dst[1] for h in links if h.dst[0] == series}
        names = set.intersection(*(set(b.sheets) for b in versions.values()))
        for b in versions.values():
            for sh in b.sheets.values():
                for text in sh.formulas.values():
                    tree = folder.tree(text, b)
                    if tree is None:  # might point anywhere
                        used |= {n for n in b.sheets if n in text}
                    else:
                        used |= {t[2] for t in refs(tree) if t[2] and not t[1]}
        used = {u.lower() for u in used}
        for name in sorted(names):
            sheets = [b.sheets[name] for b in versions.values()]
            if name.lower() in used or any(s.formulas for s in sheets) or not sheets[0].values or len(versions) < 2:
                continue
            if all(s.values == sheets[0].values for s in sheets):
                out.append(Finding("unused_sheet", [f"{b.name} › {name}" for b in versions.values()],
                                   f'"{name}" in {series} is the same in all {len(versions)} files and no formula refers to it'))
    return out
