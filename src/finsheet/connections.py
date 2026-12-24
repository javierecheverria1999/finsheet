"""How the workbooks connect. Each link says whether the files state it or we inferred it, and why."""
from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

from rapidfuzz import fuzz

from .books import Folder, split_name
from .formula import a1, refs
from .periods import fold
from .runtime import ERRORS

_COMPANY = re.compile(r"\b(ltd|limited|inc|llc|plc|gmbh|sa de cv|s ?a|co|company|corp|corporation|bv|srl)\b")
_NOT_NAMES = {"yes", "no", "n/a", "na", "tbc", "tbd", "open", "closed", "done", "pending", "total"}


@dataclass
class Column:
    """A column of names or codes: suppliers, staff, products, order numbers."""
    series: str
    sheet: str
    header: str
    col: int
    cells: dict  # value -> first cell

    @property
    def place(self):
        return f"{self.series} › {self.sheet} › {self.header}"


@dataclass
class Link:
    kind: str      # formula, pasted or shared names
    basis: str     # stated or inferred
    a: str
    b: str
    why: str


def key(value) -> str:
    """'Oakridge Packaging Ltd.' and 'OAKRIDGE PACKAGING' become the same."""
    t = re.sub(r"[^a-z0-9]+", " ", fold(value)).strip()
    return re.sub(r"\s+", " ", _COMPANY.sub(" ", t)).strip() or t


def columns(folder: Folder):
    out = []
    for series, versions in folder.series.items():
        b = list(versions.values())[-1]
        for name, sh in b.sheets.items():
            if not sh.visible:
                continue
            by_col = defaultdict(dict)
            top = sh.header_row or 0
            for (r, c) in sorted(sh.values):
                v = sh.values[r, c]
                if r > top and isinstance(v, str) and (r, c) not in sh.formulas and 2 <= len(v.strip()) <= 60 and v not in ERRORS:
                    by_col[c].setdefault(v.strip(), a1(r, c))
            for c, cells in by_col.items():
                cells = {v: ref for v, ref in cells.items() if fold(v) not in _NOT_NAMES and not re.match(r"(sub)?total\b", v, re.I)}
                if len(cells) >= 4:
                    head = str(sh.values.get((top, c)) or "").strip() if top else ""
                    out.append(Column(series, name, head or "first column" if c == 1 else head or f"column {a1(1, c)[:-1]}", c, cells))
    return out


def shared_lists(folder: Folder):
    """Pairs of columns in different places that hold the same names."""
    cols, out = columns(folder), []
    keyed = [{key(v): v for v in c.cells} for c in cols]
    for i, a in enumerate(cols):
        for j in range(i + 1, len(cols)):
            b = cols[j]
            if (a.series, a.sheet) == (b.series, b.sheet):
                continue
            both = keyed[i].keys() & keyed[j].keys()
            if len(both) >= 4 and len(both) >= 0.6 * min(len(keyed[i]), len(keyed[j])):
                out.append((a, b, both))
    return out


def _master(folder, c: Column):
    """A plain list where each name appears once, such as a supplier list: no formulas, no month in the file name."""
    versions = folder.series[c.series]
    sh = list(versions.values())[-1].sheets[c.sheet]
    filled = sum(1 for (r, k), v in sh.values.items() if k == c.col and r > (sh.header_row or 0) and isinstance(v, str))
    return len(versions) == 1 and not sh.formulas and c.col <= 2 and filled == len(c.cells)


def name_findings_data(folder: Folder, shared):
    """Spelling differences between lists that should match, and names missing from a master list."""
    seen, out = set(), []

    def cell(c, v):
        return f"{list(folder.series[c.series].values())[-1].name} › {c.sheet}!{c.cells[v]}"

    def plain(v):  # Excel's own lookups ignore case
        return " ".join(v.split()).lower() if v == v.strip() else v.lower()

    for a, b, both in shared:
        ka, kb = {key(v): v for v in a.cells}, {key(v): v for v in b.cells}
        pairs = [(ka[k], kb[k]) for k in both if plain(ka[k]) != plain(kb[k])
                 and plain(ka[k]) not in map(plain, b.cells) and plain(kb[k]) not in map(plain, a.cells)]
        for xs, ys, flip in ((ka, kb, False), (kb, ka, True)):
            for x in xs:
                if x in both or len(x) < 6 or len(x) > 40 or re.search(r"\d", x):
                    continue
                score, y = max(((fuzz.ratio(x, y), y) for y in ys if len(y.split()) == len(x.split())), default=(0, ""))
                # Every word must be close: "Power East" and "Power West" are different things.
                if score >= 90 and all(fuzz.ratio(w, v) >= 80 for w, v in zip(x.split(), y.split())):
                    pairs.append((ys[y], xs[x]) if flip else (xs[x], ys[y]))
        new = [p for p in dict.fromkeys(pairs) if frozenset(p) not in seen]
        seen |= {frozenset(p) for p in new}
        if new:
            out.append(("name_mismatch", [cell(c, v) for p in new for c, v in zip((a, b), p)],
                        "; ".join(f'"{x}" and "{y}"' for x, y in new[:5]) + (f" and {len(new) - 5} more" if len(new) > 5 else "")
                        + f" look like the same thing, in {a.place} and {b.place}. Lookups and totals by name will miss them"))
        for m, o, km, ko in ((a, b, ka, kb), (b, a, kb, ka)):
            if not _master(folder, m) or _master(folder, o):
                continue
            paired = {v for p in pairs for v in p}
            missing = [ko[k] for k in ko if k not in km and ko[k] not in paired and (ko[k], m.place) not in seen]
            if missing and len(missing) <= 0.4 * len(ko):
                seen |= {(v, m.place) for v in missing}
                out.append(("not_in_list", [cell(o, v) for v in missing],
                            f"{', '.join(repr(v) for v in missing[:6])} used in {o.place} but not in the list {m.place}"))
    return out


def connections(folder: Folder, handoffs) -> list[Link]:
    out, seen = [], set()
    for series, versions in folder.series.items():
        for b in versions.values():
            for name, sh in b.sheets.items():
                for text in sh.formulas.values():
                    if "[" not in text:
                        continue
                    tree = folder.tree(text, b)
                    for t in refs(tree) if tree else ():
                        if t[1]:
                            file = b.links.get(t[1], t[1])
                            target = split_name(Path(file).stem)[0]
                            if (series, target) not in seen:
                                seen.add((series, target))
                                have = "" if target in folder.series else ". That file is not in the folder"
                                out.append(Link("formula", "stated", f"{target} › {t[2]}", f"{series} › {name}",
                                                f"a formula in {b.name} reads {file}{have}"))
    for h in handoffs:
        (s2, n2, *_), (s, n, *_) = h.src, h.dst
        out.append(Link("pasted", "inferred", f"{s2} › {n2}", f"{s} › {n}",
                        f"the same {h.size} figures appear in both, period after period"))
    # Lists that share names, gathered into one link per kind of thing: suppliers, staff, regions.
    groups = []
    for a, b, both in shared_lists(folder):
        hit = [g for g in groups if a.place in g[0] or b.place in g[0]]
        merged = ({a.place, b.place}.union(*(g[0] for g in hit)), set(both).union(*(g[1] for g in hit)))
        groups = [g for g in groups if g not in hit] + [merged]
    for places, names in groups:
        places, names = sorted(places), sorted(names)
        out.append(Link("shared names", "inferred", places[0], "; ".join(places[1:]),
                        f"{len(names)} names in common, such as {', '.join(names[:3])}"))
    return out
