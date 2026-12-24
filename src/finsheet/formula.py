"""Translate Excel formulas into Python expressions.

`=B6-B7` in B8 becomes `x(r-2, c) - x(r-1, c)`: positions are relative to the cell, so a formula
copied across a row gives the same text every time. That text doubles as the formula's identity.
"""
from __future__ import annotations

import re

from openpyxl.utils import column_index_from_string, get_column_letter

from . import runtime


class Unsupported(Exception):
    """The formula uses something we cannot translate faithfully."""


_TOKEN = re.compile(r"""
    (?P<ws>\s+)
  | (?P<num>(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?(?![A-Za-z_(!:$]))
  | (?P<str>"(?:[^"]|"")*")
  | (?P<err>\#(?:DIV/0!|N/A|VALUE!|REF!|NAME\?|NUM!|NULL!))
  | (?P<ref>(?:(?:'(?:[^']|'')+'|(?:\[[^\]]+\])?[\w.]+)!)?
        (?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![\w(.!]))
  | (?P<fn>[A-Za-z_][\w.]*\()
  | (?P<name>[A-Za-z_\\][\w.]*)
  | (?P<op><=|>=|<>|[-+*/^&=<>%(),;{}])
""", re.X)

_BINARY = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}
_TEXT = {"LEFT", "RIGHT", "MID", "TRIM", "UPPER", "LOWER", "CONCATENATE", "CONCAT", "SUBSTITUTE", "INDEX", "VLOOKUP", "HLOOKUP", "XLOOKUP", "IF", "IFERROR", "IFNA"}
_SEES_ERRORS = {"ISBLANK", "ISNUMBER", "ISTEXT", "ISNONTEXT", "ISERROR", "ISNA", "ISERR"}
_LAZY = {"IF", "IFERROR", "IFNA", "AND", "OR"}


def _tokens(text):
    pos, out = 0, []
    while pos < len(text):
        m = _TOKEN.match(text, pos)
        if not m:
            raise Unsupported(f"cannot read {text[pos:pos + 12]!r}")
        if m.lastgroup != "ws":
            out.append((m.lastgroup, m.group()))
        pos = m.end()
    return out + [("end", "")]


def parse(formula: str, names=None):
    """Formula text to a nested tuple. `names` maps a named range, in lower case, to its address."""
    if formula == "={array formula}":
        raise Unsupported("array formula")
    toks, i = _tokens(formula.lstrip("=").strip()), 0

    def peek():
        return toks[i]

    def take(value=None):
        nonlocal i
        tok = toks[i]
        if value is not None and tok[1] != value:
            raise Unsupported(f"expected {value!r}, found {tok[1]!r}")
        i += 1
        return tok

    def expr(level=0):
        left = unary()
        while peek()[0] == "op" and _BINARY.get(peek()[1], 0) > level:
            op = take()[1]
            left = ("bin", op, left, expr(_BINARY[op]))
        return left

    def unary():
        if peek()[0] == "op" and peek()[1] in "+-":
            op = take()[1]
            inner = unary()
            return ("neg", inner) if op == "-" else inner
        node = atom()
        while peek() == ("op", "%"):
            take()
            node = ("pct", node)
        return node

    def atom():
        kind, text = take()
        if kind == "num":
            return ("num", float(text) if re.search(r"[.eE]", text) else int(text))
        if kind == "str":
            return ("str", text[1:-1].replace('""', '"'))
        if kind == "err":
            return ("err", text)
        if kind == "ref":
            return _ref(text)
        if kind == "fn":
            args = []
            if peek()[1] != ")":
                while True:
                    args.append(("none",) if peek()[1] in {",", ")"} else expr())
                    if peek()[1] != ",":
                        break
                    take()
            take(")")
            return ("fn", re.sub(r"^_xlfn\.(_xlws\.)?", "", text[:-1], flags=re.I).upper(), args)
        if kind == "name" and text.upper() in {"TRUE", "FALSE"}:
            return ("bool", text.upper() == "TRUE")
        if text == "(":
            node = expr()
            take(")")
            return ("paren", node)
        if kind == "name" and names and text.lower() in names:
            return parse(names[text.lower()])
        raise Unsupported(f"named range or syntax {text!r}" if kind == "name" else f"unexpected {text!r}")

    tree = expr()
    if peek()[0] != "end":
        raise Unsupported(f"unexpected {peek()[1]!r}")
    return tree


def _point(text):
    m = re.fullmatch(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)", text)
    return int(m[4]), column_index_from_string(m[2].upper()), bool(m[3]), bool(m[1])


def _ref(text):
    book = sheet = None
    if "!" in text:
        where, text = text.rsplit("!", 1)
        where = where[1:-1].replace("''", "'") if where.startswith("'") else where
        if m := re.fullmatch(r"(?:.*[\\/])?\[([^\]]+)\](.+)", where):
            book, sheet = m[1], m[2]
        else:
            sheet = where
    if ":" not in text:
        return ("ref", book, sheet, _point(text))
    a, b = text.split(":")
    if re.fullmatch(r"\$?[A-Za-z]+", a):  # whole columns
        ca, cb = (column_index_from_string(p.strip("$").upper()) for p in (a, b))
        return ("range", book, sheet, (1, ca, True, a[0] == "$"), (None, cb, True, b[0] == "$"))
    if re.fullmatch(r"\$?\d+", a):
        raise Unsupported("whole-row reference")
    return ("range", book, sheet, _point(a), _point(b))


def refs(tree):
    """Every reference in a parsed formula."""
    if tree[0] in {"ref", "range"}:
        yield tree
    for part in tree[1:]:
        if isinstance(part, tuple) and part and isinstance(part[0], str):
            yield from refs(part)
        elif isinstance(part, list):
            for p in part:
                yield from refs(p)


def constants(tree):
    """Rates and factors typed inside the formula: numbers it multiplies or divides by."""
    if tree[0] == "bin":
        for side in tree[2:]:
            core = side[1] if side[0] in {"paren", "pct", "neg"} else side
            if tree[1] in "*/" and core[0] == "num":
                yield core[1] / 100 if side[0] == "pct" else core[1]
            else:
                yield from constants(side)
    elif tree[0] in {"paren", "neg", "pct"}:
        yield from constants(tree[1])
    elif tree[0] == "fn" and tree[1] in {"IF", "IFERROR", "ROUND", "SUM", "MIN", "MAX", "ABS"}:
        for a in tree[2]:
            yield from constants(a)


def to_python(tree, row, col, book_name=lambda b: b):
    """Python source for the formula as seen from (row, col)."""
    def at(value, base, name, absolute):
        if value is None:
            return "None"
        if absolute:
            return str(value)
        d = value - base
        return name if d == 0 else f"{name}{d:+d}"

    def where(book, sheet):
        return (f", {sheet!r}" if sheet else "") + (f", {book_name(book)!r}" if book else "")

    def go(t):
        kind = t[0]
        if kind in {"num", "str", "bool"}:
            return repr(t[1])
        if kind == "err":
            return f"fail({t[1]!r})"
        if kind == "none":
            return "BLANK"
        if kind == "ref":
            r, c, ar, ac = t[3]
            return f"x({at(r, row, 'r', ar)}, {at(c, col, 'c', ac)}{where(t[1], t[2])})"
        if kind == "range":
            (r1, c1, ar1, ac1), (r2, c2, ar2, ac2) = t[3], t[4]
            return (f"x.range({at(r1, row, 'r', ar1)}, {at(c1, col, 'c', ac1)}, {at(r2, row, 'r', ar2)}, "
                    f"{at(c2, col, 'c', ac2)}{where(t[1], t[2])})")
        if kind == "paren":
            return f"({go(t[1])})"
        if kind == "neg":
            return f"-{scalar(t[1])}"
        if kind == "pct":
            return f"({scalar(t[1])} / 100)"
        if kind == "bin":
            a, b = scalar(t[2]), scalar(t[3])
            if t[1] in {"+", "-", "*"}:
                return f"{num(t[2], a)} {t[1]} {num(t[3], b)}" if t[1] == "*" else f"({num(t[2], a)} {t[1]} {num(t[3], b)})"
            return {"/": f"div({a}, {b})", "^": f"power({a}, {b})", "&": f"join({a}, {b})"}.get(
                t[1], f"compare({a}, {t[1]!r}, {b})")
        name, args = t[1], t[2]
        if name in _LAZY:
            parts = [scalar(a) if name not in {"AND", "OR"} else go(a) for a in args]
            if name == "IF":
                parts += ["True" if len(parts) == 1 else "False"] if len(parts) < 3 else []
                return f"({parts[1]} if truth({parts[0]}) else {parts[2]})"
            if name in {"IFERROR", "IFNA"}:
                return f"{name}(lambda: {parts[0]}, lambda: {parts[1] if len(parts) > 1 else 'BLANK'})"
        if name in _SEES_ERRORS and len(args) == 1:
            return f"{name}(lambda: {scalar(args[0])})"
        if name == "XLOOKUP" and len(args) > 4:
            raise Unsupported("XLOOKUP with match options")
        if name in {"ROW", "COLUMN"}:
            if not args:
                return "r" if name == "ROW" else "c"
            if args[0][0] == "ref":
                line, column, fixed_r, fixed_c = args[0][3]
                return at(line, row, "r", fixed_r) if name == "ROW" else at(column, col, "c", fixed_c)
        if name == "OFFSET" and 3 <= len(args) <= 5 and args[0][0] == "ref":
            line, column, fixed_r, fixed_c = args[0][3]
            rest = ", ".join(go(a) for a in args[1:])
            book, sheet = args[0][1], args[0][2]
            named = (f", sheet={sheet!r}" if sheet else "") + (f", book={book_name(book)!r}" if book else "")
            return f"x.offset({at(line, row, 'r', fixed_r)}, {at(column, col, 'c', fixed_c)}, {rest}{named})"
        name = {"RANK.EQ": "RANK", "STDEV.S": "STDEV", "VAR.S": "VAR", "STDEV.P": "STDEVP", "TRUNC": "ROUNDDOWN"}.get(name, name)
        if name not in runtime.FUNCTIONS:
            raise Unsupported(f"function {name}")
        return f"{name}({', '.join(go(a) for a in args)})"

    def num(t, src):
        texty = t[0] == "str" or t[0] == "fn" and t[1] in _TEXT or t[0] == "bin" and t[1] == "&"
        return f"num({src})" if texty else src

    def scalar(t):
        if t is not tree and (t[0] == "range" or t[0] == "paren" and t[1][0] == "range"):
            raise Unsupported("array arithmetic")
        return go(t)

    out = scalar(tree)
    return out[1:-1] if out.startswith("(") and _wraps(out) else out


def _wraps(s):
    depth = 0
    for i, ch in enumerate(s):
        depth += (ch == "(") - (ch == ")")
        if depth == 0:
            return i == len(s) - 1
    return False


def in_words(tree, label):
    """The formula with cell addresses replaced by what the cells are called."""
    def go(t):
        k = t[0]
        if k == "num":
            return f"{t[1]:,}" if t[1] == int(t[1]) else str(t[1])
        if k in {"str", "bool", "err"}:
            return f'"{t[1]}"' if k == "str" else str(t[1])
        if k == "none":
            return ""
        if k in {"ref", "range"}:
            return label(t)
        if k == "paren":
            return f"({go(t[1])})"
        if k == "neg":
            return "-" + go(t[1])
        if k == "pct":
            return go(t[1]) + "%"
        if k == "bin":
            return f"{go(t[2])} {t[1]} {go(t[3])}"
        return f"{t[1]}({', '.join(go(a) for a in t[2])})"
    return go(tree)


def a1(r, c):
    return f"{get_column_letter(c)}{r}"
