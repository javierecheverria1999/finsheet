"""Text in a workbook must never become code that runs here.

Formulas are translated to Python. Before any of it runs, it is checked against a short list of what a calculation needs.
"""
from __future__ import annotations

import ast

from . import runtime


class Unsafe(ValueError):
    """Shown to the person."""


_WORDS = set(runtime.FUNCTIONS) | {"IFERROR", "IFNA", "BLANK", "compare", "div", "fail", "join", "num", "power", "truth", "x", "r", "c"}
_METHODS = {"range", "offset"}
_SHAPES = (ast.Expression, ast.BinOp, ast.UnaryOp, ast.Compare, ast.IfExp, ast.Call, ast.Lambda, ast.arguments, ast.arg, ast.keyword,
           ast.Constant, ast.Load, ast.Add, ast.Sub, ast.Mult, ast.Div, ast.USub, ast.UAdd, ast.cmpop)
_REFUSED = "Text in these files could not be turned into safe code, so nothing was run"


def _only_calculates(tree):
    """Only cells, numbers, text and Excel's functions: no imports, no attributes, no Python built-ins."""
    for n in ast.walk(tree):
        if isinstance(n, ast.Name):
            ok = n.id in _WORDS
        elif isinstance(n, ast.Attribute):
            ok = isinstance(n.value, ast.Name) and n.value.id == "x" and n.attr in _METHODS
        else:
            ok = isinstance(n, _SHAPES)
        if not ok:
            raise Unsafe(_REFUSED)


def compile_formula(source):
    """The function (x, r, c) for one translated formula, after checking that it can only calculate."""
    try:
        tree = ast.parse(f"lambda x, r, c: {source}", mode="eval")
    except SyntaxError:
        raise Unsafe(_REFUSED) from None
    if not isinstance(tree.body, ast.Lambda):
        raise Unsafe(_REFUSED)
    _only_calculates(tree)
    return eval(compile(tree, "formula", "eval"), dict(vars(runtime)))


def check_pipeline(source):
    """Raise unless a generated pipeline is only rules: @rule(...) def name(x, r, c): "words"; return a formula."""
    try:
        body = ast.parse(source).body
    except SyntaxError:
        raise Unsafe(_REFUSED) from None
    for i, n in enumerate(body):
        if i == 0 and isinstance(n, ast.Expr) and isinstance(n.value, ast.Constant):
            continue
        if isinstance(n, ast.ImportFrom) and n.module == "finsheet.runtime" and n.level == 0:
            continue
        if ast.unparse(n) == "if __name__ == '__main__':\n    from finsheet.pipeline import main\n    main(__file__)":
            continue
        if not (isinstance(n, ast.FunctionDef) and len(n.decorator_list) == 1 and n.returns is None and ast.unparse(n.args) == "x, r, c"):
            raise Unsafe(_REFUSED)
        mark, lines = n.decorator_list[0], n.body
        if not (isinstance(mark, ast.Call) and isinstance(mark.func, ast.Name) and mark.func.id == "rule" and len(lines) == 2
                and isinstance(lines[0], ast.Expr) and isinstance(lines[0].value, ast.Constant)
                and isinstance(lines[1], ast.Return) and lines[1].value is not None):
            raise Unsafe(_REFUSED)
        try:
            for v in [*mark.args, *(k.value for k in mark.keywords)]:
                ast.literal_eval(v)
        except ValueError:
            raise Unsafe(_REFUSED) from None
        _only_calculates(lines[1].value)
