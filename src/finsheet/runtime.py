"""What a generated pipeline needs to run: cells, ranges and Excel's functions, in plain Python."""
from __future__ import annotations

import datetime as dt
import math
import re
import statistics
import sys

sys.setrecursionlimit(max(sys.getrecursionlimit(), 6_000))


class ExcelError(Exception):
    """An Excel error value such as #DIV/0!."""

    def __init__(self, code):
        super().__init__(code)
        self.code = code


class _Blank(float):
    """An empty cell: 0 in sums, "" in text, equal to both."""

    def __eq__(self, other):
        return other == "" if isinstance(other, str) else float(self) == other

    def __ne__(self, other):
        return not self == other

    __hash__ = float.__hash__


class _Text(str):
    """Text from a cell. In arithmetic Excel reads it as a number or fails; Python would repeat or join it."""

    __hash__ = str.__hash__
    def __add__(self, o): return num(self) + num(o)
    def __radd__(self, o): return num(o) + num(self)
    def __sub__(self, o): return num(self) - num(o)
    def __rsub__(self, o): return num(o) - num(self)
    def __mul__(self, o): return num(self) * num(o)
    __rmul__ = __mul__
    def __neg__(self): return -num(self)


BLANK = _Blank(0.0)
ERRORS = {"#DIV/0!", "#N/A", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!"}
_EPOCH = dt.datetime(1899, 12, 30)


def clean(v):
    """A cell value as Excel's own calculation would see it. Dates become serial numbers."""
    if v is None:
        return BLANK
    if isinstance(v, dt.datetime):
        serial = (v - _EPOCH).total_seconds() / 86400
        return serial - 1 if serial < 61 else serial  # Excel believes 1900 was a leap year
    if isinstance(v, dt.timedelta):
        return v.total_seconds() / 86400
    if isinstance(v, dt.date):
        return float((dt.datetime(v.year, v.month, v.day) - _EPOCH).days)
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    return _Text(v) if isinstance(v, str) else v


def fail(code):
    raise ExcelError(code)


def num(v):
    if isinstance(v, str):
        try:
            return float(str(v).replace(",", ""))
        except ValueError:
            fail("#VALUE!")
    return v


def div(a, b):
    a, b = num(a), num(b)
    return fail("#DIV/0!") if b == 0 else a / b


def power(a, b):
    try:
        v = num(a) ** num(b)
    except (ZeroDivisionError, OverflowError):
        fail("#NUM!")
    return fail("#NUM!") if isinstance(v, complex) else v


def text(v):
    if v is BLANK:
        return ""
    if isinstance(v, bool):
        return str(v).upper()
    if isinstance(v, (int, float)):
        return f"{v:.15g}"
    return str(v)


def join(a, b):
    return text(a) + text(b)


def truth(v):
    if isinstance(v, str):
        return {"TRUE": True, "FALSE": False}.get(v.upper()) if v.upper() in {"TRUE", "FALSE"} else fail("#VALUE!")
    return bool(v)


def _rank(v):
    return 2 if isinstance(v, bool) else 1 if isinstance(v, str) else 0


def compare(a, op, b):
    if a is BLANK and isinstance(b, str):
        a = ""
    if b is BLANK and isinstance(a, str):
        b = ""
    ka = (_rank(a), a.lower() if isinstance(a, str) else a)
    kb = (_rank(b), b.lower() if isinstance(b, str) else b)
    return {"=": ka == kb, "<>": ka != kb, "<": ka < kb, ">": ka > kb, "<=": ka <= kb, ">=": ka >= kb}[op]


class Range(list):
    """Rows of values. An error inside is raised only when it is used."""

    def __init__(self, rows=()):
        super().__init__(rows)
        self.flat, self.found = None, {}

    def cells(self):
        for row in self:
            for v in row:
                yield fail(v.code) if isinstance(v, ExcelError) else v


def _numbers(args):
    for a in args:
        if isinstance(a, Range):
            yield from (v for v in a.cells() if isinstance(v, (int, float)) and not isinstance(v, bool) and v is not BLANK)
        elif a is not BLANK:
            yield num(a)


def _criterion(crit):
    if isinstance(crit, Range):
        crit = crit[0][0]
    if not isinstance(crit, str):
        return lambda v: v is not BLANK and not isinstance(v, str) and v == crit
    op, rest = re.fullmatch(r"(<=|>=|<>|<|>|=)?(.*)", crit, re.S).groups()
    try:
        target = float(rest)
    except ValueError:
        target = None
    if target is not None:
        if op in {None, "="}:
            return lambda v: v == target if not isinstance(v, str) else v.strip() == rest
        if op == "<>":
            return lambda v: v is BLANK or v != target
        return lambda v: isinstance(v, (int, float)) and v is not BLANK and compare(v, op, target)
    if op in {"<", ">", "<=", ">="}:
        return lambda v: isinstance(v, str) and compare(v, op, rest)
    pat = "".join(".*" if ch == "*" else "." if ch == "?" else re.escape(ch) for ch in rest)
    rx = re.compile(pat, re.I | re.S)
    hit = (lambda v: v is BLANK or v == "") if not rest else (lambda v: isinstance(v, str) and bool(rx.fullmatch(v)))
    return (lambda v: not hit(v)) if op == "<>" else hit


def _area(v):
    """A single cell where a range is expected counts as a range of one."""
    return v if isinstance(v, Range) else Range([[v]])


def _flat(rng):
    rng = _area(rng)
    if rng.flat is None:
        rng.flat = [v for row in rng for v in row]
    return rng.flat


def _hits(rng, crit):
    """Positions in a range that meet a criterion, remembered because SUMIFS columns ask again and again."""
    if isinstance(crit, Range):
        crit = crit[0][0]
    key = (type(crit).__name__, crit is BLANK, crit)
    if key not in rng.found:
        test = _criterion(crit)
        rng.found[key] = {i for i, v in enumerate(_flat(rng)) if not isinstance(v, ExcelError) and test(v)}
    return rng.found[key]


def _select(target, pairs):
    vals, pairs = _flat(target), [_area(p) if i % 2 == 0 else p for i, p in enumerate(pairs)]
    for i in sorted(set.intersection(*(_hits(r, c) for r, c in zip(pairs[::2], pairs[1::2])))):
        if i < len(vals):
            yield fail(vals[i].code) if isinstance(vals[i], ExcelError) else vals[i]


def _is_number(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and v is not BLANK


def _peek(value):
    """Evaluate, handing an error back as a value. The IS... functions need this."""
    try:
        return value()
    except ExcelError as e:
        return e


def SUM(*a): return math.fsum(_numbers(a))
def COUNT(*a): return sum(1 for _ in _numbers(a))
def MIN(*a): return min(_numbers(a), default=0)
def MAX(*a): return max(_numbers(a), default=0)
def ABS(v): return abs(num(v))
def INT(v): return math.floor(num(v))
def SQRT(v): return fail("#NUM!") if num(v) < 0 else math.sqrt(num(v))
def EXP(v): return math.exp(num(v))
def LN(v): return fail("#NUM!") if num(v) <= 0 else math.log(num(v))
def NOT(v): return not truth(v)
def NA(): return fail("#N/A")
def TRUE(): return True
def FALSE(): return False
def ISBLANK(value): return _peek(value) is BLANK
def ISNUMBER(value): return _is_number(_peek(value))
def ISTEXT(value): return isinstance(_peek(value), str)
def ISNONTEXT(value): return not ISTEXT(value)
def ISERROR(value): return isinstance(_peek(value), ExcelError)
def ISNA(value): return ISERROR(value) and _peek(value).code == "#N/A"
def ISERR(value): return ISERROR(value) and not ISNA(value)
def CONCAT(*a): return "".join(text(v) for x in a for v in (x.cells() if isinstance(x, Range) else [x]))
def ROWS(rng): return len(_area(rng))
def COLUMNS(rng): return len(_area(rng)[0])
def VALUE(v): return num(v)


def SUBSTITUTE(v, old, new, nth=None):
    v, old, new = text(v), text(old), text(new)
    if nth is None or not old:
        return v.replace(old, new) if old else v
    parts = v.split(old)
    n = int(nth)
    return v if n >= len(parts) else old.join(parts[:n]) + new + old.join(parts[n:])


def FIND(what, v, start=1): return text(v).find(text(what), int(start) - 1) + 1 or fail("#VALUE!")
def CEILING(v, step=1): return 0 if num(step) == 0 else math.ceil(round(num(v) / num(step), 9)) * num(step)
def FLOOR(v, step=1): return fail("#DIV/0!") if num(step) == 0 else math.floor(round(num(v) / num(step), 9)) * num(step)
def LEN(v): return len(text(v))
def TRIM(v): return " ".join(text(v).split())
def UPPER(v): return text(v).upper()
def LOWER(v): return text(v).lower()
def LEFT(v, n=1): return text(v)[:int(n)]
def RIGHT(v, n=1): return text(v)[-int(n):] if n else ""
def MID(v, start, n): return text(v)[int(start) - 1:int(start) - 1 + int(n)]
def CONCATENATE(*a): return "".join(map(text, a))
def COUNTIF(rng, crit): return sum(1 for _ in _select(rng, [rng, crit]))
def COUNTIFS(*pairs): return sum(1 for _ in _select(pairs[0], pairs))
def SUMIFS(target, *pairs): return SUM(Range([list(_select(target, pairs))]))
def AVERAGEIFS(target, *pairs): return AVERAGE(Range([list(_select(target, pairs))]))
def SUMIF(rng, crit, target=None): return SUMIFS(target if target is not None else rng, rng, crit)
def AVERAGEIF(rng, crit, target=None): return AVERAGEIFS(target if target is not None else rng, rng, crit)


def COUNTA(*a):
    return sum(1 for r in a for v in (_flat(r) if isinstance(r, Range) else [r]) if v is not BLANK)


def AVERAGE(*a):
    v = list(_numbers(a))
    return math.fsum(v) / len(v) if v else fail("#DIV/0!")


def _logical(a):
    for v in a:
        yield from ((truth(w) for w in v.cells() if not isinstance(w, str) and w is not BLANK) if isinstance(v, Range) else [truth(v)])


def AND(*a): return all(list(_logical(a)))
def OR(*a): return any(list(_logical(a)))


def _round(v, digits, how):
    f = 10 ** int(digits)
    s = float(f"{abs(num(v)) * f:.12g}") if abs(num(v) * f) < 1e11 else abs(num(v)) * f  # hide binary dust as Excel does
    return math.copysign(how(s) / f, v)


def ROUND(v, digits=0): return _round(v, digits, lambda s: math.floor(s + 0.5))
def ROUNDUP(v, digits=0): return _round(v, digits, math.ceil)
def ROUNDDOWN(v, digits=0): return _round(v, digits, math.floor)


def MOD(a, b):
    return fail("#DIV/0!") if num(b) == 0 else num(a) - num(b) * math.floor(num(a) / num(b))


def IFERROR(value, other):
    try:
        return value()
    except ExcelError:
        return other()


def IFNA(value, other):
    try:
        return value()
    except ExcelError as e:
        if e.code != "#N/A":
            raise
        return other()


def SUMPRODUCT(*a):
    return math.fsum(math.prod(v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0 for v in vs)
                     for vs in zip(*(list(r.cells()) for r in a)))


def MATCH(what, rng, kind=1):
    vals = _flat(rng)
    if kind == 0:
        test = _criterion(what if isinstance(what, str) and what[:1] not in "<>=" else what) if isinstance(what, str) else (
            lambda v: not isinstance(v, (str, ExcelError)) and v is not BLANK and v == what)
        return next((i for i, v in enumerate(vals, 1) if not isinstance(v, ExcelError) and test(v)), None) or fail("#N/A")
    best = None
    for i, v in enumerate(vals, 1):
        if v is BLANK or isinstance(v, ExcelError) or _rank(v) != _rank(what):
            continue
        if compare(v, "<=" if kind > 0 else ">=", what):
            best = i
        else:
            break
    return best or fail("#N/A")


def INDEX(rng, row, col=None):
    rng, row, col = _area(rng), int(num(row)), None if col is None else int(num(col))
    if col is None:
        row, col = (1, row) if len(rng) == 1 else (row, 1)
    if row > len(rng) or col > len(rng[0]) or row < 0 or col < 0:
        fail("#REF!")
    if row == 0 or col == 0:
        return Range([list(rng[row - 1])]) if row else Range([[r[col - 1]] for r in rng])
    v = rng[row - 1][col - 1]
    return fail(v.code) if isinstance(v, ExcelError) else v


def VLOOKUP(what, table, col, approx=True):
    return INDEX(table, MATCH(what, Range([[r[0]] for r in table]), 1 if truth(approx) else 0), col)


def HLOOKUP(what, table, row, approx=True):
    return INDEX(table, row, MATCH(what, Range([table[0]]), 1 if truth(approx) else 0))


def XLOOKUP(what, look, ret, missing=None):
    missing = None if missing is BLANK else missing
    try:
        i = MATCH(what, look, 0)
    except ExcelError:
        if missing is None:
            raise
        return missing
    v = _flat(ret)[i - 1]
    return fail(v.code) if isinstance(v, ExcelError) else v


def _date(v): return _EPOCH + dt.timedelta(days=float(num(v)))
def YEAR(v): return _date(v).year
def MONTH(v): return _date(v).month
def DAY(v): return _date(v).day


def DATE(y, m, d):
    y, m = int(y) + (int(m) - 1) // 12, (int(m) - 1) % 12 + 1
    return clean(dt.datetime(y, m, 1)) + int(d) - 1


def EDATE(v, months):
    d = _date(v)
    first = DATE(d.year, d.month + int(months), 1)
    return first + min(d.day, _date(DATE(d.year, d.month + int(months) + 1, 0)).day) - 1


def EOMONTH(v, months):
    d = _date(v)
    return DATE(d.year, d.month + int(months) + 1, 0)


def WEEKDAY(v, kind=1):
    n = (int(num(v)) - 1) % 7  # 0 = Sunday, as Excel numbers days
    kind = int(num(kind))
    if 11 <= kind <= 17:  # 11 starts the week on Monday, 12 on Tuesday, ...
        return (n - (kind - 10)) % 7 + 1
    return {1: n + 1, 2: (n - 1) % 7 + 1, 3: (n - 1) % 7}[kind] if kind in {1, 2, 3} else fail("#NUM!")


def RANK(v, rng, order=0):
    vals = list(_numbers([rng]))
    if num(v) not in vals:
        fail("#N/A")
    return 1 + sum(1 for w in vals if (w < v if order else w > v))


def LARGE(rng, k): return _nth(rng, k, True)
def SMALL(rng, k): return _nth(rng, k, False)


def _nth(rng, k, down):
    vals = sorted(_numbers([rng]), reverse=down)
    return vals[int(k) - 1] if 1 <= int(k) <= len(vals) else fail("#NUM!")


def MEDIAN(*a):
    v = list(_numbers(a))
    return statistics.median(v) if v else fail("#NUM!")


def STDEV(*a):
    v = list(_numbers(a))
    return statistics.stdev(v) if len(v) > 1 else fail("#DIV/0!")


def STDEVP(*a):
    v = list(_numbers(a))
    return statistics.pstdev(v) if v else fail("#DIV/0!")


def VAR(*a):
    v = list(_numbers(a))
    return statistics.variance(v) if len(v) > 1 else fail("#DIV/0!")


def CORREL(a, b):
    pairs = [(x, y) for x, y in zip(a.cells(), b.cells()) if _is_number(x) and _is_number(y)]
    try:
        return statistics.correlation([x for x, _ in pairs], [y for _, y in pairs])
    except statistics.StatisticsError:
        fail("#DIV/0!")


def PMT(rate, n, pv, fv=0, due=0):
    rate, n, pv, fv = num(rate), num(n), num(pv), num(fv)
    if rate == 0:
        return -(pv + fv) / n
    g = (1 + rate) ** n
    return -(pv * g + fv) * rate / ((g - 1) * (1 + rate * (1 if due else 0)))


def NPV(rate, *a):
    return math.fsum(v / (1 + rate) ** i for i, v in enumerate(_numbers(a), 1))


FUNCTIONS = {n for n in dir() if n.isupper() and callable(globals()[n]) and n not in {"BLANK", "ERRORS", "FUNCTIONS"}}


# ---- running a set of rules over workbooks ----

class _TooDeep(Exception):
    """A calculation chain got long: finish this cell first, then start again from the top."""

    def __init__(self, key):
        super().__init__(key)
        self.key = key


RULES = []


def rule(book, sheet, area, grows=False):
    """Mark a function as the logic for an area: (first row, first col, last row, last col).

    With grows=True the area runs down as far as the sheet has data.
    """
    def keep(fn):
        RULES.append((book, sheet, area, grows, fn))
        return fn
    return keep


class _View:
    """How a rule sees the workbooks: x(row, col), x.range(...)."""

    def __init__(self, run, book, sheet):
        self.run, self.book, self.sheet = run, book, sheet

    def __call__(self, r, c, sheet=None, book=None):
        v = self.run.value(book or self.book, sheet or self.sheet, r, c)
        return fail(v.code) if isinstance(v, ExcelError) else v

    def range(self, r1, c1, r2, c2, sheet=None, book=None):
        book, sheet = book or self.book, sheet or self.sheet
        if r2 is None:
            r2 = max(self.run.size(book, sheet), r1)
        key = (book, sheet, r1, c1, r2, c2)
        got = self.run.ranges.get(key)
        if got is None:
            running = len(self.run.active)
            got = Range([[self.run.value(book, sheet, r, c) for c in range(c1, c2 + 1)] for r in range(r1, r2 + 1)])
            # Inside a chain of calculations a cell may still be unfinished, so keep only settled ranges.
            if not any((*self.run.names.get((book, sheet.lower()), ("", "")), r, c) in self.run.active
                       for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)) and running == len(self.run.active):
                if len(self.run.ranges) > 400:
                    self.run.ranges.clear()
                self.run.ranges[key] = got
        return got


    def offset(self, r, c, down, right, height=1, width=1, sheet=None, book=None):
        height, width = 1 if height is BLANK else height, 1 if width is BLANK else width
        r, c, height, width = r + int(num(down)), c + int(num(right)), int(num(height)), int(num(width))
        if height == 0 or width == 0:
            fail("#REF!")
        if height < 0:  # Excel counts upwards
            r, height = r + height + 1, -height
        if width < 0:
            c, width = c + width + 1, -width
        if r < 1 or c < 1:
            fail("#REF!")
        if height == width == 1:
            return self(r, c, sheet, book)
        return self.range(r, c, r + height - 1, c + width - 1, sheet, book)


class Run:
    """Calculate one period. `sheets` is {(book, sheet): {(row, col): value}}, inputs included."""

    def __init__(self, sheets, rules):
        self.sheets, self.logic, self.done, self.ranges, self.active = sheets, {}, {}, {}, set()
        self.rows = {k: max((r for r, _ in cells), default=0) for k, cells in sheets.items()}
        self.names = {(b, s.lower()): (b, s) for b, s in sheets}
        for book, sheet, (r1, c1, r2, c2), grows, fn in rules:
            cells = sheets.get((book, sheet))
            if cells is None:
                continue
            if grows:
                r2 = max((r for r, c in cells if not c1 <= c <= c2 and cells[r, c] not in (None, "")), default=0)
            for r in range(r1, r2 + 1):
                for c in range(c1, c2 + 1):
                    self.logic[book, sheet, r, c] = fn

    def size(self, book, sheet):
        return self.rows.get(self.names.get((book, sheet.lower())), 0)

    def value(self, book, sheet, r, c):
        """The value of a cell, calculated once. Errors are returned as ExcelError objects."""
        key = self.names.get((book, sheet.lower()))
        if key is None or r < 1 or c < 1:
            return ExcelError("#REF!")
        full = (*key, r, c)
        if full in self.done:
            return self.done[full]
        if self.active:
            return self._calculate(full)
        waiting = [full]
        while waiting:
            try:
                self._calculate(waiting[-1])
                waiting.pop()
            except _TooDeep as e:
                if e.key in waiting:
                    self.done[e.key] = ExcelError("circular")
                else:
                    waiting.append(e.key)
        return self.done[full]

    def _calculate(self, full):
        fn = self.logic.get(full)
        if fn is None:
            v = clean(self.sheets[full[:2]].get(full[2:]))
            self.done[full] = ExcelError(v) if isinstance(v, str) and v in ERRORS else v
            return self.done[full]
        if len(self.active) >= 150:
            raise _TooDeep(full)
        self.done[full] = ExcelError("circular")
        self.active.add(full)
        try:
            v = fn(_View(self, *full[:2]), *full[2:])
            v = 0 if v is BLANK else v[0][0] if isinstance(v, Range) else v
            v = _Text(v) if isinstance(v, str) else v
        except ExcelError as e:
            v = e
        except _TooDeep:
            del self.done[full]
            raise
        except (TypeError, ValueError, IndexError, AttributeError, OverflowError):
            v = ExcelError("#VALUE!")
        finally:
            self.active.discard(full)
        self.done[full] = v
        return v
