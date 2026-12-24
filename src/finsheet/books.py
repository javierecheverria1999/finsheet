"""A folder of recurring workbooks: which files are the same report, and which month each one is."""
from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass, field
from functools import cached_property
from pathlib import Path

import openpyxl

from .formula import Unsupported, a1, in_words, parse, to_python
from .periods import Partial, Period, parse_period
from .runtime import ERRORS, clean


@dataclass
class Sheet:
    name: str
    values: dict    # (row, col) -> value as saved by Excel
    formulas: dict  # (row, col) -> formula text
    visible: bool = True

    @cached_property
    def rows(self):
        return max((r for r, _ in self.values), default=0)

    @cached_property
    def cols(self):
        return max((c for _, c in self.values), default=0)

    def typed(self, r, c):
        """A number someone typed or pasted here, or None."""
        v = self.values.get((r, c))
        return v if (r, c) not in self.formulas and isinstance(v, (int, float)) and not isinstance(v, bool) else None

    @cached_property
    def is_list(self):
        """A long table with a header row, such as an export, rather than a report."""
        return self.rows > 25 and self.header_row is not None

    @cached_property
    def header_row(self):
        for r in range(1, min(self.rows, 12) + 1):
            row = [self.values.get((r, c)) for c in range(1, self.cols + 1)]
            if sum(isinstance(v, str) for v in row) >= max(2, 0.7 * self.cols):
                return r
        return None

    def header(self, r, c):
        top = self.header_row
        if top and top < r and self.values.get((top, c)) is not None:
            return str(self.values[top, c]).strip()
        for up in range(r - 1, 0, -1):
            v = self.values.get((up, c))
            if (up, c) not in self.formulas and v is not None and not isinstance(v, (int, float)):
                return v.strftime("%b %Y") if hasattr(v, "strftime") else str(v).strip()
        return ""

    def row_label(self, r, c):
        for left in range(1, c):
            v = self.values.get((r, left))
            if isinstance(v, str) and v.strip() and v not in ERRORS:
                return v.strip()
        return ""

    def label(self, r, c):
        """What a person would call this cell."""
        if self.is_list:
            return self.header(r, c) or a1(r, c)
        own = self.values.get((r, c))
        if isinstance(own, str) and (r, c) not in self.formulas and own.strip():
            return own.strip()
        row, head = self.row_label(r, c), self.header(r, c)
        numeric = [k for k in range(1, self.cols + 1) if isinstance(self.values.get((r, k)), (int, float))]
        if row and head and head != row and len(numeric) > 1:
            return f"{row} [{head}]"
        return row or head or a1(r, c)


@dataclass
class Book:
    path: Path
    series: str
    period: str
    sheets: dict
    links: dict = field(default_factory=dict)  # "1" -> file name, for [1]Sheet!A1
    names: dict = field(default_factory=dict)  # named range -> address, only simple ones
    problems: list = field(default_factory=list)

    @property
    def name(self):
        return self.path.name

    def cell(self, sheet, r, c):
        return f"{self.name} › {sheet}!{a1(r, c)}"


_DATE = re.compile(
    r"(?<![a-z\d])(?:(?:19|20)\d\d[-_. ]?(?:0[1-9]|1[0-2]|q[1-4])(?:[-_. ]?[0-3]\d)?|q[1-4][-_. ]?(?:20)?\d\d"
    r"|(?:0?[1-9]|1[0-2])[-_. ](?:19|20)\d\d"
    r"|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec|january|february|march|april|june|july|august|september"
    r"|october|november|december)(?:[-_. ]?(?:20)?\d\d)?)(?![a-z\d])", re.I)


def split_name(stem):
    """'Sales report 2025-03' -> ('sales report', '2025-03')."""
    m = _DATE.search(stem)
    if not m:
        return re.sub(r"[-_. ]+", " ", stem).strip().lower(), ""
    raw = re.sub(r"[_. ]+", "-", m.group())
    raw = re.sub(r"^(\d{4})(\d\d)$", r"\1-\2", raw)
    p = parse_period(raw)
    period = str(p) if isinstance(p, Period) else f"--{p.n:02d}" if isinstance(p, Partial) else m.group()
    rest = stem[:m.start()] + " " + stem[m.end():]
    return re.sub(r"[-_. ]+", " ", rest).strip().lower() or "report", period


def load_book(path) -> Book:
    path = Path(path)
    series, period = split_name(path.stem)
    saved = openpyxl.load_workbook(path, data_only=True)
    logic = openpyxl.load_workbook(path)
    book = Book(path, series, period, {})
    for i, link in enumerate(getattr(logic, "_external_links", []), 1):
        book.links[str(i)] = Path(str(link.file_link.Target).replace("\\", "/")).name
    book.names = {n.lower(): d.attr_text for n, d in logic.defined_names.items()
                  if d.attr_text and re.fullmatch(r"(?:'[^'\[\]]+'|[\w.]+)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", d.attr_text)}
    unsaved = 0
    for ws in logic.worksheets:
        values, formulas = {}, {}
        sv = saved[ws.title]
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if v is None:
                    continue
                key = (cell.row, cell.column)
                if cell.data_type == "f" or not isinstance(v, (str, int, float, bool)) and hasattr(v, "ref"):
                    formulas[key] = v if isinstance(v, str) else "={array formula}"
                    v = sv.cell(*key).value
                    unsaved += v is None
                values[key] = v
        book.sheets[ws.title] = Sheet(ws.title, values, formulas, ws.sheet_state == "visible")
    if unsaved and unsaved == sum(len(s.formulas) for s in book.sheets.values()):
        book.problems.append("Formulas have no saved results. Open and save the file in Excel first")
    return book


class Folder:
    """All workbooks, grouped into series and ordered by period."""

    def __init__(self, path):
        self.path = Path(path)
        self.series, self.skipped = defaultdict(dict), []
        for f in sorted(q for e in ("*.xls", "*.xlsb", "*.csv", "*.numbers") for q in self.path.rglob(e)):
            if not f.name.startswith("~$"):
                self.skipped.append((f.name, "this format is not supported yet. Open it in Excel and save it as .xlsx"))
        for f in sorted(self.path.rglob("*.xlsx")) + sorted(self.path.rglob("*.xlsm")):
            if f.name.startswith("~$"):
                continue
            try:
                b = load_book(f)
            except Exception as e:
                self.skipped.append((f.name, f"{type(e).__name__}: {e}"))
                continue
            if b.period in self.series[b.series]:
                self.skipped.append((f.name, f"same report and period as {self.series[b.series][b.period].name}"))
                continue
            self.series[b.series][b.period] = b
        self.series = {k: dict(sorted(v.items())) for k, v in sorted(self.series.items()) if v}
        self._python = {}

    @property
    def books(self):
        return [b for versions in self.series.values() for b in versions.values()]

    @property
    def periods(self):
        """Dated periods. A file with no date in its name, such as a running tracker, belongs to all of them."""
        return sorted({b.period for b in self.books} - {""}) or [""]

    def at(self, series, period):
        versions = self.series.get(series, {})
        return versions.get(period) or (versions.get("") if period in self.periods else None)

    def book(self, file):
        return next((b for b in self.books if b.name == file), None)

    def tree(self, text, book=None):
        return self._cached(text, book)[0]

    def _cached(self, text, book=None):
        key = (text, book.name if book and book.names else "")
        if key not in self._python:
            try:
                self._python[key] = (parse(text, book.names if book else None), "")
            except Unsupported as e:
                self._python[key] = (None, str(e))
        return self._python[key]

    def python(self, book, sheet, r, c):
        """(source, reason it could not be translated) for one formula cell."""
        tree, why = self._cached(book.sheets[sheet].formulas[r, c], book)
        if tree is None:
            return None, why
        try:
            return to_python(tree, r, c, lambda b: split_name(Path(book.links.get(b, b)).stem)[0]), ""
        except Unsupported as e:
            return None, str(e)

    def words(self, book, sheet, r, c):
        """The formula in plain labels."""
        tree = self.tree(book.sheets[sheet].formulas[r, c], book)
        if tree is None:
            return book.sheets[sheet].formulas[r, c]

        def label(t):
            sh = book.sheets.get(t[2] or sheet) if t[1] is None else None
            prefix = f"{t[2]}: " if t[2] else ""
            if sh is None:
                return f"{prefix}{a1(*t[3][:2])}"
            if t[0] == "ref":
                return prefix + sh.label(*t[3][:2])
            (r1, c1, *_), (r2, c2, *_) = t[3], t[4]
            if r2 is None or sh.is_list:
                return prefix + (sh.header(sh.rows + 1 if r2 is None else r1, c1) or "column")
            return f"{prefix}{sh.label(r1, c1)} … {sh.label(r2, c2)}"
        return in_words(tree, label)

    def saved_sheets(self, period):
        """Every cell of one period, as {(series, sheet): {(row, col): value}}."""
        return {(s, name): sh.values for s in self.series if (b := self.at(s, period)) for name, sh in b.sheets.items()}


def same(a, b, rel=1e-9):
    """Do a calculated value and Excel's saved value agree?"""
    a, b = clean(a), clean(b)
    if isinstance(a, str) or isinstance(b, str):
        # Spaces at the ends of saved text are not kept reliably in the file.
        return str(a if a != 0 or isinstance(a, str) else "").strip() == str(b if b != 0 or isinstance(b, str) else "").strip()
    return abs(a - b) <= max(1e-6, rel * max(abs(a), abs(b)))
