"""Find financial tables in a workbook and read them cell by cell. No AI here."""
from __future__ import annotations

import re
from dataclasses import dataclass, field

import openpyxl
from openpyxl.utils import get_column_letter

from .periods import Partial, Period, find_year, fold, parse_period, scenario_of

_THOUSANDS = r"\bin thousands\b|\bthousands\b|['’]000s?\b|\b000s\b|\bin k\b|[$€£]\s?k\b|\b(?:usd|eur|gbp|mxn)\s?k\b|\ben miles\b|\bmiles de\b"
_MILLIONS = r"\bin millions\b|\bmillions\b|[$€£]\s?(?:m|mm)\b|\ben millones\b|\bmillones de\b"
_CURRENCIES = [(r"\bmxn\b|pesos", "MXN"), (r"\beur\b|€|euros?\b", "EUR"), (r"\bgbp\b|£", "GBP"),
               (r"\bcad\b", "CAD"), (r"\baud\b", "AUD"), (r"\busd\b|us\$|\$", "USD")]


@dataclass
class Issue:
    severity: str  # error, warning or info
    message: str
    ref: str = ""


@dataclass
class Cell:
    ref: str
    raw: object
    value: float


@dataclass
class Row:
    label: str
    section: str
    ref: str
    cells: dict  # (Period, scenario) -> Cell
    is_sum: bool = False
    is_percent: bool = False


@dataclass
class Table:
    sheet: str
    header_ref: str
    scale: int
    currency: str | None
    rows: list[Row] = field(default_factory=list)


def parse_number(raw, european: bool = False) -> float | None:
    if isinstance(raw, bool) or raw is None:
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    if not isinstance(raw, str):
        return None
    t = re.sub(r"[\s$€£\u00a0]|USD|EUR|GBP|MXN", "", raw)
    if t in {"-", "–", "—"}:
        return 0.0
    neg = bool(re.fullmatch(r"\(.*\)|-.*|.*-", t))
    t = t.strip("()-+")
    mult = 1.0
    if t.endswith("%"):
        t, mult = t[:-1], 0.01
    elif m := re.fullmatch(r"([\d.,]+)([kKmM])", t):
        t, mult = m[1], {"k": 1e3, "m": 1e6}[m[2].lower()]
    if european:
        t = t.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d{1,3}(\.\d{3})+,\d+", t):  # 1.234,56 is unambiguous
        t = t.replace(".", "").replace(",", ".")
    else:
        t = t.replace(",", "")
    if not re.fullmatch(r"\d+(\.\d+)?|\.\d+", t):
        return None
    return (-1 if neg else 1) * float(t) * mult


class _Grid:
    """A sheet, optionally viewed on its side so that periods always run across."""

    def __init__(self, values, formulas, transposed=False):
        self.v, self.f, self.t = values, formulas, transposed
        self.rows, self.cols = values.max_row, values.max_column
        if transposed:
            self.rows, self.cols = self.cols, self.rows
        self.merged = {}
        for rng in values.merged_cells.ranges:
            top = values.cell(rng.min_row, rng.min_col).value
            for r in range(rng.min_row, rng.max_row + 1):
                for c in range(rng.min_col, rng.max_col + 1):
                    self.merged[(r, c)] = top

    def _rc(self, r, c):
        return (c, r) if self.t else (r, c)

    def get(self, r, c, merged=False):
        rc = self._rc(r, c)
        if merged and rc in self.merged:
            return self.merged[rc]
        return self.v.cell(*rc).value

    def formula(self, r, c):
        val = self.f.cell(*self._rc(r, c)).value
        return val if isinstance(val, str) and val.startswith("=") else None

    def fmt(self, r, c):
        return self.v.cell(*self._rc(r, c)).number_format or ""

    def ref(self, r, c):
        rr, cc = self._rc(r, c)
        return f"{get_column_letter(cc)}{rr}"

    def hidden(self, r):
        dims = self.v.column_dimensions if self.t else self.v.row_dimensions
        return bool(dims[get_column_letter(r) if self.t else r].hidden)


def _header(grid: _Grid, r: int):
    """Periods found in row r, as {column: Period|Partial}."""
    best = {}
    for dayfirst in (False, True):
        found = {}
        for c in range(1, grid.cols + 1):
            if p := parse_period(grid.get(r, c, merged=True), dayfirst):
                found[c] = p
        if len(set(found.values())) > len(set(best.values())):
            best = found
    if not best:
        return {}
    first = min(best)
    filled = [c for c in range(first, grid.cols + 1) if grid.get(r, c) is not None]
    if len(best) < 0.5 * len(filled):
        return {}
    # A row of figures such as 2012, 2035 is not a header of years.
    if all(isinstance(grid.get(r, c, merged=True), (int, float)) for c in best):
        years = [best[c].year for c in sorted(best)]
        if len(best) < len(filled) or any(not 0 <= b - a <= 1 for a, b in zip(years, years[1:])):
            return {}
    return best


def _resolve_years(grid, r, header, context):
    """Give months without a year the year written above them, in the title, or in the sheet name."""
    if not any(isinstance(p, Partial) for p in header.values()):
        return header
    out, above = {}, {}
    for up in range(r - 1, max(0, r - 4), -1):
        last = None
        for c in range(1, grid.cols + 1):
            p = parse_period(grid.get(up, c, merged=True))
            if isinstance(p, Period) and p.kind == "Y":
                last = p.year
            if last and c in header:
                above[c] = last
        if above:
            break
    base = next((y for y in map(find_year, context) if y), None)
    prev = None
    for c in sorted(header):
        p = header[c]
        if isinstance(p, Partial):
            year = above.get(c)
            if year is None and base is not None:
                if prev and p.kind == prev.kind and p.n < prev.n:
                    base += 1
                year = base
            prev = p
            if year is None:
                continue
            p = Period(year, p.kind, p.n)
        out[c] = p
    return out


def _columns(grid, r, header, sheet_scenario):
    """Attach a scenario to each period column; drop variance columns."""
    rows_near = [q for q in (r, r + 1, r - 1, r - 2) if 1 <= q <= grid.rows]
    header = dict(header)
    for c in range(min(header) + 1, grid.cols + 1):  # month written once above Actual | Budget
        if c not in header and grid.get(r, c) is None and (c - 1) in header:
            if r < grid.rows and scenario_of(grid.get(r + 1, c)):
                header[c] = header[c - 1]
    cols = {}
    for c, p in header.items():
        sc = next((s for q in rows_near if (s := scenario_of(grid.get(q, c, merged=True)))), None)
        if sc != "variance":
            cols[c] = (p, sc or sheet_scenario or "actual")
    return cols


def _units(texts):
    scale, currency = 1, None
    for text in texts:
        t = fold(text)
        if scale == 1:
            scale = 1_000 if re.search(_THOUSANDS, t) else 1_000_000 if re.search(_MILLIONS, t) else 1
        currency = currency or next((code for pat, code in _CURRENCIES if re.search(pat, t)), None)
    return scale, currency


def clean_label(text) -> str:
    return re.sub(r"^\s*\d{3,6}(?:[-.]\d+)*\s*[-–·:]?\s+", "", str(text)).strip()


def _label(grid, r, first_col):
    texts = []
    for c in range(1, first_col):
        v = grid.get(r, c)
        if isinstance(v, str) and v.strip() and not re.fullmatch(r"[\d\s.-]+", v):
            texts.append((c, clean_label(v)))
    return texts


def _is_sum(formula):
    return bool(formula and re.match(r"=\s*\+?\s*(SUM|SUBTOTAL)\(", formula, re.I))


def read_workbook(path):
    """Return (tables, issues) for every visible sheet."""
    wv = openpyxl.load_workbook(path, data_only=True)
    wf = openpyxl.load_workbook(path)
    tables, issues = [], []
    for ws in wv.worksheets:
        if ws.sheet_state != "visible":
            issues.append(Issue("info", f'Hidden sheet "{ws.title}" was skipped'))
            continue
        found = _read_sheet(ws, wf[ws.title], issues)
        if not found and ws.max_row > 1:
            issues.append(Issue("info", f'No period header found on sheet "{ws.title}"; nothing was read from it'))
        tables += found
    return tables, issues


def _read_sheet(ws, wsf, issues):
    best = None
    for transposed in (False, True):
        grid = _Grid(ws, wsf, transposed)
        headers = {r: h for r in range(1, grid.rows + 1) if (h := _header(grid, r))}
        multi = {r: h for r, h in headers.items() if len(set(h.values())) >= 2}
        # A lone year above a row of months is part of that header, not a table of its own.
        multi = {r: h for r, h in multi.items() if not (
            all(p.kind == "Y" for p in h.values())
            and any(q in multi and any(p.kind != "Y" for p in multi[q].values()) for q in (r + 1, r + 2)))}
        use = multi or (headers if not transposed else {})
        score = max((len(set(h.values())) for h in use.values()), default=0)
        if use and (best is None or score > best[0]):
            best = (score, grid, use)
    if not best:
        return []

    _, grid, headers = best
    tables, order = [], sorted(headers)
    sheet_top = [str(grid.get(r, c)) for r in range(1, order[0] + 1) for c in range(1, grid.cols + 1)
                 if isinstance(grid.get(r, c), str)]
    sheet_scenario = scenario_of(ws.title)
    sheet_scenario = None if sheet_scenario == "variance" else sheet_scenario
    prev_end = 0
    for i, r in enumerate(order):
        end = order[i + 1] - 1 if i + 1 < len(order) else grid.rows
        near = [str(grid.get(q, c)) for q in range(prev_end + 1, r + 1) for c in range(1, grid.cols + 1)
                if isinstance(grid.get(q, c), str)][-40:]
        prev_end = end
        header = _resolve_years(grid, r, headers[r], near[::-1] + sheet_top + [ws.title])
        if len(header) < len(headers[r]):
            issues.append(Issue("error", "Columns skipped: month without a year anywhere on the sheet",
                                f"{ws.title}!{grid.ref(r, min(headers[r]))}"))
        if not header:
            continue
        cols = _columns(grid, r, header, sheet_scenario)
        scale, currency = _units(near + sheet_top + [ws.title])
        table = Table(ws.title, grid.ref(r, min(header)), scale, currency)
        table.rows = _read_rows(grid, ws.title, r, end, cols, min(header), issues)
        if table.rows:
            tables.append(table)
    return tables


def _read_rows(grid, sheet, header_row, end, cols, first_col, issues):
    rows, section, category, seen = [], "", "", {}
    use = {}
    for c, key in sorted(cols.items()):
        if key in seen:
            issues.append(Issue("warning", f"Duplicate column for {key[0]} {key[1]}; the first one was used",
                                f"{sheet}!{grid.ref(header_row, c)}"))
        else:
            seen[key] = c
            use[c] = key
    # Text amounts like 1.234,56 on this table mean 1.234 is a thousand, not a decimal.
    texts = [grid.get(r, c) for r in range(header_row + 1, end + 1) for c in use]
    european = any(isinstance(t, str) and re.search(r"\d\.\d{3},\d|^\s*\(?-?\d+,\d{2}\)?\s*$", t) for t in texts)

    for r in range(header_row + 1, end + 1):
        labels = _label(grid, r, first_col)
        cells, sums, percents = {}, 0, 0
        for c, key in use.items():
            raw = grid.get(r, c)
            ref = f"{sheet}!{grid.ref(r, c)}"
            if raw is None:
                if grid.formula(r, c):
                    issues.append(Issue("error", "Formula has no saved result; open and save the file in Excel", ref))
                continue
            value = parse_number(raw, european)
            if value is None:
                if labels and isinstance(raw, str) and re.search(r"\d|#", raw):
                    issues.append(Issue("error", f"Could not read {raw!r} as a number", ref))
                continue
            cells[key] = Cell(ref, raw, value)
            sums += _is_sum(grid.formula(r, c))
            percents += "%" in grid.fmt(r, c) or (isinstance(raw, str) and "%" in raw)
        if not labels:
            if cells:
                issues.append(Issue("warning", "Row has figures but no label; it was skipped",
                                    next(iter(cells.values())).ref))
            continue
        label = labels[-1][1]
        if len(labels) > 1:
            category = labels[0][1]
        elif len(rows) and category and labels[0][0] == 1:
            category = ""
        if not cells:
            section, category = label, ""
            continue
        if grid.hidden(r):
            issues.append(Issue("info", f'Hidden row "{label}" was included', f"{sheet}!{grid.ref(r, 1)}"))
        rows.append(Row(label, category or section, f"{sheet}!{grid.ref(r, labels[-1][0])}", cells,
                        is_sum=sums > len(cells) / 2, is_percent=percents > len(cells) / 2))
    return rows
