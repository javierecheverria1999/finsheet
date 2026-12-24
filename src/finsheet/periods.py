"""Recognise reporting periods in header cells: Jan-25, 31/01/2025, Q1'25, FY2025, ene 2025..."""
from __future__ import annotations

import datetime as dt
import re
import unicodedata
from dataclasses import dataclass

_MONTHS = {}
for _names in (
    "january february march april may june july august september october november december",
    "enero febrero marzo abril mayo junio julio agosto septiembre octubre noviembre diciembre",
):
    for _i, _n in enumerate(_names.split(), 1):
        _MONTHS[_n] = _MONTHS[_n[:3]] = _i
_MONTHS.update(sept=9, setiembre=9, set=9)

_SCENARIOS = [
    ("variance", r"\b(var|variance|diff|difference|varianza|variacion|vs)\b|%"),
    ("budget", r"\b(budget|bud|plan|target|presupuesto|ppto)\b"),
    ("forecast", r"\b(forecast|fcst|fc|projected|projection|estimate|est|pronostico|proyectado)\b"),
    ("actual", r"\b(actual|actuals|act|real)\b"),
]


@dataclass(frozen=True, order=True)
class Period:
    year: int
    kind: str  # M, Q or Y
    n: int = 0

    def __str__(self) -> str:
        return {"M": f"{self.year}-{self.n:02d}", "Q": f"{self.year}-Q{self.n}", "Y": f"{self.year}"}[self.kind]


@dataclass(frozen=True)
class Partial:
    """A month or quarter whose year must come from elsewhere on the sheet."""
    kind: str
    n: int


def fold(text) -> str:
    text = unicodedata.normalize("NFKD", str(text))
    return "".join(c for c in text if not unicodedata.combining(c)).lower().strip()


def scenario_of(text) -> str | None:
    if not isinstance(text, str):
        return None
    t = fold(text)
    if re.search(r"\b(fy ?)?\d{4}e\b|\bfy ?\d{2}e\b", t):  # 2025E is an estimate
        return "forecast"
    return next((name for name, pat in _SCENARIOS if re.search(pat, t)), None)


def _year(s: str) -> int | None:
    y = int(s)
    if len(s) == 2:
        y += 2000
    return y if 1990 <= y <= 2100 else None


def parse_period(value, dayfirst: bool = False):
    """Return a Period, a Partial, or None if the cell is not a period."""
    if isinstance(value, (dt.datetime, dt.date)):
        return Period(value.year, "M", value.month) if 1990 <= value.year <= 2100 else None
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return Period(int(value), "Y") if value == int(value) and 1990 <= value <= 2100 else None

    t = fold(value)
    if re.search(r"\b(ytd|ttm|ltm|total|acumulado)\b", t):
        return None
    for _, pat in _SCENARIOS:
        t = re.sub(pat, " ", t)
    t = re.sub(r"\b(month|period|as of|ended|ending|the|de|del|mes)\b", " ", t)
    t = re.sub(r"[\s,.'’_()]+", " ", t).strip()

    if m := re.fullmatch(r"(\d{4})[-/ ](\d{1,2})(?:[-/ ]\d{1,2})?(?: 00:00:00)?", t):
        y, mo = _year(m[1]), int(m[2])
        return Period(y, "M", mo) if y and 1 <= mo <= 12 else None
    if m := re.fullmatch(r"(\d{1,2})[-/ ](\d{4})", t):
        y, mo = _year(m[2]), int(m[1])
        return Period(y, "M", mo) if y and 1 <= mo <= 12 else None
    if m := re.fullmatch(r"(\d{1,2})[-/ ](\d{1,2})[-/ ](\d{4}|\d{2})", t):
        a, b, y = int(m[1]), int(m[2]), _year(m[3])
        mo, day = (b, a) if dayfirst else (a, b)
        if mo > 12:
            mo, day = day, mo
        return Period(y, "M", mo) if y and 1 <= mo <= 12 and 1 <= day <= 31 else None
    if m := re.fullmatch(r"(?:fy|cy|year|ano|ejercicio)?[- ]?(\d{4}|(?<=fy)\d{2}|(?<=fy )\d{2})[ae]?", t):
        y = _year(m[1])
        return Period(y, "Y") if y else None
    if m := re.fullmatch(r"(?:[qt]([1-4])|([1-4])[qt])[- /]*(?:fy)?[- ]?(\d{4}|\d{2})?", t):
        q, y = int(m[1] or m[2]), m[3] and _year(m[3])
        return Period(y, "Q", q) if y else Partial("Q", q)
    if m := re.fullmatch(r"(\d{4})[- ]?q([1-4])", t):
        return Period(int(m[1]), "Q", int(m[2]))
    if m := re.fullmatch(r"(?:(\d{1,2})[- /])?([a-z]{3,10})[- /]*(?:(\d{1,2}) )?(\d{4}|\d{2})?", t):
        if mo := _MONTHS.get(m[2]):
            y = m[4] and _year(m[4])
            return Period(y, "M", mo) if y else Partial("M", mo)
    return None


def find_year(text) -> int | None:
    if isinstance(text, (dt.datetime, dt.date)):
        return text.year
    m = re.search(r"(?<!\d)(20\d\d)(?!\d)", str(text)) or re.search(r"\bfy ?'?(\d\d)\b", fold(text))
    return _year(m[1]) if m else None
