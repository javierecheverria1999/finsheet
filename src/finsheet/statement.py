"""Turn mapped rows into one statement, then check that it adds up."""
from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field

from .chart import Chart
from .mapper import SURE, Match, RuleMapper
from .reader import Issue, Row, Table, read_workbook


@dataclass
class Fact:
    """One source cell in standard form."""
    account: str
    role: str
    period: object
    scenario: str
    value: float
    label: str
    ref: str
    raw: object
    confidence: float
    method: str
    checked: bool = False


@dataclass
class Check:
    name: str
    period: object
    scenario: str
    expected: float
    found: float
    ok: bool
    sheet: str


@dataclass
class Result:
    path: str
    currency: str | None
    facts: list[Fact] = field(default_factory=list)
    checks: list[Check] = field(default_factory=list)
    issues: list[Issue] = field(default_factory=list)
    rows: list = field(default_factory=list)  # (Table, Row, Match) for every row read
    statement: dict = field(default_factory=dict)  # (account, period, scenario) -> value

    def periods(self, scenario="actual"):
        return sorted({p for _, p, s in self.statement if s == scenario})

    def get(self, account, period, scenario="actual"):
        return self.statement.get((account, period, scenario))


def _normalise_signs(chart, table, rows, issues):
    """Costs become positive and income positive, whichever convention the sheet used."""
    def mostly_negative(select):
        vals = [c.value for r, m in rows if m.account and select(chart[m.account]) for c in r.cells.values() if c.value]
        return bool(vals) and sum(v < 0 for v in vals) > len(vals) / 2

    income_flip = mostly_negative(lambda a: a.group == "revenue" and a.kind != "contra")
    cost_flip = mostly_negative(lambda a: a.is_cost)
    if income_flip:
        issues.append(Issue("warning", "Revenue is shown as negative (ledger style); signs were reversed",
                            f"{table.sheet}!{table.header_ref}"))

    def fix(account, v):
        if account.kind == "contra":
            return -abs(v)
        if account.group == "kpi":
            return v
        if account.is_cost:
            return -v if cost_flip else v
        return -v if income_flip else v
    return fix


def _table_facts(chart, table: Table, rows, issues):
    fix = _normalise_signs(chart, table, rows, issues)
    facts, totals = [], {}
    for row, m in rows:
        if m.role == "total":
            # Two rows claiming the same total: keep the surest, and the later one on a tie.
            old = totals.get(m.account)
            if old and any(old[0].cells[k].value != c.value for k, c in row.cells.items() if k in old[0].cells):
                issues.append(Issue("warning", f'"{old[0].label}" and "{row.label}" both look like '
                                    f"{chart[m.account].name} but differ", row.ref))
            if not old or m.confidence >= old[1].confidence:
                totals[m.account] = (row, m)
    for row, m in rows:
        if m.account is None or (m.role == "total" and totals[m.account][0] is not row):
            continue
        acc = chart[m.account]
        for (period, scenario), cell in row.cells.items():
            scale = table.scale if acc.is_money else 1
            facts.append(Fact(m.account, m.role, period, scenario, fix(acc, cell.value) * scale, row.label,
                              cell.ref, cell.raw, m.confidence, m.method))
    return facts


def _sum_by_account(facts):
    out = defaultdict(float)
    for f in facts:
        out[(f.account, f.period, f.scenario)] += f.value
    return dict(out)


def _check(chart, table, facts, scale):
    """Compare each reported total with what the rows above it add up to."""
    checks, sums = [], _sum_by_account(facts)
    for period, scenario in sorted({(f.period, f.scenario) for f in facts}, key=str):
        def get(a):
            return sums.get((a, period, scenario))

        def group(g):
            vals = [v for (a, p, s), v in sums.items() if (p, s) == (period, scenario)
                    and a in chart and chart[a].group == g and chart[a].kind in {"line", "contra"}]
            return sum(vals) if vals else None

        def test(name, found, options, accounts):
            options = [o for o in options if o is not None]
            if found is None or not options:
                return
            best = min(options, key=lambda o: abs(o - found))
            tol = max(2.0 * scale if scale > 1 else 2.0, abs(found) * 1e-4)
            ok = abs(best - found) <= tol
            checks.append(Check(name, period, scenario, best, found, ok, table.sheet))
            if ok:
                for f in facts:
                    if (f.period, f.scenario) == (period, scenario) and accounts(f):
                        f.checked = True

        def member(g, total):
            return lambda f: f.account == total or (f.account in chart and chart[f.account].group == g and f.role == "line")

        rev, cogs, opex = get("total_revenue"), get("total_cogs"), get("total_opex")
        rev_sum, cogs_sum, opex_sum = group("revenue"), group("cogs"), group("opex")
        dna = get("dna") or 0.0
        test("Revenue lines add up", rev, [rev_sum], member("revenue", "total_revenue"))
        test("Cost of sales lines add up", cogs, [cogs_sum], member("cogs", "total_cogs"))
        if opex_sum is not None:
            test("Operating expense lines add up", opex,
                 [opex_sum, opex_sum + dna, opex_sum + (cogs_sum or 0), opex_sum + (cogs_sum or 0) + dna],
                 member("opex", "total_opex"))
        r = rev if rev is not None else rev_sum
        c = cogs if cogs is not None else cogs_sum
        o = opex if opex is not None else opex_sum
        gp = get("gross_profit")
        if r is not None and c is not None:
            test("Gross profit = revenue - cost of sales", gp, [r - c],
                 lambda f: f.account in {"gross_profit", "total_revenue", "total_cogs"})
        g = gp if gp is not None else (r - c if r is not None and c is not None else r)
        if g is not None and o is not None:
            for name, acc in (("EBITDA", "ebitda"), ("Operating income", "operating_income")):
                test(f"{name} = gross profit - operating expenses", get(acc),
                     [g - o, g - o - dna] if acc == "operating_income" else [g - o, g - o + dna],
                     lambda f, acc=acc: f.account in {acc, "total_opex"})
        start = [get("operating_income")] if get("operating_income") is not None else (
            [get("ebitda") - dna, get("ebitda")] if get("ebitda") is not None else
            [g - o - dna, g - o] if g is not None and o is not None else [])
        interest, tax, other = get("interest_expense") or 0, get("income_tax") or 0, get("other_income") or 0
        test("Net income ties to the lines above", get("net_income"), [s - interest - tax + other for s in start],
             lambda f: f.account in {"net_income", "interest_expense", "income_tax", "other_income", "dna",
                                     "operating_income", "ebitda"})
    return checks


def convert(path, chart: Chart | None = None, mapper=None, scale=None) -> Result:
    chart = chart or Chart.load()
    mapper = mapper or RuleMapper(chart)
    tables, issues = read_workbook(path)
    result = Result(str(path), next((t.currency for t in tables if t.currency), None), issues=issues)
    currencies = {t.currency for t in tables if t.currency}
    if len(currencies) > 1:
        issues.append(Issue("warning", f"More than one currency found: {', '.join(sorted(currencies))}. Nothing was converted"))
    if not tables:
        issues.append(Issue("error", "No financial table found"))

    parsed = []
    for t in tables:
        if scale:
            t.scale = scale
        elif t.scale > 1:
            issues.append(Issue("info", f"Read as multiples of {t.scale:,}", f"{t.sheet}!{t.header_ref}"))
        matches = mapper.match_all(t.rows, issues)
        rows = list(zip(t.rows, matches))
        result.rows += [(t, r, m) for r, m in rows]
        facts = _table_facts(chart, t, rows, issues)
        result.checks += _check(chart, t, facts, t.scale)
        parsed.append((sum(f.role != "kpi" for f in facts), t, facts))

    # The fullest table for a period wins; other tables only fill gaps or are compared with it.
    owner = {}
    for _, t, facts in sorted(parsed, key=lambda x: -x[0]):
        by_slot = defaultdict(list)
        for f in facts:
            by_slot[(f.account if f.role == "kpi" else "statement", f.period, f.scenario)].append(f)
        for slot, fs in by_slot.items():
            if slot not in owner:
                owner[slot] = t
                result.facts += fs
                result.statement.update(_sum_by_account(fs))
                continue
            for (a, p, s), v in _sum_by_account(fs).items():
                have = result.statement.get((a, p, s))
                if have is not None and abs(have - v) > max(2.0 * t.scale, abs(have) * 1e-3):
                    issues.append(Issue("warning", f"{chart[a].name} for {p} is {have:,.0f} on {owner[slot].sheet!r} "
                                        f"but {v:,.0f} on {t.sheet!r}; the first was used", fs[0].ref))

    for t, r, m in result.rows:
        if m.role == "unmapped":
            issues.append(Issue("error", f'"{r.label}" was not recognised and is left out', r.ref))
        elif m.confidence < SURE:
            name = chart[m.account].name if m.account else m.role
            issues.append(Issue("warning", f'"{r.label}" was read as {name} ({m.confidence:.0%} sure)', r.ref))
    for c in result.checks:
        if not c.ok:
            issues.append(Issue("error", f"{c.name} fails for {c.period} {c.scenario}: "
                                f"sheet says {c.found:,.0f}, rows give {c.expected:,.0f}", c.sheet))
    return result


def metrics(result: Result, scenario="actual"):
    """Ratios any business uses, plus burn and runway when there is a cash balance and a loss."""
    out, periods = {}, result.periods(scenario)
    for kind in "MQY":
        prev, months = None, {"M": 1, "Q": 3, "Y": 12}[kind]
        for p in (p for p in periods if p.kind == kind):
            def g(a, p=p):
                return result.get(a, p, scenario)
            m, rev = {}, g("total_revenue")
            profit = next((g(a) for a in ("operating_income", "ebitda") if g(a) is not None), None)
            if rev:
                if g("gross_profit") is not None:
                    m["Gross margin"] = g("gross_profit") / rev
                if profit is not None:
                    m["Operating margin"] = profit / rev
                if g("net_income") is not None:
                    m["Net margin"] = g("net_income") / rev
                if prev and (before := result.get("total_revenue", prev, scenario)):
                    m["Revenue growth"] = rev / before - 1
            net = g("net_income")
            if net is not None and net < 0 and (cash := g("cash_balance")) is not None:
                m["Monthly burn (net loss)"] = -net / months
                m["Runway (months)"] = cash / (-net / months)
            if m:
                out[p] = m
            prev = p
    return out
