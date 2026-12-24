import json
import re
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).parent.parent / "demo"))
from make_company import make  # noqa: E402

from finsheet import runtime
from finsheet.agents import AgentError, run_agents
from finsheet.books import split_name
from finsheet.cli import main
from finsheet.formula import Unsupported, parse, to_python
from finsheet.runtime import ExcelError, Run
from finsheet.tools import Workspace, call, check_plan


@pytest.fixture(scope="module")
def company(tmp_path_factory):
    d = tmp_path_factory.mktemp("c") / "company"
    return d, make(d)


@pytest.fixture(scope="module")
def ws(company):
    return Workspace(company[0])


def calc(formula, cells=None, at=(20, 20)):
    """Evaluate one formula over a small sheet."""
    cells = {(int(re.sub(r"\D", "", k)), ord(k[0]) - 64): v for k, v in (cells or {}).items()}
    fn = eval(f"lambda x, r, c: {to_python(parse(formula), *at)}", dict(vars(runtime)))
    run = Run({("b", "S"): cells}, [("b", "S", (*at, *at), False, fn)])
    v = run.value("b", "S", *at)
    return v.code if isinstance(v, ExcelError) else v


@pytest.mark.parametrize("formula,want", [
    ("=1+2*3^2", 19), ("=-2^2", 4), ("=10-4-3", 3), ("=2/4*2", 1), ("=50%*8", 4), ("=(1+2)*3", 9),
    ('="a"&1&"b"', "a1b"), ("=1/0", "#DIV/0!"), ("=IFERROR(1/0,7)", 7), ('=IF("A"="a",1,2)', 1),
    ("=ROUND(2.5,0)", 3), ("=ROUND(-2.5,0)", -3), ("=ROUND(1.005,2)", 1.01), ("=MOD(-3,5)", 2),
    ("=SUM(A1:A4)", 6), ("=A4+1", "#VALUE!"), ("=A5*2", 0), ("=A5=\"\"", True), ("=A1*2", 2), ("=B1*2", "#VALUE!"),
    ("=AVERAGE(A1:A4)", 2), ("=COUNTA(A1:A5)", 4), ('=SUMIF(A1:A3,">1")', 5), ('=COUNTIF(A1:B4,"x*")', 2),
    ("=VLOOKUP(2,A1:B3,2,FALSE)", "y"), ("=VLOOKUP(9,A1:B3,2,FALSE)", "#N/A"), ("=INDEX(A1:A3,MATCH(3,A1:A3,0))", 3),
    ("=ISERROR(1/0)", True), ("=SUM(OFFSET(A3,0,0,-2,1))", 5), ("=MONTH(DATE(2025,14,1))", 2), ("=IF(A1>5,1/0,3)", 3),
])
def test_formulas_behave_like_excel(formula, want):
    got = calc(formula, {"A1": 1, "A2": 2, "A3": 3, "A4": "text", "B1": "xx", "B2": "y", "B3": "z", "B4": "Xy"})
    assert got == (pytest.approx(want) if isinstance(want, (int, float)) and not isinstance(want, bool) else want)


@pytest.mark.parametrize("formula", ["=TODAY()", "=SUM((A1:A3>1)*1)", "=UNKNOWNFN(1)", "={array formula}", "=MyName+1"])
def test_what_cannot_be_translated_says_so(formula):
    with pytest.raises(Unsupported):
        to_python(parse(formula), 5, 5)


def test_very_long_chains_and_cycles():
    step = lambda x, r, c: x(r - 1, c) + 1  # noqa: E731
    run = Run({("b", "S"): {(1, 1): 0, (30000, 1): None}}, [("b", "S", (2, 1, 30000, 1), False, step)])
    assert run.value("b", "S", 30000, 1) == 29999
    loop = Run({("b", "S"): {}}, [("b", "S", (1, 1, 1, 1), False, lambda x, r, c: x(1, 2)), ("b", "S", (1, 2, 1, 2), False, lambda x, r, c: x(1, 1))])
    assert isinstance(loop.value("b", "S", 1, 1), ExcelError)


@pytest.mark.parametrize("stem,want", [("Sales 2025-03", ("sales", "2025-03")), ("rota_Mar 2025", ("rota", "2025-03")),
                                       ("202503 costs", ("costs", "2025-03")), ("Marketing plan", ("marketing plan", ""))])
def test_file_names(stem, want):
    assert split_name(stem) == want


def test_finds_every_planted_problem_and_nothing_else(ws, company):
    planted = company[1]["planted"]
    left = list(ws.findings)
    for p in planted:
        hit = next((f for f in left if f.kind == p["kind"] and (
            p["cell"].split("_")[-1].replace("{p}", "2025-01") in " ".join(f.cells) + f.detail
            or p["cell"] in " ".join(f.cells) + f.detail or p["cell"].replace("_", " ") in f.detail)), None)
        assert hit, f"missed {p}"
        left.remove(hit)
    assert not left


def test_pipeline_matches_every_saved_result(ws):
    assert sum(p.cells for p in ws.proof) > 900
    assert all(p.matched == p.cells and not p.wrong for p in ws.proof)


def test_correcting_a_cell_shows_the_true_profit(ws, company):
    f = next(f for f in ws.findings if f.cells == ["management_report_2025-03.xlsx › Report!B12"])
    profit = next(c for c in ws.impact(f) if c[1].endswith("Report!B17"))
    truth = company[1]["march_operating_profit"]
    assert profit[3:] == (pytest.approx(truth["reported"]), pytest.approx(truth["corrected"]))


def test_generated_pipeline_runs_on_its_own(ws, company, tmp_path):
    script = tmp_path / "pipeline.py"
    script.write_text(ws.pipeline[0], "utf-8")
    r = subprocess.run([sys.executable, str(script), str(company[0]), "2025-03"], capture_output=True, text=True)
    assert r.returncode == 0, r.stderr
    rows = (tmp_path / "results_2025-03.csv").read_text()
    # It applies the usual logic, so the typed-over marketing figure is calculated again.
    line = next(x for x in rows.splitlines() if x.startswith("management report,Report,B17,"))
    assert float(line.rsplit(",", 1)[1]) == pytest.approx(company[1]["march_operating_profit"]["corrected"])


def test_fix_writes_copies_and_leaves_originals(company, tmp_path):
    before = {p.name: p.read_bytes() for p in company[0].iterdir()}
    fid = next(f.id for f in Workspace(company[0]).findings if f.kind == "short_total")
    assert main(["fix", str(company[0]), "--only", fid, "-o", str(tmp_path / "fixed")]) == 0
    assert openpyxl.load_workbook(tmp_path / "fixed" / "costs_2025-03.xlsx")["By category"]["B12"].value == "=SUM(B4:B11)"
    assert before == {p.name: p.read_bytes() for p in company[0].iterdir()}


def good_plan(ws):
    f = next(f for f in ws.findings if f.kind == "typed_over")
    return {"summary": "Monthly reporting.", "reports": [{"name": "costs", "purpose": "Costs", "monthly_steps": []}],
            "improvements": [{"title": "Restore the formula", "why": "It is typed in as 6,500.", "how": "Put it back.", "kind": "correct",
                              "effort": "minutes", "findings": [f.id], "evidence": f.cells}], "questions": []}


def test_plans_with_invented_facts_are_sent_back(ws):
    seen = call(ws, "problems", {})[0]
    assert check_plan(ws, good_plan(ws), seen) == []
    for change, complaint in [
        (lambda i: i.update(evidence=["costs_2025-01.xlsx › Ledger!Z999"]), "not a filled cell"),
        (lambda i: i.update(evidence=["other.xlsx › Ledger!A1"]), "not a filled cell"),
        (lambda i: i.update(findings=["F99"]), "not a finding"),
        (lambda i: i.update(why="This cost 48,213 last year."), "did not come from any tool"),
    ]:
        plan = good_plan(ws)
        change(plan["improvements"][0])
        assert any(complaint in b for b in check_plan(ws, plan, seen)), complaint


def test_tools_explain_mistakes(ws):
    assert call(ws, "read", {"file": "nope.xlsx", "sheet": "x"})[1]
    assert "Sheets:" in call(ws, "read", {"file": "costs_2025-01.xlsx", "sheet": "x"})[0]
    assert "smaller range" in call(ws, "read", {"file": "sales_2025-01.xlsx", "sheet": "Orders", "area": "A1:H160"})[0]
    assert call(ws, "trace", {})[1] and call(ws, "delete", {})[1]


class Script:
    """A stand-in model that plays back fixed turns."""

    def __init__(self, turns):
        self.turns, self.sent = list(turns), []

    def start(self, system, task):
        self.sent.append(task)

    def turn(self, tools):
        return self.turns.pop(0)

    def results(self, results):
        self.sent.append(results)

    def say(self, text):
        self.sent.append(text)


def test_agents_explore_then_correct_a_rejected_plan(ws):
    bad = good_plan(ws)
    bad["improvements"][0]["evidence"] = ["made_up.xlsx › A!A1"]
    s = Script([("", [("1", "overview", {}), ("2", "problems", {})]), ("My notes", []), ("Done.", []),
                ("", [("3", "submit_plan", bad)]), ("", [("4", "submit_plan", good_plan(ws))])])
    notes, plan = run_agents(ws, s, log=lambda *_: None)
    assert notes == "My notes" and plan == good_plan(ws)
    assert "Not accepted" in s.sent[-1][0][1]


def test_agents_that_never_finish_stop(ws):
    with pytest.raises(AgentError):
        run_agents(ws, Script([("", [("1", "overview", {})])] * 60), log=lambda *_: None)


def test_mcp_server(company, tmp_path):
    msgs = [{"id": 1, "method": "initialize", "params": {}}, {"method": "notifications/initialized"}, {"id": 2, "method": "tools/list"},
            {"id": 3, "method": "tools/call", "params": {"name": "overview", "arguments": {}}}, {"id": 4, "method": "nope"}]
    r = subprocess.run([sys.executable, "-m", "finsheet.cli", "serve", str(company[0]), "-o", str(tmp_path)],
                       input="\n".join(json.dumps({"jsonrpc": "2.0", **m}) for m in msgs), capture_output=True, text=True)
    out = [json.loads(x) for x in r.stdout.splitlines()]
    assert [m["id"] for m in out] == [1, 2, 3, 4]
    assert "submit_plan" in [t["name"] for t in out[1]["result"]["tools"]]
    assert "staff rota" in out[2]["result"]["content"][0]["text"] and out[3]["error"]["code"] == -32601


def test_report_escapes_what_files_contain(company, tmp_path):
    d = tmp_path / "x"
    d.mkdir()
    wb = openpyxl.Workbook()
    wb.active.append(["<script>alert(1)</script>", "#REF!"])
    wb.save(d / "a.xlsx")
    assert main(["explore", str(d), "-o", str(tmp_path / "o")]) == 0
    assert "<script>" not in (tmp_path / "o" / "report.html").read_text()
