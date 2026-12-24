import http.client
import io
import json
import shutil
import sys
import threading
import time
import zipfile
from pathlib import Path

import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).parent.parent / "demo"))
from make_company import make  # noqa: E402

from finsheet import app as appmod
from finsheet.delivery import deliver
from finsheet.tools import ToolError, Workspace, call


@pytest.fixture(scope="module")
def company(tmp_path_factory):
    d = tmp_path_factory.mktemp("c") / "company"
    make(d)
    return d


@pytest.fixture(scope="module")
def ws(company):
    return Workspace(company)


@pytest.fixture
def known(ws):
    return "\n".join(call(ws, n, {})[0] for n in ("overview", "problems"))


def one(*steps, title="A change"):
    return {"changes": [{"title": title, "steps": list(steps)}], "handover": []}


def test_rate_moved_to_a_setting_changes_no_figure(ws, known, tmp_path):
    rec = deliver(ws, one({"do": "add_sheet", "file": "costs", "sheet": "Settings", "rows": [["Setting", "Value"], ["Euro rate", 1.08]]},
                          {"do": "replace", "file": "costs", "sheet": "Ledger", "range": "F2:F200", "find": "1.08", "with": "Settings!$B$2"}),
                  tmp_path / "d", known)
    assert rec["figures"] == [] and rec["kept"] > 3000 and rec["files"] == [f"costs_2025-0{i}.xlsx" for i in (1, 2, 3)]
    assert "Settings!$B$2" in openpyxl.load_workbook(tmp_path / "d" / "costs_2025-02.xlsx")["Ledger"]["F2"].value


def test_copy_uses_recalculated_figures_and_flows_through(ws, known, tmp_path):
    rec = deliver(ws, one({"do": "copy", "file": "costs", "sheet": "By category", "range": "B4:B11", "to_file": "management report",
                           "to_sheet": "Cost data", "to_cell": "B4"}), tmp_path / "d", known)
    assert rec["files"] == ["management_report_2025-02.xlsx"]
    assert ["Operating profit", "management_report_2025-02.xlsx › Report!B17", "39,473.88", "38,833.88", True] in rec["figures"]


def test_correct_and_new_month(ws, known, tmp_path):
    f = next(f for f in ws.findings if f.cells == ["management_report_2025-03.xlsx › Report!B12"])
    rec = deliver(ws, one({"do": "correct", "finding": f.id}, {"do": "new_file", "file": "costs_2025-04.xlsx", "from": "costs"},
                          {"do": "set", "file": "costs_2025-04.xlsx", "sheet": "Ledger", "cell": "E2", "value": None}), tmp_path / "d", known)
    assert set(rec["files"]) == {"management_report_2025-03.xlsx", "costs_2025-04.xlsx"}
    assert any(x[0] == "Operating profit" and x[3] == "40,710.43" for x in rec["figures"])
    assert (tmp_path / "d" / "What changed.html").exists()


@pytest.mark.parametrize("step,why", [
    ({"do": "run", "file": "costs"}, "Unknown step"),
    ({"do": "set", "file": "costs", "sheet": "Ledger"}, "needs: cell, value"),
    ({"do": "set", "file": "../x.xlsx", "sheet": "A", "cell": "A1", "value": 1}, "No file"),
    ({"do": "new_file", "file": "../x.xlsx", "from": "costs"}, "must be a new"),
    ({"do": "set", "file": "costs", "sheet": "Ledger", "cell": "E2", "value": 48213}, "not from the files"),
    ({"do": "set", "file": "costs", "sheet": "By category", "cell": "B12", "value": "=1/0"}, "would show errors"),
    ({"do": "replace", "file": "supplier_list.xlsx", "sheet": "Suppliers", "range": "A1:A9", "find": "Nobody", "with": "X"}, "is not in"),
    ({"do": "correct", "finding": "F99"}, "No finding"),
])
def test_bad_changes_are_refused_and_nothing_is_delivered(ws, known, tmp_path, step, why):
    with pytest.raises(ToolError, match=why):
        deliver(ws, one(step), tmp_path / "d", known)
    assert list(tmp_path.iterdir()) == []


def test_originals_never_change(company, ws, known, tmp_path):
    before = {p.name: p.read_bytes() for p in company.iterdir()}
    deliver(ws, one({"do": "fill", "file": "costs", "sheet": "Ledger", "range": "F2:F30", "formula": "=E2*2"}), tmp_path / "d", known)
    assert before == {p.name: p.read_bytes() for p in company.iterdir()}


class Client:
    def __init__(self, results):
        self.info = json.loads((results / ".server.json").read_text())

    def __call__(self, path, body=None, key=None, host=None, raw=False):
        c = http.client.HTTPConnection("127.0.0.1", self.info["port"], timeout=30)
        head = {"X-Finsheet": self.info["key"] if key is None else key, **({"Host": host} if host else {})}
        c.request("GET" if body is None else "POST", path, None if body is None else json.dumps(body), head)
        r = c.getresponse()
        data = r.read()
        return r.status, data if raw or path == "/" else json.loads(data)


@pytest.fixture
def live(company, tmp_path):
    folder = tmp_path / "files"
    shutil.copytree(company, folder)
    t = threading.Thread(target=appmod.run, args=(folder, tmp_path / "r"), daemon=True)
    t.start()
    while not (tmp_path / "r" / ".server.json").exists():
        time.sleep(0.02)
    c = Client(tmp_path / "r")
    ready(c)
    yield c, folder
    c("/cli/stop", {})
    t.join(10)
    assert not t.is_alive() and not (tmp_path / "r" / ".server.json").exists()


def ready(c):
    for _ in range(500):
        s = c("/api/state")[1]
        if s["stage"] in {"ready", "error"}:
            return s
        time.sleep(0.02)
    raise AssertionError("never ready")


def test_only_the_page_with_the_key_gets_in(live):
    c, _ = live
    assert c("/")[0] == 200
    assert c("/api/state", key="wrong")[0] == 403 and c("/api/message", {"text": "x"}, key="")[0] == 403
    assert c("/", host="evil.example")[0] == 403 and c("/api/state", host="evil.example:80")[0] == 403
    assert c("/../../etc/passwd")[0] == 404


def test_the_whole_job(live):
    c, folder = live
    s = c("/api/state")[1]
    f = next(x for x in s["findings"] if x["cells"] == ["management_report_2025-03.xlsx › Report!B12"])
    c("/cli/tool", {"name": "problems", "args": {}})
    plan = {"summary": "Monthly reporting.", "reports": [], "questions": ["Was 6,500 on purpose?"], "improvements": [
        {"title": "Restore marketing", "why": "Typed in as 6,500.", "how": "Put it back.", "kind": "correct", "effort": "minutes",
         "findings": [f["id"]], "evidence": f["cells"]},
        {"title": "Keep one folder", "why": "Files are spread out.", "how": "Use one folder.", "kind": "simplify", "effort": "minutes",
         "findings": [], "evidence": f["cells"]}]}
    assert "Accepted" in c("/cli/submit", {"plan": plan})[1]["text"]
    c("/api/decide", {"ids": [f["id"]], "choice": "yes"})
    c("/api/decide", {"ids": ["idea: Keep one folder"], "choice": "fine"})
    assert c("/cli/wait", {"seconds": 0})[1]["text"] == ""
    threading.Timer(0.2, c, ("/api/message", {"text": "Make the changes I approved."})).start()
    said = c("/cli/wait", {"seconds": 10})[1]["text"]
    assert "Make the changes" in said and f"{f['id']}: APPROVED" in said and "Keep one folder: leave it" in said
    assert c("/cli/wait", {"seconds": 0})[1]["text"] == ""  # delivered once
    assert c("/api/package", {})[0] == 400
    other = next(x["id"] for x in s["findings"] if x["fixable"] and x["id"] != f["id"])
    assert "not approved" in c("/cli/deliver", {"plan": one({"do": "correct", "finding": other})})[1]["error"]
    assert "40,710.43" in c("/cli/deliver", {"plan": one({"do": "correct", "finding": f["id"]})})[1]["text"]
    status, data = c("/api/package", {}, raw=True)
    assert status == 200 and set(zipfile.ZipFile(io.BytesIO(data)).namelist()) == {"management_report_2025-03.xlsx", "What changed.html"}
    assert c("/cli/reply", {"text": "You spent 99,999.99 on it."})[1]["error"]
    assert not c("/cli/reply", {"text": "Profit is now 40,710.43."})[1]["error"]
    assert c("/api/state")[1]["chat"][-1]["text"] == "Profit is now 40,710.43."

    # A changed file is read again, the old plan goes, and answers about things that did not change stay.
    accepted = next(x for x in s["findings"] if x["kind"] == "unused_sheet")
    c("/api/decide", {"ids": [accepted["id"]], "choice": "fine"})
    (folder / "supplier_list.xlsx").unlink()
    for _ in range(300):
        s = c("/api/state")[1]
        if s["stage"] == "ready" and "supplier list" not in [r["name"] for r in s["reports"]]:
            break
        time.sleep(0.02)
    assert s["plan"] is None and s["delivery"] is None and s["decisions"][accepted["key"]]["choice"] == "fine"


def test_an_empty_folder_waits_for_files(tmp_path, company):
    (tmp_path / "files").mkdir()
    a = appmod.App(tmp_path / "files", tmp_path / "r")
    while a.stage not in {"ready", "error"}:
        time.sleep(0.01)
    assert "no .xlsx files" in a.error
    shutil.copy(company / "costs_2025-01.xlsx", tmp_path / "files")
    a.refresh()
    assert a.stage == "ready" and a.error == ""
