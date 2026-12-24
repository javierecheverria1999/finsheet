"""Text in a workbook must never run as code. The first four of these ran code in version 0.1.0 or could have."""
import os
import subprocess
import sys
import zipfile
from pathlib import Path

import openpyxl
import pytest

from finsheet import delivery
from finsheet.books import Folder
from finsheet.report import build
from finsheet.safe import Unsafe, check_pipeline, compile_formula
from finsheet.tools import Workspace, calc

SRC = str(Path(__file__).parent.parent / "src")
OFFSET = "=OFFSET('a, b, c'!A1,1,1)&\"+str(open(\"\"ran\"\",\"\"w\"\"))),0)#\""


def workbook(path, rows=(), sheets=()):
    path.parent.mkdir(exist_ok=True)
    wb = openpyxl.Workbook()
    for title, cells in [(None, rows), *sheets]:
        w = wb.active if title is None else wb.create_sheet(title)
        for r in cells:
            w.append(r)
    wb.save(path)


def open_folder(folder):
    """Everything that happens when a folder is opened. Being refused is fine."""
    try:
        ws = Workspace(folder)
        build(ws)
        return ws
    except (Unsafe, SystemExit):
        return None


@pytest.fixture
def folder(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    yield tmp_path / "f"
    assert not (tmp_path / "ran").exists(), "the workbook ran code"


def test_a_sheet_name_inside_offset(folder):
    workbook(folder / "costs.xlsx", [["x", OFFSET]], [("a, b, c", [[1]])])
    ws = open_folder(folder)
    delivery.calculate(Folder(folder))
    if ws:
        try:
            calc(ws, "costs.xlsx", "Sheet", OFFSET)
        except ValueError:
            pass


def test_a_sheet_name_with_a_new_line(folder):
    path = folder / "costs.xlsx"
    workbook(path, [[1], ["=A1+1"]])
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["xl/workbook.xml"] = parts["xl/workbook.xml"].replace(b'name="Sheet"', b'name="a&#10;open(\'ran\',\'w\')&#10;#"')
    with zipfile.ZipFile(path, "w") as z:
        for n, data in parts.items():
            z.writestr(n, data)
    open_folder(folder)


def test_a_sheet_name_with_quotes(folder):
    for m in (1, 2):
        rows = [[f"k{i}", i * 7.3 + m] for i in range(5)]
        workbook(folder / f"costs_2025-0{m}.xlsx", [*rows, ["t", "=SUM(B1:B5)"]])
        wb = openpyxl.Workbook()
        wb.active.title = '""";open("ran","w");"""'
        for r in rows:
            wb.active.append(r)
        wb.save(folder / f"report_2025-0{m}.xlsx")
    open_folder(folder)


@pytest.mark.skipif(os.name == "nt", reason="Windows has no such file names")
def test_a_file_name_with_a_new_line(folder):
    workbook(folder / "x\nopen('ran','w')\n#.xlsx", [[1], ["=A1+1"]])
    open_folder(folder)


def test_python_files_beside_the_workbooks(folder):
    workbook(folder / "costs.xlsx", [[1], ["=A1+1"]])
    for name in ("json", "openpyxl", "hashlib", "secrets", "finsheet"):
        (folder / f"{name}.py").write_text("open('../ran', 'w')\nraise SystemExit")
    run = "import sys; sys.path[:] = [p for p in sys.path if p]; from finsheet.cli import main; sys.exit(main())"

    def go(*a):
        return subprocess.run([sys.executable, "-c", run, *a], cwd=folder, env={**os.environ, "PYTHONPATH": SRC}, capture_output=True, text=True)
    out = go("start", ".", "--no-browser")
    go("stop")
    assert "Read 1 file" in out.stdout, out.stdout + out.stderr


def test_offset_still_works_on_awkward_sheet_names(folder):
    workbook(folder / "costs.xlsx", [["=OFFSET('a, b, c'!A1,1,0)"]], [("a, b, c", [[1], [42]])])
    values, unknown = delivery.calculate(Folder(folder))
    assert values["costs.xlsx", "Sheet", 1, 1] == 42 and not unknown


@pytest.mark.parametrize("source", [
    "__import__('os')", "open('x')", "x.run", "x.range.__func__", "x.__class__", "(1).__class__", "[q for q in (1,)]", "f'{x}'", "SUM.__globals__",
    "1) or (print(1)", "(yield)", "re", "math", "2 ** 9", "x['a']", "(y := 1)", "vars()", "Run", "rule", "RULES", "lambda: open", "1\nopen('x')",
])
def test_only_calculation_is_ever_run(source):
    with pytest.raises(Unsafe):
        compile_formula(source)


@pytest.mark.parametrize("line", [
    "import os", "print(1)", "@rule('a', 'b', (1, 1, 1, 1))\ndef f(x, r, c):\n    print(1)\n    return 1",
    "@rule('a', 'b', print(1))\ndef f(x, r, c):\n    'f'\n    return 1", "@rule('a', 'b', (1, 1, 1, 1))\ndef f(x, r, c=print(1)):\n    'f'\n    return 1",
    "@print\ndef f(x, r, c):\n    'f'\n    return 1", "from os import *", "if True:\n    print(1)", "RULES = 1",
])
def test_a_pipeline_holds_only_rules(line):
    with pytest.raises(Unsafe):
        check_pipeline(line)


def test_formula_results_cannot_add_script_to_the_report(folder):
    bad = "<img src=x onerror=alert(1)>"
    for m, first in (("01", '=B1&"x"'), ("02", "typed")):
        workbook(folder / f"costs_2025-{m}.xlsx", [["Name", bad], ["Copy", first], ["Again", "=B2&B1"]])
    assert "<img" not in build(Workspace(folder))
