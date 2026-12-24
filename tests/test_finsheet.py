import datetime as dt
import json
import threading
from http.server import BaseHTTPRequestHandler, HTTPServer

import openpyxl
import pytest
import xlsxwriter

from finsheet import Chart, ModelMapper, convert, metrics, write_all
from finsheet.periods import Partial, Period, parse_period
from finsheet.reader import parse_number


@pytest.mark.parametrize("text,want", [
    ("Jan-25", "2025-01"), ("January 2025", "2025-01"), ("ene 2025", "2025-01"), ("2025-03", "2025-03"),
    ("31/12/2024", "2024-12"), ("12/31/2024", "2024-12"), ("Q3'25", "2025-Q3"), ("1Q24", "2024-Q1"),
    ("FY25", "2025"), ("2024A", "2024"), (2025, "2025"), (dt.datetime(2025, 5, 31), "2025-05"),
    ("Jan-25 Budget", "2025-01"), ("Month ended 30 June 2025", "2025-06"), ("Sept 2025", "2025-09"),
])
def test_periods(text, want):
    assert str(parse_period(text)) == want


@pytest.mark.parametrize("text", ["YTD 2025", "Total 2025", "Marketing", "Notes", 1234, 12.5, None, "Mar keting"])
def test_not_periods(text):
    assert parse_period(text) is None


def test_month_without_year():
    assert parse_period("Jan") == Partial("M", 1)
    assert parse_period("Q2") == Partial("Q", 2)


@pytest.mark.parametrize("raw,want", [
    ("(1,234.50)", -1234.5), ("$1,200", 1200), ("1.234,56", 1234.56), ("-", 0), ("12%", .12), ("€3.5k", 3500),
    ("1,200-", -1200), ("n/a", None), ("", None), (True, None),
])
def test_numbers(raw, want):
    assert parse_number(raw) == (pytest.approx(want) if want is not None else None)


def sheet(tmp_path, rows, name="P&L", formulas=None):
    path = tmp_path / "in.xlsx"
    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet(name)
    for r, row in enumerate(rows):
        for c, v in enumerate(row):
            if v is not None:
                ws.write(r, c, v)
    for ref, (f, v) in (formulas or {}).items():
        ws.write_formula(ref, f, None, v)
    wb.close()
    return path


def value(r, account, period, scenario="actual"):
    return next((v for (a, p, s), v in r.statement.items() if (a, str(p), s) == (account, period, scenario)), None)


def test_quarters_beside_full_year_with_spacer_columns(tmp_path):
    p = sheet(tmp_path, [["Acme GmbH, EUR '000"], [], [None, "Q1 24", "Q2 24", None, "FY2024A", None, "FY2025E", "Notes"],
                         ["Net sales", 10, 12, None, 50, None, 70, "strong year"], ["Cost of goods sold", -4, -5, None, -20, None, -28],
                         ["Gross profit", 6, 7, None, 30, None, 42]])
    r = convert(p)
    assert r.currency == "EUR"
    assert value(r, "total_revenue", "2024-Q1") == 10_000
    assert value(r, "total_revenue", "2024") == 50_000
    assert value(r, "total_revenue", "2025", "forecast") == 70_000
    assert value(r, "total_cogs", "2024") == 20_000  # costs are always positive
    assert all(c.ok for c in r.checks) and r.checks


def test_two_tables_on_one_sheet(tmp_path):
    p = sheet(tmp_path, [["2024"], [None, "Jan", "Feb"], ["Revenue", 100, 110], ["Rent", 10, 10], [],
                         ["2025"], [None, "Jan", "Feb"], ["Revenue", 200, 210], ["Rent", 20, 20]])
    r = convert(p)
    assert value(r, "total_revenue", "2024-01") == 100
    assert value(r, "total_revenue", "2025-01") == 200


def test_year_rolls_over(tmp_path):
    p = sheet(tmp_path, [["Year from Nov 2024"], [None, "Nov", "Dec", "Jan", "Feb"], ["Revenue", 1, 2, 3, 4]])
    assert value(convert(p), "total_revenue", "2025-02") == 4


def test_month_without_any_year_is_an_error_not_a_guess(tmp_path):
    r = convert(sheet(tmp_path, [[None, "Jan", "Feb"], ["Revenue", 1, 2]]))
    assert not r.facts and any(i.severity == "error" for i in r.issues)


def test_wrong_total_is_reported(tmp_path):
    p = sheet(tmp_path, [[None, "Jan-25", "Feb-25"], ["Product sales", 1000, 1000], ["Services revenue", 500, 500],
                         ["Total revenue", 1500, 1900]])
    r = convert(p)
    assert [str(c.period) for c in r.checks if not c.ok] == ["2025-02"]
    assert any("Revenue lines add up fails for 2025-02" in i.message for i in r.issues)


def test_partial_totals_are_not_counted_twice(tmp_path):
    p = sheet(tmp_path, [[None, "Jan-25", "Feb-25"], ["Revenue", 1000, 1000], ["Operating expenses"], ["Salaries", 300, 300],
                         ["Payroll taxes", 30, 30], ["Total payroll", 330, 330], ["Rent", 50, 50], ["Total operating expenses", 380, 380]],
              formulas={"B6": ("=SUM(B4:B5)", 330), "C6": ("=SUM(C4:C5)", 330)})
    r = convert(p)
    assert value(r, "opex_payroll", "2025-01") == 330
    assert all(c.ok for c in r.checks) and r.checks


def test_functional_sections_decide_the_account(tmp_path):
    p = sheet(tmp_path, [[None, "Jan-25", "Feb-25"], ["Sales & Marketing"], ["Salaries", 10, 10], ["Total Sales & Marketing", 10, 10],
                         ["Research & Development"], ["Salaries", 20, 20], ["Total Research & Development", 20, 20],
                         ["Total operating expenses", 30, 30]])
    r = convert(p)
    assert value(r, "opex_sales_marketing", "2025-01") == 10
    assert value(r, "opex_rnd", "2025-01") == 20


def test_unsaved_formula_is_an_error(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    for row in ([None, "Jan-25", "Feb-25"], ["Rent", 5, 5], ["Revenue", "=B2*2", 10]):
        ws.append(row)
    wb.save(tmp_path / "x.xlsx")
    r = convert(tmp_path / "x.xlsx")
    assert any("no saved result" in i.message for i in r.issues)
    assert value(r, "total_revenue", "2025-01") is None


def test_summary_sheet_does_not_double_the_figures(tmp_path):
    path = tmp_path / "two.xlsx"
    wb = xlsxwriter.Workbook(str(path))
    for name, rows in (("Summary", [["Revenue", 100, 120]]), ("Detail", [["Revenue", 100, 125], ["Rent", 5, 5], ["Payroll", 50, 50]])):
        ws = wb.add_worksheet(name)
        for r, row in enumerate([[None, "Jan-25", "Feb-25"], *rows]):
            for c, v in enumerate(row):
                if v is not None:
                    ws.write(r, c, v)
    wb.close()
    r = convert(path)
    assert value(r, "total_revenue", "2025-01") == 100
    assert any("Total revenue for 2025-02" in i.message for i in r.issues)


def test_metrics(tmp_path):
    p = sheet(tmp_path, [[None, "Jan-25", "Feb-25"], ["Revenue", 100, 110], ["Net loss", -50, -40], ["Cash balance", 500, 460]])
    m = {str(k): v for k, v in metrics(convert(p)).items()}
    assert m["2025-02"]["Revenue growth"] == pytest.approx(.1)
    assert m["2025-02"]["Runway (months)"] == pytest.approx(11.5)


def test_outputs_trace_to_cells_and_neutralise_formulas(tmp_path):
    p = sheet(tmp_path, [[None, "Jan-25", "Feb-25"], ["Revenue", 100, 110], ["=cmd()", 5, 5]])
    openpyxl_wb = openpyxl.load_workbook(p)
    openpyxl_wb.active["A3"].value = "=cmd()"
    openpyxl_wb.active["A3"].data_type = "s"
    openpyxl_wb.save(p)
    chart = Chart.load()
    files = write_all(convert(p, chart), chart, tmp_path / "out")
    wb = openpyxl.load_workbook(files[0])
    assert "P&L!B2" in wb["Statement (actual)"]["B2"].comment.text
    for ws in wb:
        assert not any(isinstance(c.value, str) and c.value.startswith("=") for row in ws.iter_rows() for c in row)
    assert json.loads(files[2].read_text())["facts"][0]["ref"] == "P&L!B2"


@pytest.fixture
def fake_model():
    seen = []

    class H(BaseHTTPRequestHandler):
        reply = None

        def do_POST(self):
            body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            seen.append(body)
            rows = json.loads(body["messages"][1]["content"])
            content = H.reply(rows)
            data = json.dumps({"choices": [{"message": {"content": content}}]}).encode()
            self.send_response(200)
            self.end_headers()
            self.wfile.write(data)

        def log_message(self, *a):
            pass

    srv = HTTPServer(("127.0.0.1", 0), H)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    yield f"http://127.0.0.1:{srv.server_port}/v1", seen, H
    srv.shutdown()


ODD = [[None, "Jan-25", "Feb-25"], ["Revenue", 987654, 987655], ["Zorblax programme", 43210, 43211]]


def test_model_maps_unknown_labels_and_never_sees_figures(tmp_path, fake_model):
    url, seen, H = fake_model
    H.reply = lambda rows: "```json\n" + json.dumps({"rows": [{"i": x["i"], "account": "opex_rnd", "confidence": .9} for x in rows]}) + "\n```"
    chart = Chart.load()
    r = convert(sheet(tmp_path, ODD), chart, ModelMapper(chart, url, "m"))
    assert value(r, "opex_rnd", "2025-01") == 43210
    sent = json.dumps(seen)
    assert "Zorblax" in sent and "43210" not in sent and "987654" not in sent
    assert len(json.loads(seen[0]["messages"][1]["content"])) == 1  # the clear row was not sent


@pytest.mark.parametrize("reply", ["not json", '{"rows":[{"i":1,"account":"made_up","confidence":1}]}'])
def test_bad_model_answers_leave_the_row_for_review(tmp_path, fake_model, reply):
    url, _, H = fake_model
    H.reply = lambda rows: reply
    chart = Chart.load()
    r = convert(sheet(tmp_path, ODD), chart, ModelMapper(chart, url, "m"))
    assert value(r, "total_revenue", "2025-01") == 987654
    assert any("Zorblax" in i.message for i in r.issues)


def test_same_file_name_twice_keeps_both_outputs(tmp_path):
    from finsheet.cli import main
    paths = []
    for d in ("a", "b"):
        (tmp_path / d).mkdir()
        paths.append(str(sheet(tmp_path / d, [[None, "Jan-25", "Feb-25"], ["Revenue", 1, 2]])))
    assert main(["convert", *paths, "-o", str(tmp_path / "out")]) == 0
    assert sorted(p.name for p in (tmp_path / "out").glob("*.csv")) == ["in-2.csv", "in.csv"]
    wb = openpyxl.load_workbook(tmp_path / "out" / "in.standard.xlsx")
    assert not any(c.value == "'" for ws in wb for row in ws.iter_rows() for c in row)
