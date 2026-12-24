"""Make an invented company's everyday Excel files, with known problems planted in them.

Sales, costs and a management report each month, where someone pastes the first two into the third. Beside them, a
monthly staff rota, a running purchase order tracker and a supplier list, connected only by the names people type.
The results saved in the cells are worked out here, separately from finsheet's own calculation engine.
Everything is made up.
"""
from __future__ import annotations

import datetime as dt
import json
import random
import shutil
import sys
from collections import defaultdict
from pathlib import Path

import xlsxwriter

REGIONS = ["North", "South", "East", "West"]
CATEGORIES = ["Coffee beans", "Packaging", "Freight", "Salaries", "Marketing", "Rent", "Software", "Insurance"]
SUPPLIERS = {"Coffee beans": ["Alta Vista Beans", "Finca Clara Export"], "Packaging": ["Oakridge Packaging", "Papel Verde"],
             "Freight": ["Nordic Freight", "Harbour Haulage"], "Salaries": ["Payday Services"], "Marketing": ["Bright Ideas Agency", "Print Corner"],
             "Rent": ["Dockside Properties"], "Software": ["Ledgerly", "Shiftboard Pro"], "Insurance": ["Meridian Cover"]}
STAFF = [("Ana Torres", "Roastery", 21), ("Ben Okafor", "Roastery", 19.5), ("Chloe Martin", "Warehouse", 17), ("Dev Patel", "Warehouse", 17.5),
         ("Elena Rossi", "Shop", 16), ("Farid Haddad", "Shop", 16.5), ("Grace Lin", "Office", 24), ("Hugo Silva", "Office", 26)]
PLANTED = [
    {"kind": "typed_over", "cell": "staff_rota_2025-03.xlsx › Rota!H5", "why": "one person's pay rate typed over"},
    {"kind": "name_mismatch", "cell": "Nordik Freight", "why": "misspelled in the order tracker"},
    {"kind": "not_in_list", "cell": "Quickprint Signs", "why": "supplier used but not on the list"},
    {"kind": "short_total", "cell": "costs_{p}.xlsx › By category!B12", "why": "total leaves out Insurance"},
    {"kind": "buried_number", "cell": "costs › Ledger", "why": "exchange rate 1.08 typed in every formula"},
    {"kind": "manual_copy", "cell": "management_report › Sales data", "why": "pasted from sales"},
    {"kind": "manual_copy", "cell": "management_report › Cost data", "why": "pasted from costs"},
    {"kind": "stale_copy", "cell": "management_report_2025-02.xlsx › Cost data!B6", "why": "ledger corrected after pasting"},
    {"kind": "typed_over", "cell": "management_report_2025-03.xlsx › Report!B12", "why": "marketing typed over"},
    {"kind": "odd_formula", "cell": "Report!D12", "why": "marketing variance has the opposite sign"},
    {"kind": "two_definitions", "cell": "Net sales", "why": "before refunds in sales, after refunds in the report"},
    {"kind": "error_cell", "cell": "management_report_2025-02.xlsx › Report!B21", "why": "divides by zero new customers"},
    {"kind": "unused_sheet", "cell": "Old targets 2023", "why": "nobody uses it"},
]


def book(path):
    wb = xlsxwriter.Workbook(str(path))
    return wb, {k: wb.add_format(v) for k, v in {
        "bold": {"bold": True}, "date": {"num_format": "yyyy-mm-dd"}, "money": {"num_format": "#,##0.00"},
        "head": {"bold": True, "bottom": 1}, "pct": {"num_format": "0.0%"}}.items()}


def make(out: Path):
    shutil.rmtree(out, ignore_errors=True)
    out.mkdir(parents=True)
    rng = random.Random(7)
    for m in (1, 2, 3):
        period = f"2025-{m:02d}"

        # ---- sales ----
        wb, f = book(out / f"sales_{period}.xlsx")
        ws = wb.add_worksheet("Orders")
        ws.write_row(0, 0, ["Date", "Order", "Region", "Channel", "Units", "Price", "Discount", "Net sales"], f["head"])
        by_region, count = defaultdict(float), defaultdict(int)
        n = 140 + 25 * m
        for i in range(n):
            region, units = rng.choice(REGIONS), rng.randint(5, 80)
            price, disc = rng.choice([11.5, 14, 18.25]), rng.choice([0, 0, 0, .05, .1])
            ws.write_datetime(i + 1, 0, dt.datetime(2025, m, rng.randint(1, 28)), f["date"])
            ws.write_row(i + 1, 1, [f"SO-{m}{i:04d}", region, rng.choice(["Web", "Wholesale"]), units, price, disc])
            net = units * price * (1 - disc)
            ws.write_formula(i + 1, 7, f"=E{i + 2}*F{i + 2}*(1-G{i + 2})", f["money"], net)
            by_region[region] += net
            count[region] += 1
        s = wb.add_worksheet("Summary")
        s.write(0, 0, f"Sales summary {period}", f["bold"])
        s.write_row(2, 0, ["Region", "Net sales", "Orders"], f["head"])
        for i, r in enumerate(REGIONS):
            s.write(3 + i, 0, r)
            s.write_formula(3 + i, 1, f"=SUMIFS(Orders!H:H,Orders!C:C,A{4 + i})", f["money"], by_region[r])
            s.write_formula(3 + i, 2, f"=COUNTIF(Orders!C:C,A{4 + i})", None, count[r])
        s.write(7, 0, "Net sales", f["bold"])
        s.write_formula(7, 1, "=SUM(B4:B7)", f["money"], sum(by_region.values()))
        s.write_formula(7, 2, "=SUM(C4:C7)", None, n)
        wb.close()

        # ---- costs ----
        wb, f = book(out / f"costs_{period}.xlsx")
        ws = wb.add_worksheet("Ledger")
        ws.write_row(0, 0, ["Date", "Supplier", "Category", "Currency", "Amount", "Amount USD"], f["head"])
        size = {"Coffee beans": 2300, "Packaging": 420, "Freight": 510, "Salaries": 5200, "Marketing": 1500, "Rent": 1300,
                "Software": 260, "Insurance": 310}
        cost, row = defaultdict(float), 1
        for cat in CATEGORIES:
            for _ in range(6 + (m if cat in {"Coffee beans", "Freight"} else 0)):
                cur, amount = rng.choice(["USD", "USD", "EUR"]), round(size[cat] * rng.uniform(.7, 1.3), 2)
                ws.write_datetime(row, 0, dt.datetime(2025, m, rng.randint(1, 28)), f["date"])
                ws.write_row(row, 1, [rng.choice(SUPPLIERS[cat]), cat, cur, amount])
                usd = amount * 1.08 if cur == "EUR" else amount
                ws.write_formula(row, 5, f'=IF(D{row + 1}="EUR",E{row + 1}*1.08,E{row + 1})', f["money"], usd)
                cost[cat] += usd
                row += 1
        s = wb.add_worksheet("By category")
        s.write(0, 0, f"Costs by category {period}", f["bold"])
        s.write_row(2, 0, ["Category", "Amount USD"], f["head"])
        for i, cat in enumerate(CATEGORIES):
            s.write(3 + i, 0, cat)
            s.write_formula(3 + i, 1, f"=SUMIFS(Ledger!F:F,Ledger!C:C,A{4 + i})", f["money"], cost[cat])
        s.write(11, 0, "Total costs", f["bold"])
        s.write_formula(11, 1, "=SUM(B4:B10)", f["money"], sum(cost[c] for c in CATEGORIES[:-1]))  # planted
        wb.close()

        # ---- staff rota ----
        wb, f = book(out / f"staff_rota_{period}.xlsx")
        ro, st = wb.add_worksheet("Rota"), wb.add_worksheet("Staff")
        st.write_row(0, 0, ["Name", "Team", "Hourly rate"], f["head"])
        for i, person in enumerate(STAFF):
            st.write_row(i + 1, 0, person)
        ro.write_row(0, 0, ["Name", "Team", "Week 1", "Week 2", "Week 3", "Week 4", "Hours", "Rate", "Cost"], f["head"])
        hours_all = cost_all = 0
        for i, (who, team, rate) in enumerate(STAFF):
            k, weeks = i + 2, [rng.choice([32, 36, 40, 40, 44]) for _ in range(4)]
            ro.write_row(i + 1, 0, [who, team, *weeks])
            ro.write_formula(i + 1, 6, f"=SUM(C{k}:F{k})", None, sum(weeks))
            if m == 3 and k == 5:
                rate = 19.0  # planted
                ro.write(i + 1, 7, rate, f["money"])
            else:
                ro.write_formula(i + 1, 7, f"=VLOOKUP(A{k},Staff!A:C,3,FALSE)", f["money"], rate)
            ro.write_formula(i + 1, 8, f"=G{k}*H{k}", f["money"], sum(weeks) * rate)
            hours_all, cost_all = hours_all + sum(weeks), cost_all + sum(weeks) * rate
        ro.write(len(STAFF) + 1, 0, "Total", f["bold"])
        ro.write_formula(len(STAFF) + 1, 6, f"=SUM(G2:G{len(STAFF) + 1})", None, hours_all)
        ro.write_formula(len(STAFF) + 1, 8, f"=SUM(I2:I{len(STAFF) + 1})", f["money"], cost_all)
        wb.close()

        # ---- management report ----
        wb, f = book(out / f"management_report_{period}.xlsx")
        r = wb.add_worksheet("Report")
        sd = wb.add_worksheet("Sales data")
        sd.write(0, 0, "Paste from the sales file")
        sd.write_row(2, 0, ["Region", "Net sales"], f["head"])
        for i, reg in enumerate(REGIONS):
            sd.write_row(3 + i, 0, [reg, by_region[reg]])
        cd = wb.add_worksheet("Cost data")
        cd.write(0, 0, "Paste from the costs file")
        cd.write_row(2, 0, ["Category", "Amount USD"], f["head"])
        pasted = dict(cost)
        if m == 2:
            pasted["Freight"] = round(cost["Freight"] - 640, 2)  # planted
        for i, cat in enumerate(CATEGORIES):
            cd.write_row(3 + i, 0, [cat, pasted[cat]])
        old = wb.add_worksheet("Old targets 2023")
        old.write_row(0, 0, ["Quarter", "Target"], f["head"])
        for i, t in enumerate([210000, 225000, 240000, 260000]):
            old.write_row(1 + i, 0, [f"Q{i + 1}", t])

        r.write(0, 0, "Brightwater Coffee (invented) - management report", f["bold"])
        r.write(1, 0, dt.date(2025, m, 1).strftime("%B %Y"))
        r.write_row(2, 0, ["USD", "Actual", "Budget", "Variance"], f["head"])
        A, B = {}, {}
        refunds, cash, new = round(rng.uniform(1500, 4000), 2), 310000 - 9000 * m, 0 if m == 2 else 12 + m
        A[4], A[5] = sum(by_region.values()), refunds
        A[6] = A[4] - A[5]
        for i, cat in enumerate(CATEGORIES):
            A[(7 + i) if i < 3 else (8 + i)] = pasted[cat]
        real_marketing = A[12]
        if m == 3:
            A[12] = 6500.0  # planted
        A[10] = A[6] - (A[7] + A[8] + A[9])
        A[16] = sum(A[k] for k in range(11, 16))
        A[17] = A[10] - A[16]
        B.update({4: 110000 + 14000 * m, 5: 2500, 7: 17500, 8: 2700, 9: 4000, 11: 32000, 12: 9500, 13: 8000, 14: 1600, 15: 1900})
        B[6] = B[4] - B[5]
        B[10] = B[6] - (B[7] + B[8] + B[9])
        B[16] = sum(B[k] for k in range(11, 16))
        B[17] = B[10] - B[16]
        names = {4: "Gross sales", 5: "Refunds", 6: "Net sales", 10: "Gross profit", 16: "Operating costs", 17: "Operating profit"}
        names.update({(7 + i) if i < 3 else (8 + i): c for i, c in enumerate(CATEGORIES)})
        total = {6: "={c}4-{c}5", 10: "={c}6-SUM({c}7:{c}9)", 16: "=SUM({c}11:{c}15)", 17: "={c}10-{c}16"}
        for k in range(4, 18):
            bold = f["bold"] if k in total else None
            r.write(k - 1, 0, names[k], bold)
            if k in total:
                r.write_formula(k - 1, 1, total[k].format(c="B"), f["money"], A[k])
                r.write_formula(k - 1, 2, total[k].format(c="C"), f["money"], B[k])
            else:
                if k == 4:
                    r.write_formula(k - 1, 1, "=SUM('Sales data'!B4:B7)", f["money"], A[k])
                elif k == 5 or (k == 12 and m == 3):
                    r.write(k - 1, 1, A[k], f["money"])
                else:
                    r.write_formula(k - 1, 1, f"='Cost data'!B{k - 3 if k < 10 else k - 4}", f["money"], A[k])
                r.write(k - 1, 2, B[k], f["money"])
            if k == 12:
                r.write_formula(k - 1, 3, f"=C{k}-B{k}", f["money"], B[k] - A[k])  # planted
            else:
                r.write_formula(k - 1, 3, f"=B{k}-C{k}", f["money"], A[k] - B[k])
        r.write(17, 0, "Gross margin")
        r.write_formula(17, 1, "=B10/B6", f["pct"], A[10] / A[6])
        r.write(18, 0, "Cash at bank")
        r.write(18, 1, cash, f["money"])
        r.write(19, 0, "New customers")
        r.write(19, 1, new)
        r.write(20, 0, "Sales per new customer")
        r.write_formula(20, 1, "=B6/B20", f["money"], A[6] / new if new else "#DIV/0!")
        wb.close()
        if m == 3:
            truth = {"planted": PLANTED, "march_marketing": {"typed": A[12], "real": real_marketing},
                     "march_operating_profit": {"reported": A[17], "corrected": A[17] + A[12] - real_marketing}}

    # ---- running files, with no month in the name ----
    wb, f = book(out / "supplier_list.xlsx")
    ws = wb.add_worksheet("Suppliers")
    ws.write_row(0, 0, ["Supplier", "Category", "Payment days", "Contact"], f["head"])
    listed = [(name, cat) for cat, names in SUPPLIERS.items() for name in names]
    for i, (name, cat) in enumerate(listed):
        ws.write_row(i + 1, 0, [name, cat, rng.choice([14, 30, 60]), f"contact{i + 1}@example.com"])
    wb.close()
    wb, f = book(out / "purchase_orders.xlsx")
    ws, by = wb.add_worksheet("Orders"), wb.add_worksheet("By supplier")
    ws.write_row(0, 0, ["PO number", "Date", "Supplier", "Ordered by", "Amount", "Status"], f["head"])
    spent, last = defaultdict(float), 60
    for i in range(last):
        name = "Quickprint Signs" if i in (22, 41) else "Nordik Freight" if i in (17, 35) else rng.choice(listed)[0]  # planted
        amount = round(rng.uniform(120, 4800), 2)
        ws.write(i + 1, 0, f"PO-{1200 + i}")
        ws.write_datetime(i + 1, 1, dt.datetime(2025, 1 + i // 20, 1 + i % 20), f["date"])
        ws.write_row(i + 1, 2, [name, rng.choice(STAFF)[0], amount, rng.choice(["Open", "Received", "Paid"])])
        spent[name] += amount
    by.write_row(0, 0, ["Supplier", "Ordered"], f["head"])
    for i, (name, _) in enumerate(listed):
        by.write(i + 1, 0, name)
        by.write_formula(i + 1, 1, f"=SUMIFS(Orders!E:E,Orders!C:C,A{i + 2})", f["money"], spent[name])
    by.write(len(listed) + 1, 0, "Total", f["bold"])
    by.write_formula(len(listed) + 1, 1, f"=SUM(B2:B{len(listed) + 1})", f["money"], sum(spent[n] for n, _ in listed))
    wb.close()
    return truth


if __name__ == "__main__":
    where = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / "company"
    truth = make(where)
    (Path(__file__).parent / "answers.json").write_text(json.dumps(truth, indent=2, ensure_ascii=False))
    print(f"wrote {len(list(where.glob('*.xlsx')))} workbooks to {where}")
