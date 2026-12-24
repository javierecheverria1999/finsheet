"""Make synthetic company workbooks, with the right answer for every figure.

Two splits share the same layout noise but use different wordings for the row labels:
  dev   used while writing the rules
  test  kept apart; do not tune the rules or the chart on it
All companies and figures are invented.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import random
import shutil
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_rowcol_to_cell

# account: (dev wordings, test wordings). Spanish wordings are listed separately.
W = {
    "rev_product": (["Product sales", "Sales of goods", "Store sales", "Online sales"], ["Goods sold", "Webshop orders", "Finished goods revenue", "Till takings"]),
    "rev_subscription": (["Subscription revenue", "SaaS revenue", "Subs rev"], ["Platform fees - recurring", "Annual plans", "Software licences & renewals"]),
    "rev_services": (["Services revenue", "Consulting revenue", "Implementation fees"], ["Client engagements", "Onboarding & training fees", "Billable hours"]),
    "rev_other": (["Other revenue", "Commission revenue"], ["Sundry sales", "Partner referral income"]),
    "rev_contra": (["Refunds", "Discounts", "Returns and allowances"], ["Less: credit notes", "Customer rebates", "Promo codes & money back"]),
    "total_revenue": (["Total revenue", "Net sales", "Total Sales"], ["Total net turnover", "Revenue, net", "TOTAL REVENUES"]),
    "cogs_materials": (["Raw materials", "Purchases", "Packaging"], ["Components & parts", "Stock purchases", "Ingredients"]),
    "cogs_labor": (["Direct labor", "Production wages"], ["Shop floor wages", "Factory staff", "Freelance delivery crew"]),
    "cogs_hosting": (["Hosting", "AWS", "Cloud hosting"], ["Azure / GCP", "Data centre", "Production servers"]),
    "cogs_shipping": (["Freight", "Shipping costs", "Logistics"], ["Courier & postage", "Inbound transport", "Carriage"]),
    "cogs_payments": (["Merchant fees", "Payment processing", "Stripe fees"], ["Card terminal charges", "PayPal & Adyen fees", "Acquirer commissions"]),
    "total_cogs": (["Total COGS", "Cost of goods sold", "Total cost of sales"], ["Total direct cost", "Cost of sales total", "Total cost of revenues"]),
    "gross_profit": (["Gross profit", "Gross margin"], ["GROSS PROFIT / (LOSS)", "Gross result"]),
    "opex_payroll": (["Salaries and wages", "Payroll", "Payroll taxes", "Staff costs"], ["Compensation", "Employer NI & pension", "People cost", "Office team salaries"]),
    "opex_sales_marketing": (["Marketing", "Advertising", "Google Ads"], ["Meta & LinkedIn campaigns", "Brand and PR agency", "Customer acquisition spend"]),
    "opex_software": (["Software subscriptions", "IT expenses"], ["Slack, Notion, GitHub etc", "Computer tools and licences"]),
    "opex_rent": (["Office rent", "Rent", "Utilities"], ["Premises", "Coworking space", "Gas, water & power"]),
    "opex_professional": (["Legal fees", "Accounting fees", "Professional fees"], ["Lawyers and auditors", "Bookkeeper", "External advisers"]),
    "opex_travel": (["Travel", "Travel & entertainment"], ["Flights and hotels", "Client dinners & trips"]),
    "opex_insurance": (["Insurance", "Business insurance"], ["D&O and liability cover", "Insurance premiums"]),
    "opex_general_admin": (["Office supplies", "Bank charges"], ["Stationery & postage", "Bank and admin costs"]),
    "opex_other": (["Miscellaneous", "Repairs and maintenance"], ["Sundries", "Van and equipment upkeep"]),
    "total_opex": (["Total operating expenses", "Total OpEx", "Total expenses"], ["Total overhead costs", "Operating costs total", "TOTAL OPERATING EXP."]),
    "ebitda": (["EBITDA"], ["EBITDA (unaudited)"]),
    "dna": (["Depreciation", "Depreciation & amortization"], ["Depn & amortisation", "Write-down of fixed assets"]),
    "interest_expense": (["Interest expense", "Loan interest"], ["Interest on bank facility", "Financing charges"]),
    "income_tax": (["Income tax", "Taxes"], ["Corporate income tax charge", "Tax provision"]),
    "net_income": (["Net income", "Net profit"], ["Net result for the period", "NET PROFIT/(LOSS) AFTER TAX"]),
    "cash_balance": (["Cash balance", "Ending cash"], ["Cash at bank (month end)", "Closing bank position"]),
    "headcount": (["Headcount", "Employees"], ["Heads at month end", "Staff number"]),
}
ES = {
    "rev_product": (["Venta de productos"], ["Venta de mercancías nacionales"]), "rev_subscription": (["Suscripciones"], ["Ingreso por planes mensuales"]),
    "rev_services": (["Ingresos por servicios"], ["Proyectos y asesorías"]), "rev_other": (["Otros ingresos operativos"], ["Ingresos varios"]),
    "rev_contra": (["Devoluciones"], ["Rebajas y notas de crédito"]), "total_revenue": (["Total ingresos", "Ventas netas"], ["Total de ingresos netos"]),
    "cogs_materials": (["Materia prima"], ["Insumos y empaque"]), "cogs_labor": (["Mano de obra directa"], ["Sueldos de producción"]),
    "cogs_hosting": (["Servidores"], ["Nube y hosting"]), "cogs_shipping": (["Fletes"], ["Paquetería y transporte"]),
    "cogs_payments": (["Comisiones de pago"], ["Comisiones por terminal"]), "total_cogs": (["Costo de ventas"], ["Total costos directos"]),
    "gross_profit": (["Utilidad bruta"], ["Resultado bruto"]), "opex_payroll": (["Sueldos y salarios", "Nómina"], ["Remuneraciones al personal", "Seguro social e Infonavit"]),
    "opex_sales_marketing": (["Publicidad"], ["Campañas en redes"]), "opex_software": (["Licencias de software"], ["Sistemas y cómputo"]),
    "opex_rent": (["Renta"], ["Arrendamiento de oficinas"]), "opex_professional": (["Honorarios"], ["Contador y abogados"]),
    "opex_travel": (["Viáticos"], ["Gastos de viaje"]), "opex_insurance": (["Seguros"], ["Pólizas y fianzas"]),
    "opex_general_admin": (["Gastos de oficina"], ["Papelería"]), "opex_other": (["Otros gastos"], ["Gastos diversos"]),
    "total_opex": (["Total gastos operativos"], ["Suma de gastos de operación"]), "ebitda": (["EBITDA"], ["UAFIDA"]),
    "dna": (["Depreciación"], ["Depreciaciones y amortizaciones"]), "interest_expense": (["Intereses"], ["Costo financiero"]),
    "income_tax": (["Impuestos"], ["ISR del periodo"]), "net_income": (["Utilidad neta"], ["Utilidad (pérdida) del ejercicio"]),
    "cash_balance": (["Saldo en bancos"], ["Efectivo al cierre"]), "headcount": (["Empleados"], ["Número de colaboradores"]),
}
KINDS = {  # share of revenue for each line
    "software": ({"rev_subscription": .85, "rev_services": .15}, {"cogs_hosting": .12, "cogs_payments": .03}, 1.05),
    "retail": ({"rev_product": .95, "rev_other": .05, "rev_contra": -.04}, {"cogs_materials": .48, "cogs_shipping": .07, "cogs_payments": .025}, .33),
    "manufacturing": ({"rev_product": .9, "rev_services": .1}, {"cogs_materials": .38, "cogs_labor": .2, "cogs_shipping": .04}, .27),
    "agency": ({"rev_services": .97, "rev_other": .03}, {"cogs_labor": .45}, .42),
    "restaurant": ({"rev_product": .92, "rev_other": .08, "rev_contra": -.02}, {"cogs_materials": .31, "cogs_labor": .2, "cogs_payments": .02}, .38),
}
OPEX = ["opex_payroll", "opex_sales_marketing", "opex_software", "opex_rent", "opex_professional", "opex_travel",
        "opex_insurance", "opex_general_admin", "opex_other"]
SECTIONS = {"en": ("Revenue", "Cost of sales", "Operating expenses"), "es": ("Ingresos", "Costo de ventas", "Gastos operativos")}
MES = "Ene Feb Mar Abr May Jun Jul Ago Sep Oct Nov Dic".split()


def build(path: Path, seed: int, split: str):
    rng = random.Random(f"{split}-{seed}")
    pick = 0 if split == "dev" else 1
    kind = rng.choice(list(KINDS))
    lang = "es" if rng.random() < .2 else "en"
    rev, cogs, opex_share = KINDS[kind]
    base = rng.choice([4e4, 2e5, 1.5e6])
    opt = {
        "kind": kind, "lang": lang,
        "thousands": rng.random() < .3, "negative_costs": rng.random() < .3, "sections": rng.random() < .7,
        "codes": rng.random() < .2, "ytd": rng.random() < .35, "margin_row": rng.random() < .4,
        "budget": rng.random() < .2, "transposed": rng.random() < .1, "text_numbers": rng.random() < .1,
        "kpis": rng.random() < .5, "cover": rng.random() < .3, "blank_rows": rng.random() < .6,
        "header": rng.choice(["date", "mon-yy", "Month YYYY", "split_year", "iso", "quarter", "title_year"]),
    }
    if opt["transposed"]:
        opt.update(budget=False, header=rng.choice(["date", "mon-yy", "iso"]), sections=False, codes=False)
    if opt["budget"] and opt["header"] == "split_year":
        opt["header"] = "mon-yy"
    scale = 1000 if opt["thousands"] else 1
    words = ES if lang == "es" else W

    def word(a):
        return rng.choice(words[a][pick])

    y0, m0 = rng.choice([2023, 2024, 2025]), 1 if opt["header"] == "title_year" else rng.randint(1, 12)
    n = rng.choice([6, 12, 12, 15]) if opt["header"] not in {"quarter", "title_year"} else rng.choice([4, 6]) if opt["header"] == "quarter" else 12
    if opt["header"] == "quarter":
        periods = [(y0 + i // 4, "Q", i % 4 + 1) for i in range(n)]
    else:
        periods = [(y0 + (m0 - 1 + i) // 12, "M", (m0 - 1 + i) % 12 + 1) for i in range(n)]
    scenarios = ["actual", "budget"] if opt["budget"] else ["actual"]
    cols = [(p, s) for p in periods for s in scenarios]

    # Figures, as shown on the sheet. Totals are sums of the rounded lines, as in a real sheet.
    digits = 1 if opt["thousands"] else rng.choice([0, 2])
    growth = rng.uniform(-.01, .06)
    level = {(p, s): base * (1 + growth) ** i * (3 if p[1] == "Q" else 1) * (1.05 if s == "budget" else 1)
             for i, p in enumerate(periods) for s in scenarios}
    chosen = ["opex_payroll", *rng.sample(OPEX[1:], rng.randint(3, 8))]
    weights = {a: rng.uniform(.4, 1) * (6 if a == "opex_payroll" else 1) for a in chosen}
    tot = sum(weights.values())
    shares = {**rev, **cogs, **{a: opex_share * w / tot for a, w in weights.items()},
              "dna": .015, "interest_expense": .008, "income_tax": .01}

    def figure(a, c):
        return round(level[c] * shares[a] * rng.uniform(.88, 1.12) / scale, digits)
    val = {a: {c: figure(a, c) for c in cols} for a in shares}
    cost = -1 if opt["negative_costs"] else 1

    def total(ids):
        return {c: round(sum(val[a][c] for a in ids), 2) for c in cols}
    val["total_revenue"], val["total_cogs"], val["total_opex"] = total(rev), total(cogs), total(chosen)
    val["gross_profit"] = {c: round(val["total_revenue"][c] - val["total_cogs"][c], 2) for c in cols}
    val["ebitda"] = {c: round(val["gross_profit"][c] - val["total_opex"][c], 2) for c in cols}
    val["net_income"] = {c: round(val["ebitda"][c] - val["dna"][c] - val["interest_expense"][c] - val["income_tax"][c], 2) for c in cols}
    cash, val["cash_balance"], val["headcount"] = base * 9 / scale, {}, {}
    for i, c in enumerate(cols):
        val["cash_balance"][c] = round(max(cash + sum(val["net_income"][k] for k in cols[:i + 1] if k[1] == c[1]), base / scale), digits)
        val["headcount"][c] = 5 + i // len(scenarios) + seed % 20

    # Rows: (label, account or None, formula children)
    rows, (s1, s2, s3) = [], SECTIONS[lang]

    def section(title):
        if opt["sections"]:
            rows.append((title, "section", None))
    section(s1)
    rows += [(word(a), a, None) for a in rev] + [(word("total_revenue"), "total_revenue", list(rev))]
    if opt["blank_rows"]:
        rows.append((None, None, None))
    section(s2)
    rows += [(word(a), a, None) for a in cogs] + [(word("total_cogs"), "total_cogs", list(cogs)), (word("gross_profit"), "gross_profit", None)]
    if opt["margin_row"]:
        rows.append(("Gross margin %" if lang == "en" else "Margen bruto %", "ratio", None))
    if opt["blank_rows"]:
        rows.append((None, None, None))
    section(s3)
    rows += [(word(a), a, None) for a in chosen] + [(word("total_opex"), "total_opex", chosen), (word("ebitda"), "ebitda", None)]
    rows += [(word(a), a, None) for a in ("dna", "interest_expense", "income_tax", "net_income")]
    if opt["kpis"]:
        rows += [(None, None, None), ("KPIs", "section", None), (word("cash_balance"), "cash_balance", None), (word("headcount"), "headcount", None)]

    wb = xlsxwriter.Workbook(str(path))
    if opt["cover"]:
        cover = wb.add_worksheet("Cover")
        cover.write(1, 1, "Management accounts")
        cover.write(2, 1, "Prepared by finance. Confidential.")
    sheet = rng.choice(["P&L", "Sheet1", "Income Statement", "PnL"])
    ws = wb.add_worksheet(sheet)
    fdate, fnum, fpct = wb.add_format({"num_format": "mmm-yy"}), wb.add_format({"num_format": "#,##0;(#,##0)"}), wb.add_format({"num_format": "0.0%"})
    bold = wb.add_format({"bold": True})
    company = f"{rng.choice(['Alder', 'Bramble', 'Cobalt', 'Dune', 'Ember', 'Fjord'])} {rng.choice(['Labs', 'Foods', 'Works', 'Trading', 'Studio'])}"

    def at(r, c):  # swap axes for a sideways sheet
        return (c, r) if opt["transposed"] else (r, c)

    ws.write(0, 0, company, bold)
    cur = "MXN" if lang == "es" else rng.choice(["USD", "EUR", "GBP"])
    title = ("Estado de resultados" if lang == "es" else "Profit and loss") + (f" {y0}" if opt["header"] == "title_year" else "")
    unit = {("en", True): f"{cur} in thousands", ("en", False): cur, ("es", True): f"{cur} en miles", ("es", False): cur}[(lang, opt["thousands"])]
    top = 0
    if not opt["transposed"]:
        ws.write(1, 0, title)
        ws.write(2, 0, unit)
        top = 4 + rng.randint(0, 2)
    else:
        ws.write(0, 0, f"{company} {unit}")
    first = (2 if opt["codes"] else 1) + (rng.randint(0, 1) if not opt["transposed"] else 0)
    lab = 1 if opt["codes"] else 0

    pos, x = {}, first
    for i, (p, s) in enumerate(cols):
        if s == scenarios[0]:
            y, k, m = p
            mon = MES[m - 1] if lang == "es" else dt.date(2000, m, 1).strftime("%b")
            r, c = at(top, x)
            h = opt["header"]
            if h == "quarter":
                ws.write(r, c, rng.choice([f"Q{m} {y}"]))
            elif h == "date":
                ws.write_datetime(r, c, dt.datetime(y, m, 28), fdate)
            elif h == "mon-yy":
                ws.write(r, c, f"{mon}-{y % 100:02d}")
            elif h == "Month YYYY":
                ws.write(r, c, f"{mon} {y}" if lang == "es" else dt.date(y, m, 1).strftime("%B %Y"))
            elif h == "iso":
                ws.write(r, c, f"{y}-{m:02d}")
            elif h == "title_year":
                ws.write(r, c, mon)
            else:
                ws.write(r, c, mon)
                if i == 0 or periods[i - 1][0] != y:
                    ws.write(r - 1, c, y)
        if opt["budget"]:
            ws.write(top + 1, x, "Actual" if s == "actual" else "Budget")
        pos[(p, s)] = x
        x += 1
        if opt["ytd"] and not opt["transposed"] and not opt["budget"] and p[1] == "M" and p[2] == 12:
            ws.write(top, x, f"Total {p[0]}")
            pos[("ytd", p[0])] = x
            x += 1

    truth, row_of, r = [], {}, top + (2 if opt["budget"] else 1)
    for label, a, children in rows:
        if label is None:
            r += 1
            continue
        ws.write(*at(r, lab), label, bold if a == "section" or children else None)
        if a == "section":
            r += 1
            continue
        if opt["codes"] and a != "ratio":
            ws.write(r, 0, 4000 + 10 * r)
        row_of[a] = r
        cost_like = a.startswith(("cogs", "opex", "total_cogs", "total_opex")) or a in {"dna", "interest_expense", "income_tax"}
        for (key, x) in pos.items():
            rc = at(r, x)
            if key[0] == "ytd":
                if a not in {"ratio", "headcount", "cash_balance"}:
                    ws.write(*rc, round(sum(val[a][c] for c in cols if c[0][0] == key[1]) * (cost if cost_like else 1), 2), fnum)
                continue
            if a == "ratio":
                ws.write(*rc, val["gross_profit"][key] / val["total_revenue"][key], fpct)
                continue
            v = val[a][key]
            shown = v * cost if cost_like else v
            if children:
                f = f"=SUM({xl_rowcol_to_cell(*at(row_of[children[0]], x))}:{xl_rowcol_to_cell(*at(row_of[children[-1]], x))})"
                ws.write_formula(*rc, f, fnum, shown)
            elif opt["text_numbers"] and a != "headcount":
                ws.write(*rc, f"({abs(shown):,.{digits}f})" if shown < 0 else f"{shown:,.{digits}f}")
            else:
                ws.write(*rc, shown, fnum)
            p, s = key
            truth.append({"ref": f"{sheet}!{xl_rowcol_to_cell(*rc)}", "account": a, "label": label,
                          "period": f"{p[0]}-{p[2]:02d}" if p[1] == "M" else f"{p[0]}-Q{p[2]}", "scenario": s,
                          "value": v if a == "headcount" else round(v * scale, 2)})
        r += 1
    wb.close()
    path.with_suffix(".truth.json").write_text(json.dumps({"options": opt, "facts": truth}, ensure_ascii=False))


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("-n", type=int, default=100, help="workbooks per split")
    ap.add_argument("--out", default=str(Path(__file__).parent / "data"))
    a = ap.parse_args()
    for split in ("dev", "test"):
        d = Path(a.out) / split
        shutil.rmtree(d, ignore_errors=True)
        d.mkdir(parents=True)
        for i in range(a.n):
            build(d / f"{i:03d}.xlsx", i, split)
    print(f"{a.n} workbooks per split in {a.out}")
