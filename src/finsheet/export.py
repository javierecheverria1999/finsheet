"""Write results as CSV, JSON and a standard workbook."""
from __future__ import annotations

import csv
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from .statement import metrics

FIELDS = ["account", "role", "period", "scenario", "value", "label", "ref", "raw", "confidence", "method", "checked"]
_BOLD, _HEAD = Font(bold=True), PatternFill("solid", fgColor="E8ECEF")
_REVIEW = PatternFill("solid", fgColor="FFF2CC")


def _safe(v):
    """Text from someone else's file must not become a live formula in ours."""
    return "'" + v if isinstance(v, str) and v.startswith(("=", "+", "-", "@")) else v


def write_all(result, chart, outdir, stem=None):
    out = Path(outdir)
    out.mkdir(parents=True, exist_ok=True)
    stem = stem or Path(result.path).stem
    facts = [{k: str(getattr(f, k)) if k in {"period", "raw"} else getattr(f, k) for k in FIELDS} for f in result.facts]
    with open(out / f"{stem}.csv", "w", newline="", encoding="utf-8") as fh:
        w = csv.DictWriter(fh, FIELDS)
        w.writeheader()
        w.writerows({**f, "label": _safe(f["label"])} for f in facts)
    data = {
        "source": Path(result.path).name, "currency": result.currency, "chart": chart.name, "facts": facts,
        "checks": [{**vars(c), "period": str(c.period)} for c in result.checks],
        "issues": [vars(i) for i in result.issues],
        "metrics": {str(p): m for p, m in metrics(result).items()},
    }
    (out / f"{stem}.json").write_text(json.dumps(data, indent=2, ensure_ascii=False), "utf-8")
    _workbook(result, chart).save(out / f"{stem}.standard.xlsx")
    return [out / f"{stem}{ext}" for ext in (".standard.xlsx", ".csv", ".json")]


def _sheet(wb, title, header, widths):
    ws = wb.create_sheet(title)
    ws.append(header)
    for c in ws[1]:
        c.font, c.fill = _BOLD, _HEAD
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "B2"
    return ws


def _workbook(result, chart):
    wb = Workbook()
    wb.remove(wb.active)
    sources = {}
    for f in result.facts:
        sources.setdefault((f.account, f.period, f.scenario), []).append(f)
    scenarios = sorted({s for _, _, s in result.statement}) or ["actual"]
    for sc in scenarios:
        periods = result.periods(sc)
        ws = _sheet(wb, f"Statement ({sc})", [f"Account ({result.currency or 'currency not stated'})", *map(str, periods)],
                    [34] + [14] * len(periods))
        for a in chart.accounts.values():
            if not any((a.id, p, sc) in result.statement for p in periods):
                continue
            ws.append([a.name] + [result.get(a.id, p, sc) for p in periods])
            for cell, p in zip(ws[ws.max_row][1:], periods):
                cell.number_format = "#,##0;(#,##0);-"
                if fs := sources.get((a.id, p, sc)):
                    cell.comment = Comment("\n".join(f"{f.ref}: {f.label} = {f.raw}" for f in fs)[:1500], "finsheet")
                    if min(f.confidence for f in fs) < 0.85 and not all(f.checked for f in fs):
                        cell.fill = _REVIEW
            if a.kind == "total":
                for cell in ws[ws.max_row]:
                    cell.font = _BOLD
    m = metrics(result)
    if m:
        names = list(dict.fromkeys(n for v in m.values() for n in v))
        ws = _sheet(wb, "Metrics", ["Metric", *map(str, m)], [28] + [14] * len(m))
        for n in names:
            ws.append([n] + [v.get(n) for v in m.values()])
            for cell in ws[ws.max_row][1:]:
                cell.number_format = "#,##0" if "burn" in n else "0.0" if "months" in n else "0.0%"
    ws = _sheet(wb, "Review", ["Severity", "What to check", "Where"], [12, 90, 24])
    order = {"error": 0, "warning": 1, "info": 2}
    for i in sorted(result.issues, key=lambda i: order[i.severity]):
        ws.append([i.severity, _safe(i.message), i.ref])
    ws = _sheet(wb, "Row mapping", ["Source label", "Section", "Where", "Account", "Role", "Confidence", "Method", "Note"],
                [36, 28, 20, 28, 12, 12, 10, 40])
    for _, r, k in result.rows:
        ws.append([_safe(r.label), _safe(r.section), r.ref, chart[k.account].name if k.account else "", k.role,
                   k.confidence, k.method, k.note])
    return wb
