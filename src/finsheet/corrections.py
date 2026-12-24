"""Write corrected copies of workbooks. The originals are never changed."""
from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill

from .tools import ToolError


def write_copies(ws, ids, out):
    """Apply the fixes of these findings to copies in `out`. Returns the files written."""
    chosen = [ws.finding(i) for i in ids]
    if unknown := [i for i, f in zip(ids, chosen) if f is None]:
        raise ToolError(f"No finding {', '.join(unknown)}")
    if none := [f.id for f in chosen if not f.fixes]:
        raise ToolError(f"{', '.join(none)} needs a decision or a process change; there is no cell to correct")
    out = Path(out)
    if out.resolve() == Path(ws.path).resolve():
        raise ToolError("Choose an output folder other than the original one")
    books = {}
    for f in chosen:
        for series, period, sheet, r, c, new in f.fixes:
            book = ws.folder.series[series][period]
            if book.path not in books:
                books[book.path] = openpyxl.load_workbook(book.path, keep_vba=book.path.suffix.lower() == ".xlsm")
            cell = books[book.path][sheet].cell(r, c)
            old = book.sheets[sheet].formulas.get((r, c), book.sheets[sheet].values.get((r, c)))
            if isinstance(new, tuple):
                _, s2, n2, r2, c2 = new
                new = ws.folder.at(s2, period).sheets[n2].values[r2, c2]
            cell.value = new
            cell.fill = PatternFill("solid", fgColor="FFF2CC")
            cell.comment = Comment(f"{f.title}. Was: {old}", "finsheet")
    out.mkdir(parents=True, exist_ok=True)
    files = []
    for path, wb in books.items():
        wb.save(out / path.name)
        files.append(out / path.name)
    return files
