"""Writing the findings out: an Excel workbook and a text report. Excel follows
the house style (Calibri, bold headings, no colours, number format and dates).
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from .findings import LEVELS

NUMFMT = "#,##0;(#,##0);-"
AREAS = ["Working", "Return", "Master", "Cross-period", "Anomaly"]


def _style(ws, widths, header_row=1):
    for c in ws[header_row]:
        c.font = Font(name="Calibri", bold=True)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=header_row + 1):
        for c in row:
            c.font = Font(name="Calibri")


def write_excel(findings, path):
    wb = Workbook()
    counts = findings.counts()
    items = findings.sorted()

    s = wb.active
    s.title = "Summary"
    s.append(["TDS Desk scrutiny report"])
    s["A1"].font = Font(name="Calibri", bold=True, size=14)
    s.append([])
    s.append(["Findings by severity"])
    s["A3"].font = Font(name="Calibri", bold=True)
    for lvl in LEVELS:
        s.append([lvl, counts.get(lvl, 0)])
    s.append([])
    r = s.max_row + 1
    s.cell(row=r, column=1, value="Findings by area").font = Font(name="Calibri", bold=True)
    per_area = {}
    for f in items:
        per_area[f.area] = per_area.get(f.area, 0) + 1
    for area in AREAS:
        if per_area.get(area):
            s.append([area, per_area[area]])
    s.append([])
    r = s.max_row + 1
    s.cell(row=r, column=1, value="Most serious first").font = Font(name="Calibri", bold=True)
    s.append(["Severity", "Area", "Check", "Where", "Point to look at", "Source"])
    hr = s.max_row
    for f in items:
        if f.level in ("High", "Medium"):
            s.append([f.level, f.area, f.check, f.where, f.message, f.source])
    for c in s[hr]:
        c.font = Font(name="Calibri", bold=True)
    for col, w in zip("ABCDEF", [12, 14, 26, 34, 80, 26]):
        s.column_dimensions[col].width = w
    for row in s.iter_rows(min_row=hr + 1):
        for c in row:
            if c.font is None or not c.font.bold:
                c.font = Font(name="Calibri")

    for area in AREAS:
        rows = [f for f in items if f.area == area]
        if not rows:
            continue
        ws = wb.create_sheet(area)
        ws.append(["Severity", "Check", "Where", "Point to look at", "Source"])
        for f in rows:
            ws.append([f.level, f.check, f.where, f.message, f.source])
        _style(ws, [12, 26, 34, 90, 26])

    wb.save(path)
    return path


def write_text(findings, path, ai_note=""):
    counts = findings.counts()
    items = findings.sorted()
    lines = ["# TDS Desk scrutiny report", ""]
    lines.append("Findings by severity: " + ", ".join(f"{lvl} {counts.get(lvl, 0)}" for lvl in LEVELS))
    lines.append("")
    if ai_note:
        lines += ["## Engine summary", "", ai_note, ""]
    for area in AREAS:
        rows = [f for f in items if f.area == area]
        if not rows:
            continue
        lines.append(f"## {area} ({len(rows)})")
        lines.append("")
        for f in rows:
            where = f" [{f.where}]" if f.where else ""
            src = f" ({f.source})" if f.source else ""
            lines.append(f"- {f.level}: {f.check}{where}: {f.message}{src}")
        lines.append("")
    if len(items) == 0:
        lines.append("No findings. Nothing stood out.")
    text = "\n".join(lines) + "\n"
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(text)
    return path
