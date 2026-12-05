#!/usr/bin/env python3
"""Read challan receipt PDFs and a month's TDS working, pull the challan details out of
the PDFs with a Python PDF reader, match each challan to its month, entity and nature,
and tag every deductee row with the challan number it is paid under. Writes an Excel and
a text report. Changes no input file.

Usage:
  python read_challans.py CHALLAN.pdf [CHALLAN.pdf ...] TDS_Working_*.xlsx [--out FILE] [--text FILE]

Prepared by Vipin Nair. (c) 2026 Vipin Nair. All rights reserved."""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font

from tdsintel.challan import (match_challans, read_challan_pdf, slots_from_working,
                              tag_deductees)
from tdsintel.io import load_working, month_name

# The deductor TAN to check each receipt against. Leave blank to skip the check,
# or pass --tan on the command line.
DEDUCTOR_TAN = ""
NUMFMT = "#,##0;(#,##0);-"
HEAD = Font(name="Calibri", bold=True)
BODY = Font(name="Calibri")


def _style(ws, ncols):
    for c in ws[1]:
        c.font = HEAD
        c.alignment = Alignment(vertical="center")
    ws.freeze_panes = "A2"
    for col in range(1, ncols + 1):
        width = max((len(str(ws.cell(r, col).value or "")) for r in range(1, ws.max_row + 1)), default=10)
        ws.column_dimensions[ws.cell(1, col).column_letter].width = min(max(width + 2, 10), 42)


def write_excel(path, challans, matches, tagged, notes):
    wb = Workbook()
    ch = wb.active
    ch.title = "Challans"
    ch.append(["Challan No", "Date", "BSR code", "Challan amount", "Nature",
               "Non-salary TDS", "Matched to", "TAN"])
    for m in matches:
        c, s = m["challan"], m["slot"]
        where = f"{month_name(s['mk'])}, {s['entity']}, {s['nature']}" if s else "not matched"
        ch.append([c["no"], c["date"], c["bsr"], c["total"], c["nature"],
                   c["nonsalary"], where, c["tan"]])
    for r in range(2, ch.max_row + 1):
        ch.cell(r, 4).number_format = NUMFMT
        ch.cell(r, 6).number_format = NUMFMT
    _style(ch, 8)

    td = wb.create_sheet("Deductee tagging")
    td.append(["Month", "Entity", "Nature", "Supplier", "PAN", "Code", "Taxable value",
               "TDS", "Voucher", "Challan No", "Challan date"])
    for t in tagged:
        td.append([t["month"], t["entity"], t["nature"], t["supplier"], t["pan"], t["code"],
                   t["taxable"], t["tds"], t["voucher"], t["challan_no"] or "not tagged",
                   t["challan_date"]])
    for r in range(2, td.max_row + 1):
        td.cell(r, 7).number_format = NUMFMT
        td.cell(r, 8).number_format = NUMFMT
    _style(td, 11)

    nt = wb.create_sheet("Points to check")
    nt.append(["Point"])
    for n in (notes or ["No points. Every challan matched and every deductee is tagged."]):
        nt.append([n])
    _style(nt, 1)
    wb.move_sheet(nt, -(len(wb.sheetnames) - 1))
    wb.save(path)


def write_text(path, challans, matches, tagged, notes):
    lines = ["# Challan details and deductee tagging", ""]
    lines.append(f"{len(matches)} challans read, {len(tagged)} deductee rows tagged.")
    lines.append("")
    lines.append("## Challans")
    for m in matches:
        c, s = m["challan"], m["slot"]
        where = f"{month_name(s['mk'])}, {s['entity']}, {s['nature']}" if s else "NOT MATCHED"
        lines.append(f"- {c['no']}  {c['date']}  BSR {c['bsr']}  Rs {c['total']:,}  "
                     f"[{c['nature']}]  ->  {where}")
    untagged = [t for t in tagged if not t["matched"]]
    lines.append("")
    lines.append(f"## Deductee tagging ({len(tagged) - len(untagged)} tagged, {len(untagged)} not tagged)")
    if untagged:
        lines.append("Not tagged:")
        for t in untagged:
            lines.append(f"- {t['month']} {t['entity']} {t['nature']} {t['supplier']} "
                         f"{t['code']} Rs {round(t['tds']):,}")
    lines.append("")
    lines.append("## Points to check")
    for n in (notes or ["None."]):
        lines.append(f"- {n}")
    open(path, "w", encoding="utf-8").write("\n".join(lines) + "\n")


def main():
    ap = argparse.ArgumentParser(description="Read challan PDFs and tag deductees")
    ap.add_argument("files", nargs="+", help="challan PDFs and the TDS working(s)")
    ap.add_argument("--out", default="challan_details.xlsx")
    ap.add_argument("--text", default="challan_details.md")
    ap.add_argument("--tan", default="", help="deductor TAN to check each receipt against")
    a = ap.parse_args()
    global DEDUCTOR_TAN
    DEDUCTOR_TAN = (a.tan or DEDUCTOR_TAN).strip().upper()

    pdfs = [f for f in a.files if f.lower().endswith(".pdf")]
    xlsx = [f for f in a.files if f.lower().endswith((".xlsx", ".xlsm"))]
    if not pdfs:
        ap.error("give at least one challan PDF")
    if not xlsx:
        ap.error("give at least one TDS working .xlsx so challans can be matched")

    rows = []
    for f in xlsx:
        try:
            rows.extend(load_working(f))
        except Exception as e:
            print(f"skipping {os.path.basename(f)}: {e}")
    if not rows:
        ap.error("no TDS working rows read")

    challans = [read_challan_pdf(f) for f in pdfs]
    slots = slots_from_working(rows)
    matches = match_challans(challans, slots)
    tagged = tag_deductees(rows, matches)

    notes = []
    for c in challans:
        if not c["ok"]:
            notes.append(f"Challan in {os.path.basename(c['file'])} could not be read fully "
                         f"(no={c['no'] or '?'}, amount={c['total'] or '?'}).")
        if DEDUCTOR_TAN and c["tan"] and c["tan"] != DEDUCTOR_TAN:
            notes.append(f"Challan {c['no']} shows TAN {c['tan']}, not the deductor TAN {DEDUCTOR_TAN}.")
        s = sum(c["sections"].values())
        if c["total"] and s and s != c["total"]:
            notes.append(f"Challan {c['no']} section amounts add to {s:,}, not the total {c['total']:,}.")
    for m in matches:
        if not m["slot"]:
            c = m["challan"]
            notes.append(f"Challan {c['no']} (Rs {c['total']:,}, {c['nature'] or 'nature unknown'}) "
                         f"did not match any month, entity and nature in the working.")
    n_untagged = sum(1 for t in tagged if not t["matched"])
    if n_untagged:
        notes.append(f"{n_untagged} deductee rows could not be tagged to a challan; "
                     f"a challan for that month, entity and nature may be missing.")

    write_excel(a.out, challans, matches, tagged, notes)
    write_text(a.text, challans, matches, tagged, notes)
    print(f"Read {len(challans)} challans, tagged {len(tagged) - n_untagged}/{len(tagged)} deductee rows.")
    print(f"Wrote {a.out} and {a.text}.")
    return 1 if n_untagged or any(not m["slot"] for m in matches) else 0


if __name__ == "__main__":
    raise SystemExit(main())
