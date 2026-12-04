"""Read Income Tax Department Challan Receipt (ITNS 281N) PDFs, pull out the challan
details, match each challan to its month, entity and nature from the working, and tag
every deductee row with the challan number it is paid under.
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
import re

from .core import nature_of_pan
from .io import month_key, month_name

MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}


def read_pdf_text(path):
    """Text of a PDF, using a Python PDF reader. Tries pdfplumber, then pypdf."""
    try:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            return "\n".join((p.extract_text() or "") for p in pdf.pages)
    except ImportError:
        pass
    from pypdf import PdfReader
    return "\n".join((pg.extract_text() or "") for pg in PdfReader(path).pages)


def _iso(s):
    """A date like 04-Dec-2026 or 04/12/2026 to dd-mm-yyyy."""
    m = re.search(r"(\d{1,2})[-/ ]+([A-Za-z]{3,})[-/ ]+(\d{4})", s)
    if m and m.group(2)[:3].lower() in MONTHS:
        return f"{int(m.group(1)):02d}-{MONTHS[m.group(2)[:3].lower()]:02d}-{m.group(3)}"
    m = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})", s)
    if m:
        return f"{int(m.group(1)):02d}-{int(m.group(2)):02d}-{m.group(3)}"
    return ""


def parse_challan_text(text):
    """Pull the challan fields out of the receipt text. Pure, so it is easy to test."""
    t = re.sub(r"[ \t]+", " ", text or "")

    def pick(p):
        m = re.search(p, t, re.I)
        return m.group(1).strip() if m else ""

    no = pick(r"Challan\s*No\.?\s*:?\s*(\d+)")
    bsr = pick(r"BSR\s*code\s*:?\s*(\d+)")
    date_raw = pick(r"Date\s*of\s*Deposit\s*:?\s*([0-9]{1,2}[-/ ][A-Za-z0-9]+[-/ ][0-9]{2,4})")
    total_raw = pick(r"Amount\s*\(in\s*Rs\.?\)\s*:?\s*(?:Rs\.?|INR|₹)?\s*([\d,]+)")
    tan = pick(r"TAN\s*:?\s*([A-Z]{4}\d{5}[A-Z])").upper()
    cin = pick(r"\bCIN\s*:?\s*([0-9A-Z]+)")
    head = pick(r"Major\s*Head[^\n]*?\((\d{4})\)")
    nature = "Corporate" if head == "0020" else "Other than Corporate" if head == "0021" else ""
    sections = {}
    for m in re.finditer(r"\b(1002|1008|1009|1023|1024|1026|1027)\b[^\d]{0,6}?([\d,]+)", t):
        sections.setdefault(m.group(1), int(m.group(2).replace(",", "")))
    total = int(total_raw.replace(",", "")) if total_raw else 0
    salary = sections.get("1002", 0)
    return {"tan": tan, "cin": cin, "no": no, "bsr": bsr, "date": _iso(date_raw),
            "total": total, "nonsalary": total - salary, "nature": nature,
            "sections": sections, "ok": bool(no and total)}


def read_challan_pdf(path):
    d = parse_challan_text(read_pdf_text(path))
    d["file"] = path
    return d


def slots_from_working(rows):
    """One slot per month, entity and nature for the non-salary TDS, with its total.
    This is the figure the challan's non-salary amount should equal."""
    slots = {}
    for r in rows:
        if r["code"] == "1002" or r["amt"] <= 0:
            continue
        mk, nat, ent = month_key(r["date"]), nature_of_pan(r["pan"]), r["entity"]
        k = (mk, ent, nat)
        s = slots.setdefault(k, {"mk": mk, "entity": ent, "nature": nat, "total": 0.0, "secs": {}})
        s["total"] += r["amt"]
        s["secs"][r["code"]] = s["secs"].get(r["code"], 0.0) + r["amt"]
    return sorted(slots.values(), key=lambda s: (s["mk"], s["entity"], s["nature"]))


def match_challans(challans, slots):
    """Tie each challan to the one slot whose TDS equals the challan's non-salary amount,
    among slots of the same nature. Returns [{challan, slot or None}]."""
    res = []
    for c in challans:
        cand = [s for s in slots if not c["nature"] or s["nature"] == c["nature"]]
        hit = [s for s in cand if abs(round(s["total"]) - c["nonsalary"]) <= 1]
        if len(hit) != 1:
            h2 = [s for s in cand if abs(round(s["total"]) - c["nonsalary"]) <= 5]
            if len(h2) == 1:
                hit = h2
        res.append({"challan": c, "slot": hit[0] if len(hit) == 1 else None})
    return res


def tag_deductees(rows, matches):
    """Stamp each deductee row with the challan number it is paid under. The challan is
    the one for the row's month, entity and nature. Salary (1002) is paid in the entity's
    Other than Corporate challan."""
    by_key = {}
    for m in matches:
        s = m["slot"]
        if s:
            by_key[(s["mk"], s["entity"], s["nature"])] = m["challan"]
    out = []
    for r in rows:
        if r["amt"] <= 0:
            continue
        mk, ent = month_key(r["date"]), r["entity"]
        nat = "Other than Corporate" if r["code"] == "1002" else nature_of_pan(r["pan"])
        c = by_key.get((mk, ent, nat))
        out.append({
            "month": month_name(mk), "entity": ent, "nature": nat,
            "supplier": r["sup"], "pan": r["pan"], "code": r["code"],
            "taxable": r["tv"], "tds": r["amt"], "voucher": r["vno"],
            "challan_no": c["no"] if c else "", "challan_date": c["date"] if c else "",
            "matched": bool(c),
        })
    return out
