"""Reading the files the engine scrutinises: the app's TDS working, the supplier
master, the Saral return and the ERPNext GL dump. Uses openpyxl only.
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
import datetime as _dt
import os
import re

from openpyxl import load_workbook

from .core import base_name, key_of

MONTHS = ["January", "February", "March", "April", "May", "June", "July",
          "August", "September", "October", "November", "December"]


def _book(path):
    return load_workbook(path, data_only=True, read_only=True)


def sheet_names(path):
    wb = _book(path)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def rows_of(path, sheet):
    wb = _book(path)
    try:
        if sheet not in wb.sheetnames:
            return []
        return [list(r) for r in wb[sheet].iter_rows(values_only=True)]
    finally:
        wb.close()


def to_date(v):
    """Return a datetime.date from a cell that may hold a date, an Excel serial or text."""
    if v is None or v == "":
        return None
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    if isinstance(v, (int, float)):
        try:
            return (_dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(v))).date()
        except (ValueError, OverflowError):
            return None
    s = str(v).strip()
    for fmt in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%b-%Y", "%d %b %Y"):
        try:
            return _dt.datetime.strptime(s[:11].strip(), fmt).date()
        except ValueError:
            continue
    return None


def month_key(d):
    return d.year * 100 + d.month if d else 0


def month_name(mk):
    return f"{MONTHS[(mk % 100) - 1]} {mk // 100}" if mk else ""


def fmt_date(d):
    return d.strftime("%d-%m-%Y") if d else ""


# ---------------------------------------------------------------- what is this file
def detect_kind(path):
    names = set(sheet_names(path))
    if {"DedMaster", "Deduction", "Challan"} <= names:
        return "return"
    if "TDS Detailed Working" in names:
        return "working"
    if "Suppliers" in names:
        return "master"
    # a GL dump: look for the ERPNext header
    for sh in names:
        for r in rows_of(path, sh)[:15]:
            cells = [str(c or "") for c in r]
            if "Posting Date" in cells and "Account" in cells:
                return "gl"
    return "unknown"


# ---------------------------------------------------------------- loaders
def load_working(path):
    a = rows_of(path, "TDS Detailed Working")
    if not a:
        raise ValueError("no 'TDS Detailed Working' sheet")
    hi = next((i for i, r in enumerate(a) if r and "Supplier" in [str(c or "").strip() for c in r]
               and "PAN" in [str(c or "").strip() for c in r]), None)
    if hi is None:
        raise ValueError("no header row with Supplier and PAN")
    head = [str(c or "").strip() for c in a[hi]]
    idx = {h: i for i, h in enumerate(head)}

    def g(row, name):
        i = idx.get(name)
        return row[i] if i is not None and i < len(row) else None

    rows = []
    for r in a[hi + 1:]:
        if not r:
            continue
        ent = str(g(r, "Entity") or "").strip()
        if ent not in ("FCRA", "Non FC"):
            continue
        new = str(g(r, "TDS Section (New)") or "").strip()
        code = _code_cell(g(r, "Section Code"))
        if not code:
            mm = re.match(r"\s*(\d{3,4})", new)
            code = mm.group(1) if mm else ""
        rows.append({
            "entity": ent,
            "paid": str(g(r, "Paid Account") or "").strip(),
            "project": str(g(r, "Project Name") or "").strip(),
            "date": to_date(g(r, "Posting Date")),
            "old": str(g(r, "TDS Section (Old)") or "").replace("  ", " ").strip(),
            "code": code,
            "new": new,
            "amt": _num(g(r, "Credit (INR)")),
            "vno": str(g(r, "Voucher No") or "").strip(),
            "vih": str(g(r, "VIH") or "").strip(),
            "sinv": str(g(r, "Supplier Invoice No") or "").strip(),
            "sup": base_name(g(r, "Supplier")),
            "pan": str(g(r, "PAN") or "").strip().upper(),
            "invoice": _num(g(r, "Invoice Amount")),
            "tv": _num(g(r, "Taxable Value")),
            "rate": _num(g(r, "TDS Rate")),
        })
    return rows


def _code_cell(v):
    s = str(v if v is not None else "").strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s


def _num(v):
    if v is None or v == "":
        return 0.0
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return 0.0


def load_master(path):
    sup = []
    for r in rows_of(path, "Suppliers")[1:]:
        if r and r[0]:
            pan = str(r[1]).strip().upper() if len(r) > 1 and r[1] else ""
            sup.append((str(r[0]).strip(), pan))
    proj = []
    for r in rows_of(path, "Projects")[1:]:
        if r and r[0]:
            own = len(r) > 2 and str(r[2] or "").strip().lower() == "yes"
            proj.append((str(r[0]).strip(), str(r[1] or "FCRA").strip() if len(r) > 1 else "FCRA", own))
    return {"suppliers": sup, "projects": proj}


def load_return(path):
    dm = rows_of(path, "DedMaster")
    ded = []
    for r in dm[2:]:
        if r and r[0] is not None and len(r) > 2 and r[2]:
            ded.append({
                "sl": _num(r[0]), "name": str(r[2]).strip(),
                "id": _num(r[3]) if len(r) > 3 and r[3] else _num(r[0]),
                "pan": str(r[15]).strip().upper() if len(r) > 15 and r[15] else "",
            })
    de = rows_of(path, "Deduction")
    deductions = []
    for r in de[2:]:
        if not r or r[0] is None:
            continue
        deductions.append({
            "sl": _num(r[0]),
            "ded_id": _num(r[1]) if len(r) > 1 else 0,
            "name": str(r[2]).strip() if len(r) > 2 and r[2] else "",
            "label": str(r[4]).strip() if len(r) > 4 and r[4] else "",
            "tv": _num(r[6]) if len(r) > 6 else 0,
            "paid_date": to_date(r[7]) if len(r) > 7 else None,
            "rate": _num(r[9]) if len(r) > 9 else 0,
            "tax": _num(r[10]) if len(r) > 10 else 0,
            "challan_ser": str(r[17]).strip() if len(r) > 17 and r[17] else "",
        })
    ch = rows_of(path, "Challan")
    challans = []
    for r in ch[3:]:
        if not r or r[0] is None:
            continue
        challans.append({
            "ser": str(r[0]).strip() if r[0] is not None else "",
            "no": str(r[3]).strip() if len(r) > 3 and r[3] else "",
            "date": to_date(r[4]) if len(r) > 4 else None,
            "bsr": str(r[5]).strip() if len(r) > 5 and r[5] else "",
            "total": _num(r[7]) if len(r) > 7 else 0,
        })
    return {"ded": ded, "deductions": deductions, "challans": challans}


def load_gl(path):
    # find the sheet and header row with Posting Date and Account
    for sh in sheet_names(path):
        a = rows_of(path, sh)
        hi = next((i for i, r in enumerate(a[:20])
                   if r and "Posting Date" in [str(c or "") for c in r]
                   and "Account" in [str(c or "") for c in r]), None)
        if hi is None:
            continue
        head = [str(c or "").strip() for c in a[hi]]
        idx = {}
        for i, h in enumerate(head):
            idx.setdefault(h, i)

        def g(row, name):
            i = idx.get(name)
            return row[i] if i is not None and i < len(row) else None

        recs = []
        for r in a[hi + 1:]:
            if not r or not g(r, "Account"):
                continue
            if str(g(r, "Posting Date") or "").strip() == "Opening":
                continue
            recs.append({
                "date": to_date(g(r, "Posting Date")),
                "account": str(g(r, "Account") or "").strip(),
                "dr": _num(g(r, "Debit (INR)")),
                "cr": _num(g(r, "Credit (INR)")),
                "voucher": str(g(r, "Voucher No") or "").strip(),
                "party": str(g(r, "Party") or "").strip(),
                "cost_center": str(g(r, "Cost Center") or "").strip(),
                "sinv": str(g(r, "Supplier Invoice No") or "").strip(),
                "remarks": str(g(r, "Remarks") or "").strip(),
            })
        nfc = sum(1 for r in recs if r["account"].rstrip().endswith("NFC"))
        entity = "Non FC" if nfc > len(recs) / 2 else "FCRA"
        return {"records": recs, "entity": entity}
    raise ValueError("not an ERPNext GL dump (no Posting Date and Account header)")


def label_of(path):
    return os.path.basename(path)
