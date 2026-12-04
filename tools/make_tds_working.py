"""
TDS Working builder for CIIE Initiatives
Reads the monthly FCRA and Non FCRA GL dumps (ERPNext Query Report export)
and builds the TDS Working workbook.

Usage:
    python make_tds_working.py FCRA_GL.xlsx NonFCRA_GL.xlsx
    (the two files can be in any order, the script finds which is FCRA)

Optional:
    --master TDS_Master.xlsx     supplier PAN and project list (default: TDS_Master.xlsx next to this script)
    --out    output file name    (default: TDS_Working_<Month>_<Year>.xlsx)

First time only, to create the master from an existing working:
    python make_tds_working.py --seed-from TDS_Working_November_2026.xlsx
"""

import argparse
import os
import re
import sys
from collections import defaultdict

from decimal import Decimal, ROUND_HALF_UP

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_MASTER = os.path.join(HERE, "TDS_Master.xlsx")

# ---------------------------------------------------------------- section setup
# Old section, rate -> (payment code, new section text)
CODES = {
    "192 B": {None: ("1002", "392")},
    "194 C": {"IND": ("1023", "393(1)-6(i) D(a)"), "OTH": ("1024", "393(1)-6(i) D(b)")},
    "194 I": {0.02: ("1008", "393(1)-2(ii) D(a)"), 0.1: ("1009", "393(1)-2(ii) D(b)")},
    "194 J": {0.02: ("1026", "393(1)-6(iii) D(a)"), 0.1: ("1027", "393(1)-6(iii) D(b)")},
}
OLD_TAG = {"192 B": "[192]", "194 C": "[194C]", "194 I": None, "194 J": None}


def section_from_account(acc):
    a = acc.lower()
    if "salary" in a:
        return "192 B"
    if "contractor" in a:
        return "194 C"
    if "rent" in a:
        return "194 I"
    if "professional" in a or "technical" in a:
        return "194 J"
    return None


def new_section(old, rate, pan_type):
    """Return (code, label) used in challan and return."""
    if old == "192 B":
        code, sec = CODES[old][None]
        return code, f"{code}-{sec} [192]"
    if old == "194 C":
        key = "IND" if pan_type in ("P", "H") else "OTH"
        if pan_type in (None, "", "?"):
            key = "IND" if rate == 0.01 else "OTH"
        code, sec = CODES[old][key]
        return code, f"{code}-{sec} [194C]"
    if old == "194 I":
        if rate not in CODES[old]:
            return "", ""
        code, sec = CODES[old][rate]
        return code, f"{code}-{sec} [194I({'a' if rate == 0.02 else 'b'})]"
    if old == "194 J":
        if rate not in CODES[old]:
            return "", ""
        code, sec = CODES[old][rate]
        return code, f"{code}-{sec} [194J({'a' if rate == 0.02 else 'b'})]"
    return "", ""


DEFAULT_RATE = {"194 C": None, "194 I": 0.1, "194 J": 0.1}

# --------------------------------------------------------------- helpers
SUFFIX = re.compile(r"\s*-\s*N?FC\s*$", re.I)


def base_name(s):
    return SUFFIX.sub("", str(s or "")).strip()


def key_of(s):
    return re.sub(r"[^A-Z0-9]", "", base_name(s).upper())


def norm(s):
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


PAN_RE = re.compile(r"^[A-Z]{5}\d{4}[A-Z]$")
TV_RE = re.compile(
    r"on\s*(?:rs\.?\s*)?([\d,]+(?:\.\d+)?)\s*(?:/-)?\s*(?:x|\*|at)\s*(\d+(?:\.\d+)?)\s*(?:%|percent)",
    re.I,
)


def rnd(x):
    """Round to nearest rupee, half rupee goes up (same as Excel ROUND)."""
    return int(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def parse_tv(remark):
    """All (taxable value, rate) pairs written in the ERP narration."""
    out = []
    for m in TV_RE.finditer(str(remark or "")):
        tv = float(m.group(1).replace(",", ""))
        rate = float(m.group(2)) / 100
        out.append((tv, rate))
    return out


# --------------------------------------------------------------- master file
def seed_master(working_path, master_path):
    wb = load_workbook(working_path, data_only=True)
    ws = wb["TDS Detailed Working"]
    head = [c.value for c in ws[1]]
    ci = {h: i for i, h in enumerate(head)}
    sup, projects = {}, {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0] or row[0] == "Total":
            continue
        name, pan = row[ci["Supplier"]], row[ci["PAN"]]
        if row[ci["TDS Section (Old)"]] != "192 B" and name and pan:
            sup.setdefault(key_of(name), (base_name(name), pan))
        p = str(row[ci["Project Name"]] or "").strip()
        ent = "FCRA" if row[ci["Entity"]] == "FCRA" else "Non FC"
        paid = str(row[ci["Paid Account"]] or "").strip()
        if p:
            own = "Yes" if ent == "Non FC" and paid == p else ""
            projects.setdefault((p, ent), own)
    out = Workbook()
    a = out.active
    a.title = "Suppliers"
    a.append(["Supplier", "PAN"])
    for _, (n, p) in sorted(sup.items()):
        a.append([n, p])
    b = out.create_sheet("Projects")
    b.append(["Project", "Entity", "Paid from own bank (Non FC)"])
    for (p, e), own in sorted(projects.items()):
        b.append([p, e, own])
    c = out.create_sheet("Notes")
    for line in [
        "How to use this master",
        "Suppliers: one line per supplier, name without the FC or NFC suffix, and its PAN.",
        "New suppliers found in a month are added here with a blank PAN. Fill the PAN and run again.",
        "Projects: list of project names. Cost centres in the GL are matched to these by their starting text.",
        "Paid from own bank: put Yes for Non FC projects whose TDS is paid from the project's own bank account.",
        "Seeded from " + os.path.basename(working_path),
    ]:
        c.append([line])
    for s in out.worksheets:
        style_sheet(s, header_rows=(1,))
    out.save(master_path)
    print(f"Master created: {master_path}  ({len(sup)} suppliers, {len(projects)} projects)")


def load_master(path):
    if not os.path.exists(path):
        sys.exit(f"Master file not found: {path}. Run once with --seed-from <old working>.")
    wb = load_workbook(path)
    sup = {}
    for n, p in wb["Suppliers"].iter_rows(min_row=2, max_col=2, values_only=True):
        if n:
            sup[key_of(n)] = (str(p).strip().upper() if p else "")
    proj = []
    own = set()
    for p, e, o in wb["Projects"].iter_rows(min_row=2, max_col=3, values_only=True):
        if p:
            proj.append((str(p).strip(), e))
            if str(o or "").strip().lower() == "yes":
                own.add(str(p).strip())
    return wb, sup, proj, own


def add_new_suppliers(master_wb, master_path, names):
    ws = master_wb["Suppliers"]
    for n in sorted(names):
        ws.append([n, None])
    style_sheet(ws, header_rows=(1,))
    master_wb.save(master_path)


def project_of(cost_center, projects):
    cc = norm(SUFFIX.sub("", str(cost_center or "")))
    best = None
    for p, _ in projects:
        k = norm(p)
        if k and cc.startswith(k) and (best is None or len(k) > len(norm(best))):
            best = p
    if best:
        return best, False
    first = re.split(r"[:]", SUFFIX.sub("", str(cost_center or "")))[0].strip()
    return first or "Unmapped", True


# --------------------------------------------------------------- GL reading
def read_gl(path):
    df = pd.read_excel(path, header=0)
    df = df[df["Posting Date"].astype(str) != "Opening"].copy()
    df["Posting Date"] = pd.to_datetime(df["Posting Date"])
    for c in ("Debit (INR)", "Credit (INR)"):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    return df


def is_tds_acc(a):
    a = str(a)
    return "TDS" in a and "Receivable" not in a


def build_rows(df, entity, sup_master, projects, own_bank, new_sups):
    rows, payments = [], []
    tds = df[df["Account"].map(is_tds_acc)]
    for idx, r in tds.iterrows():
        old = section_from_account(r["Account"])
        v = df[df["Voucher No"] == r["Voucher No"]]
        remark = str(r["Remarks"] if pd.notna(r["Remarks"]) else "")
        flags = []
        if r["Debit (INR)"] > 0:
            if re.search(r"tds\s+payment", remark, re.I):
                payments.append([entity, r["Posting Date"], r["Account"], r["Voucher No"], r["Debit (INR)"], remark.strip()])
                continue
            amount = -r["Debit (INR)"]
            flags.append("Reversal entry. Enter supplier and link to the original voucher")
        else:
            amount = r["Credit (INR)"]
        if amount == 0:
            continue

        party_rows = v[v["Party"].notna()]
        sup_rows = party_rows[party_rows["Party Type"].astype(str) == "Supplier"]
        party = (sup_rows if len(sup_rows) else party_rows)["Party"]
        supplier = str(party.iloc[0]) if len(party) else ""

        cc = r["Cost Center"] if pd.notna(r["Cost Center"]) else (v["Cost Center"].dropna().iloc[0] if v["Cost Center"].notna().any() else "")
        proj, unmapped = project_of(cc, [p for p in projects if p[1] == entity] or projects)
        if unmapped:
            flags.append(f"Project not in master, taken from cost centre '{cc}'")
        if entity == "FCRA":
            paid = "FCRA"
        else:
            paid = proj if proj in own_bank else "General"

        dr = v[(v["Debit (INR)"] > 0) & ~v["Account"].map(is_tds_acc)]
        invoice = dr["Debit (INR)"].sum()
        vih = v["Vendor Invoice"].dropna().astype(str)
        sinv = v["Supplier Invoice No"].dropna().astype(str) if "Supplier Invoice No" in v else pd.Series(dtype=str)
        n_tds = (v["Account"].map(is_tds_acc) & (v["Credit (INR)"] > 0)).sum()

        if old == "192 B":
            supplier = supplier or f"Salary Staff - {'FC' if entity == 'FCRA' else 'NFC'}"
            rows.append(dict(entity=entity, paid=paid, proj=proj, date=r["Posting Date"], old=old,
                             code="1002", new=new_section(old, None, None)[1], amt=amount,
                             vno=r["Voucher No"], vih="", sinv="", sup=supplier, pan="Salary",
                             invoice=amount, tv=amount, rate=None, flags=flags, account=r["Account"]))
            continue

        pan = sup_master.get(key_of(supplier), None)
        if supplier and pan is None:
            new_sups.add(base_name(supplier))
            pan = ""
        pan = pan or ""
        if not pan and amount > 0:
            flags.append("PAN missing in master")
        elif pan and not PAN_RE.match(pan):
            flags.append("PAN format looks wrong")
        pan_type = pan[3] if pan and len(pan) >= 4 else ""

        # taxable value and rate from narration, matched to this TDS amount
        tv = rate = None
        for t, rt in parse_tv(remark):
            if rnd(t * rt) == abs(amount):
                tv, rate = t, rt
                break
        if tv is None:
            if old == "194 C":
                rate = 0.01 if pan_type in ("P", "H") else 0.02
            else:
                rate = DEFAULT_RATE[old]
            tv = round(abs(amount) / rate)
            if amount > 0:
                flags.append("Taxable value not found in narration, worked back from TDS")
        if amount < 0:
            tv = -tv

        # sanity checks
        if old == "194 C" and pan_type:
            exp = 0.01 if pan_type in ("P", "H") else 0.02
            if rate != exp:
                flags.append(f"194C rate {rate:.0%} does not suit PAN type {pan_type}")
        if old in ("194 I", "194 J") and rate not in (0.02, 0.1):
            flags.append(f"Unusual rate {rate:.0%}")
        if n_tds > 1:
            flags.append("Voucher has more than one TDS line. Invoice Amount is the full voucher, split it if needed for the return")
        code, new = new_section(old, rate, pan_type)
        if not code:
            flags.append("Section code could not be fixed")

        rows.append(dict(entity=entity, paid=paid, proj=proj, date=r["Posting Date"], old=old, code=code,
                         new=new, amt=amount, vno=r["Voucher No"], vih=vih.iloc[0] if len(vih) else "",
                         sinv=sinv.iloc[0] if len(sinv) else "", sup=supplier, pan=pan, invoice=invoice,
                         tv=tv, rate=rate, flags=flags, account=r["Account"]))
    return rows, payments


def duplicate_checks(rows):
    by_inv = defaultdict(list)
    by_amt = defaultdict(list)
    for i, r in enumerate(rows):
        if r["old"] == "192 B" or r["amt"] < 0:
            continue
        k = key_of(r["sup"])
        si = re.sub(r"[^A-Z0-9]", "", str(r["sinv"]).upper())
        if si:
            by_inv[(k, si)].append(i)
        if r["invoice"] >= 10000:
            by_amt[(k, round(r["invoice"]))].append(i)
    for (k, si), ix in by_inv.items():
        vs = {rows[i]["vno"] for i in ix}
        if len(vs) > 1:
            for i in ix:
                rows[i]["flags"].append("Same supplier invoice number in another voucher: " + ", ".join(sorted(vs - {rows[i]['vno']})))
    for (k, a), ix in by_amt.items():
        vs = {rows[i]["vno"] for i in ix}
        if len(vs) > 1:
            for i in ix:
                rows[i]["flags"].append("Same supplier and same invoice amount in: " + ", ".join(sorted(vs - {rows[i]['vno']})))


# --------------------------------------------------------------- formatting
FONT = Font(name="Calibri", size=11)
BOLD = Font(name="Calibri", size=11, bold=True)
THIN = Side(style="thin")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NUM = "#,##0;(#,##0);-"


def style_sheet(ws, header_rows=(1,), widths=None):
    for row in ws.iter_rows():
        for c in row:
            c.font = BOLD if c.row in header_rows else FONT
    if widths:
        for col, w in widths.items():
            ws.column_dimensions[col].width = w
    else:
        for col in ws.columns:
            m = max((len(str(c.value)) for c in col if c.value is not None), default=8)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(10, m + 2), 60)


def box(ws, r1, r2, c1, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).border = BOX


# --------------------------------------------------------------- workbook
def write_workbook(rows, payments, gl_totals, month, out):
    wb = Workbook()

    # ---------- Detailed Working
    ws = wb.active
    ws.title = "TDS Detailed Working"
    head = ["Entity", "Paid Account", "Project Name", "Posting Date", "TDS Section (Old)", "Section Code",
            "TDS Section (New)", "Credit (INR)", "Voucher No", "VIH", "Supplier Invoice No", "Supplier", "PAN",
            "Type of PAN Holder", "Nature", "Invoice Amount", "Taxable Value", "TDS Rate", "TDS Amt", "Validate",
            "Remarks"]
    ws.append(head)
    order = {"FCRA": 0, "Non FC": 1}
    rows.sort(key=lambda x: (order[x["entity"]], x["old"] == "192 B", x["date"], x["vno"]))
    for i, r in enumerate(rows, start=2):
        sal = r["old"] == "192 B"
        ws.append([
            r["entity"], r["paid"], r["proj"], r["date"].to_pydatetime(), r["old"], r["code"], r["new"], r["amt"],
            r["vno"], r["vih"], r["sinv"], r["sup"], r["pan"],
            None if sal else f"=MID(M{i},4,1)",
            "Salaried" if sal else f'=IF(N{i}="C","Corporate","Other than Corporate")',
            r["invoice"], r["tv"], r["rate"],
            f"=Q{i}" if sal else f"=ROUND(Q{i}*R{i},0)",
            f"=H{i}=S{i}",
            "; ".join(r["flags"]),
        ])
        ws.cell(i, 4).number_format = "DD-MM-YYYY"
        for c in (8, 16, 17, 19):
            ws.cell(i, c).number_format = NUM
        ws.cell(i, 18).number_format = "0%"
    last = len(rows) + 1
    tot = last + 1
    ws.cell(tot, 1, "Total")
    ws.cell(tot, 8, f"=SUBTOTAL(9,H2:H{last})").number_format = NUM
    ws.cell(tot, 19, f"=SUBTOTAL(9,S2:S{last})").number_format = NUM
    ws.cell(tot, 20, f'=COUNTIF(T2:T{last},FALSE)&" mismatch"')
    style_sheet(ws, header_rows=(1, tot))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:U{last}"
    for col, w in {"A": 8, "B": 16, "C": 24, "D": 12, "E": 10, "F": 8, "G": 34, "H": 12, "I": 22, "J": 10,
                   "K": 22, "L": 40, "M": 12, "N": 8, "O": 20, "P": 13, "Q": 13, "R": 8, "S": 11, "T": 9,
                   "U": 70}.items():
        ws.column_dimensions[col].width = w
    D = "'TDS Detailed Working'!"
    rng = lambda c: f"{D}${c}$2:${c}${last}"

    # ---------- Challan Summary (code wise)
    cs = wb.create_sheet("Challan Summary")
    cs.append([f"TDS payable for {month}, code wise"])
    cs.append([])
    cs.append(["Code", "Section", "Old Section", "Nature of Payment", "FCRA", "Non FC", "Total"])
    nature = {"1002": ("392", "192", "Salary (non government employees)"),
              "1023": ("393(1) 6(i) D(a)", "194C", "Contractor, Individual or HUF"),
              "1024": ("393(1) 6(i) D(b)", "194C", "Contractor, others"),
              "1008": ("393(1) 2(ii) D(a)", "194I(a)", "Rent, plant and machinery"),
              "1009": ("393(1) 2(ii) D(b)", "194I(b)", "Rent, land building furniture"),
              "1026": ("393(1) 6(iii) D(a)", "194J(a)", "Fees for technical services"),
              "1027": ("393(1) 6(iii) D(b)", "194J(b)", "Professional fees")}
    used = sorted({r["code"] for r in rows if r["code"]}, key=lambda c: list(nature).index(c) if c in nature else 99)
    start = 4
    for j, code in enumerate(used):
        rr = start + j
        sec, old, nat = nature.get(code, ("", "", ""))
        cs.append([code, sec, old, nat,
                   f'=SUMIFS({rng("H")},{rng("F")},A{rr},{rng("A")},"FCRA")',
                   f'=SUMIFS({rng("H")},{rng("F")},A{rr},{rng("A")},"Non FC")',
                   f"=E{rr}+F{rr}"])
    end = start + len(used) - 1
    cs.append(["Total", None, None, None, f"=SUM(E{start}:E{end})", f"=SUM(F{start}:F{end})", f"=SUM(G{start}:G{end})"])
    for rr in range(start, end + 2):
        for c in (5, 6, 7):
            cs.cell(rr, c).number_format = NUM
    style_sheet(cs, header_rows=(1, 3, end + 1))
    box(cs, 3, end + 1, 1, 7)
    for col, w in {"A": 8, "B": 20, "C": 12, "D": 34, "E": 14, "F": 14, "G": 14}.items():
        cs.column_dimensions[col].width = w

    # ---------- Summary (entity, nature, section) like the old Summary sheet
    sm = wb.create_sheet("Summary")
    sm.append(["Entity", "Nature", "TDS Section (Old)", "TDS Section (New)", "Total"])
    combos = []
    seen = set()
    for r in rows:
        nat = "Salaried" if r["old"] == "192 B" else ("Corporate" if (r["pan"] or "    ")[3:4] == "C" else "Other than Corporate")
        k = (r["entity"], nat, r["old"], r["new"])
        if k not in seen:
            seen.add(k)
            combos.append(k)
    combos.sort(key=lambda k: (order[k[0]], ["Other than Corporate", "Corporate", "Salaried"].index(k[1]), k[2], k[3]))
    for j, (e, n, o, nw) in enumerate(combos, start=2):
        sm.append([e, n, o, nw,
                   f'=SUMIFS({rng("H")},{rng("A")},A{j},{rng("O")},B{j},{rng("E")},C{j},{rng("G")},D{j})'])
        sm.cell(j, 5).number_format = NUM
    e = len(combos) + 1
    sm.append(["Grand Total", None, None, None, f"=SUM(E2:E{e})"])
    sm.cell(e + 1, 5).number_format = NUM
    style_sheet(sm, header_rows=(1, e + 1))
    box(sm, 1, e + 1, 1, 5)
    for col, w in {"A": 10, "B": 22, "C": 16, "D": 40, "E": 14}.items():
        sm.column_dimensions[col].width = w

    # ---------- Project Summary + internal transfer
    ps = wb.create_sheet("Project Summary")
    secs = ["192 B", "194 C", "194 I", "194 J"]
    ps.append(["Entity", "Paid Account", "Project Name"] + secs + ["Total"])
    keys = sorted({(r["entity"], r["paid"], r["proj"]) for r in rows}, key=lambda k: (order[k[0]], k[1] != "General" and k[1] != "FCRA", k[1], k[2]))
    for j, (e_, p_, pr) in enumerate(keys, start=2):
        line = [e_, p_, pr]
        for s_i, s in enumerate(secs):
            line.append(f'=SUMIFS({rng("H")},{rng("A")},$A{j},{rng("B")},$B{j},{rng("C")},$C{j},{rng("E")},{get_column_letter(4 + s_i)}$1)')
        line.append(f"=SUM(D{j}:G{j})")
        ps.append(line)
        for c in range(4, 9):
            ps.cell(j, c).number_format = NUM
    pe = len(keys) + 1
    ps.append(["Total", None, None] + [f"=SUM({get_column_letter(c)}2:{get_column_letter(c)}{pe})" for c in range(4, 9)])
    for c in range(4, 9):
        ps.cell(pe + 1, c).number_format = NUM
    t0 = pe + 4
    ps.cell(t0, 1, "Internal transfer to General bank (Non FC projects paid from own bank)")
    ps.cell(t0 + 1, 1, "From")
    ps.cell(t0 + 1, 2, "To")
    ps.cell(t0 + 1, 3, "Amount")
    ps.cell(t0 + 1, 4, "JV No (fill after passing)")
    own = sorted({r["paid"] for r in rows if r["entity"] == "Non FC" and r["paid"] != "General"})
    for j, p_ in enumerate(own):
        rr = t0 + 2 + j
        ps.cell(rr, 1, p_)
        ps.cell(rr, 2, "General")
        ps.cell(rr, 3, f'=SUMIFS({rng("H")},{rng("A")},"Non FC",{rng("B")},A{rr})').number_format = NUM
    te = t0 + 1 + len(own)
    ps.cell(te + 1, 1, "Total")
    ps.cell(te + 1, 3, f"=SUM(C{t0 + 2}:C{te})" if own else 0).number_format = NUM
    style_sheet(ps, header_rows=(1, pe + 1, t0, t0 + 1, te + 1))
    box(ps, 1, pe + 1, 1, 8)
    box(ps, t0 + 1, te + 1, 1, 4)
    for col, w in {"A": 10, "B": 18, "C": 28, "D": 12, "E": 12, "F": 12, "G": 12, "H": 13}.items():
        ps.column_dimensions[col].width = w

    # ---------- GL Reconciliation
    gr = wb.create_sheet("GL Reconciliation")
    gr.append(["Entity", "TDS Ledger", "Old Section", "GL Credit", "Reversals (Dr other than payment)",
               "Net as per GL", "As per Working", "Difference"])
    j = 2
    for (ent, acc), (cr, rev) in sorted(gl_totals.items(), key=lambda x: (order[x[0][0]], x[0][1])):
        old = section_from_account(acc)
        gr.append([ent, acc, old, cr, rev, f"=D{j}-E{j}",
                   f'=SUMIFS({rng("H")},{rng("A")},A{j},{rng("E")},C{j})', f"=F{j}-G{j}"])
        for c in range(4, 9):
            gr.cell(j, c).number_format = NUM
        j += 1
    gr.append(["Total", None, None] + [f"=SUM({get_column_letter(c)}2:{get_column_letter(c)}{j - 1})" for c in range(4, 9)])
    for c in range(4, 9):
        gr.cell(j, c).number_format = NUM
    gr.cell(j + 1, 1, "GL Credit and Reversals are taken from the GL dumps as values. Working column is a formula on the Detailed Working.")
    p0 = j + 3
    gr.cell(p0, 1, "TDS of earlier month paid during this month (shown for information, not part of this month's working)")
    gr.cell(p0 + 1, 1, "Entity")
    for c, h in enumerate(["Date", "TDS Ledger", "Voucher No", "Amount", "Narration"], start=2):
        gr.cell(p0 + 1, c, h)
    for k, pmt in enumerate(payments):
        rr = p0 + 2 + k
        for c, val in enumerate(pmt, start=1):
            gr.cell(rr, c, val.to_pydatetime() if hasattr(val, "to_pydatetime") else val)
        gr.cell(rr, 2).number_format = "DD-MM-YYYY"
        gr.cell(rr, 5).number_format = NUM
    pe2 = p0 + 1 + len(payments)
    gr.cell(pe2 + 1, 1, "Total")
    gr.cell(pe2 + 1, 5, f"=SUM(E{p0 + 2}:E{pe2})").number_format = NUM
    style_sheet(gr, header_rows=(1, j, p0, p0 + 1, pe2 + 1))
    box(gr, 1, j, 1, 8)
    for col, w in {"A": 10, "B": 52, "C": 12, "D": 14, "E": 14, "F": 14, "G": 14, "H": 12}.items():
        gr.column_dimensions[col].width = w

    # ---------- Exceptions
    ex = wb.create_sheet("Exceptions")
    ex.append(["Row in Working", "Entity", "Voucher No", "Supplier", "TDS", "Point to check"])
    n = 0
    for i, r in enumerate(rows, start=2):
        for f in r["flags"]:
            ex.append([i, r["entity"], r["vno"], r["sup"], r["amt"], f])
            ex.cell(ex.max_row, 5).number_format = NUM
            n += 1
    if n == 0:
        ex.append(["No exceptions"])
    style_sheet(ex, header_rows=(1,))
    for col, w in {"A": 10, "B": 8, "C": 22, "D": 42, "E": 12, "F": 90}.items():
        ex.column_dimensions[col].width = w

    for s in wb.worksheets:
        s.sheet_view.showGridLines = True
    wb.save(out)
    return n


def main():
    ap = argparse.ArgumentParser(description="Build the monthly TDS Working from FCRA and Non FCRA GL dumps")
    ap.add_argument("fcra", nargs="?")
    ap.add_argument("nonfcra", nargs="?")
    ap.add_argument("--month", help='e.g. "November 2026" (default: taken from the GL dates)')
    ap.add_argument("--master", default=DEFAULT_MASTER)
    ap.add_argument("--out")
    ap.add_argument("--seed-from", help="old TDS working, used once to create the master file")
    a = ap.parse_args()

    if a.seed_from:
        seed_master(a.seed_from, a.master)
        if not a.fcra:
            return
    if not (a.fcra and a.nonfcra):
        ap.error("give the FCRA and Non FCRA GL dump files")

    master_wb, sup, proj, own = load_master(a.master)
    new_sups = set()
    rows, payments, gl_totals = [], [], {}
    dumps = []
    for path in (a.fcra, a.nonfcra):
        df = read_gl(path)
        nfc = df["Account"].astype(str).str.strip().str.endswith("NFC").mean()
        dumps.append(("Non FC" if nfc > 0.5 else "FCRA", path, df))
    if dumps[0][0] == dumps[1][0]:
        sys.exit("Both files look like the same entity. Give one FCRA dump and one Non FCRA dump.")
    for ent, path, df in sorted(dumps, key=lambda d: d[0] != "FCRA"):
        print(f"{ent}: {os.path.basename(path)}")
        rr, pp = build_rows(df, ent, sup, proj, own, new_sups)
        rows += rr
        payments += pp
        tds = df[df["Account"].map(is_tds_acc)]
        for acc, g in tds.groupby("Account"):
            pay = g["Remarks"].astype(str).str.contains(r"tds\s+payment", case=False, regex=True)
            gl_totals[(ent, acc)] = (g["Credit (INR)"].sum(), g.loc[~pay, "Debit (INR)"].sum())
        if not a.month:
            d = df["Posting Date"].max()
            a.month = d.strftime("%B %Y")

    grouped = {}
    for e_, d_, acc_, vno_, amt_, rem_ in payments:
        k = (e_, d_, acc_, vno_, rem_)
        grouped[k] = grouped.get(k, 0) + amt_
    payments = [[k[0], k[1], k[2], k[3], v, k[4]] for k, v in grouped.items()]

    duplicate_checks(rows)
    out = a.out or f"TDS_Working_{a.month.replace(' ', '_')}.xlsx"
    n = write_workbook(rows, payments, gl_totals, a.month, out)
    if new_sups:
        add_new_suppliers(master_wb, a.master, new_sups)
    print(f"Working created: {out}")
    print(f"Lines: {len(rows)}   Exceptions: {n}")
    if new_sups:
        print(f"{len(new_sups)} new supplier(s) added to the master without PAN: " + ", ".join(sorted(new_sups)))
        print("Fill their PAN in the master and run again.")


if __name__ == "__main__":
    main()
