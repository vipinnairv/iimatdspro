#!/usr/bin/env python3
"""Self-test: build small workbooks with known mistakes and check that the engine
finds each one and raises no false alarms. Run: python tests/selftest.py
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
import datetime as dt
import os
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))

from openpyxl import Workbook

from tdsintel import checks
from tdsintel.findings import Findings
from tdsintel.io import detect_kind, load_gl, load_master, load_return, load_working


def make_working(path, month=11, extra_rows=None):
    wb = Workbook(); ws = wb.active; ws.title = "TDS Detailed Working"
    ws.append(["Entity", "Paid Account", "Project Name", "Posting Date", "TDS Section (Old)",
               "Section Code", "TDS Section (New)", "Credit (INR)", "Voucher No", "VIH",
               "Supplier Invoice No", "Supplier", "PAN", "Type of PAN Holder", "Nature",
               "Invoice Amount", "Taxable Value", "TDS Rate", "TDS Amt", "Validate", "Remarks"])

    def row(old, code, cr, vno, sinv, sup, pan, inv, tv, rate):
        ws.append(["FCRA", "FCRA", "General", dt.date(2026, month, 5), old, code,
                   f"{code}-x", cr, vno, "", sinv, sup, pan, "", "", inv, tv, rate, cr, True, ""])

    row("194 J", "1027", 10000, "PV-1", "INV-001", "Acme Consulting Ltd", "AAACA1111C", 100000, 100000, 0.1)
    row("194 J", "1027", 1800, "PV-2", "INV-002", "Beta Services Pvt Ltd", "AABCB2222C", 20000, 20000, 0.1)   # mismatch
    row("194 C", "1023", 500, "PV-3", "INV-003", "Gamma Traders", "BADPAN", 50000, 50000, 0.01)               # bad PAN
    row("194 C", "1023", 2000, "PV-4", "INV-004", "Delta Corp Ltd", "AAACA3333C", 100000, 100000, 0.02)       # wrong code
    row("194 J", "1027", 10000, "PV-5", "INV-001", "Acme Consulting Ltd", "AAACA1111C", 100000, 100000, 0.1)  # dup invoice
    row("194 C", "1024", -1700, "JV-769", "", "Interglobe Aviation Ltd", "AAACI4444C", 17000, -17000, 0.1)    # reversal
    row("192 B", "1002", 50000, "SAL-1", "", "Salary Staff - FC", "Salary", 50000, 50000, "")                 # salary
    for r in (extra_rows or []):
        row(*r)
    wb.save(path)


def make_master(path):
    wb = Workbook(); s = wb.active; s.title = "Suppliers"; s.append(["Supplier", "PAN"])
    for r in [["Acme Consulting Ltd", "AAACA1111C"], ["Ethos Limited", "AABFE1472F"],
              ["Ethos Limited", "AABEF1472F"], ["Blank Co", ""], ["Bad Format Co", "XYZ"],
              ["Name One", "AAAPA9999A"], ["Name Two", "AAAPA9999A"]]:
        s.append(r)
    p = wb.create_sheet("Projects"); p.append(["Project", "Entity", "Paid from own bank (Non FC)"])
    p.append(["General", "FCRA", ""])
    wb.save(path)


def make_gl(path):
    wb = Workbook(); ws = wb.active
    ws.append(["Posting Date", "Account", "Debit (INR)", "Credit (INR)", "Voucher No", "Party",
               "Cost Center", "Supplier Invoice No", "Remarks"])
    ws.append(["Opening", "", "", "", "", "", "", "", ""])
    D = dt.date(2026, 11, 5)
    J = "TDS Professional & Technical Services - FC"
    C = "TDS Payment to Contractor (Other then Advertisement) - FC"
    S = "TDS on Salary - FC"
    ws.append([D, J, 0, 10000, "PV-1", "", "General - FC", "", "TDS on 100000X10 percent"])
    ws.append([D, J, 0, 10000, "PV-5", "", "General - FC", "", "TDS on 100000X10 percent"])  # GL 20000 vs working 21800
    ws.append([D, C, 0, 500, "PV-3", "", "General - FC", "", "on 50000X1 percent"])
    ws.append([D, C, 0, 2000, "PV-4", "", "General - FC", "", "on 100000X2 percent"])
    ws.append([D, C, 1700, 0, "JV-769", "", "General - FC", "", "reversal"])
    ws.append([D, C, 99999, 0, "PAY-1", "", "General - FC", "", "TDS payment made for the month of October 2026"])
    ws.append([D, S, 0, 50000, "SAL-1", "", "General - FC", "", "salary"])
    wb.save(path)


def make_return(path):
    wb = Workbook()
    dm = wb.active; dm.title = "DedMaster"
    dm.append(["Sl", "", "Name", "Id"] + [""] * 11 + ["PAN"]); dm.append([""] * 16)
    for sl, name, i, pan in [(1, "Acme Consulting Ltd", 101, "AAACA1111C"),
                             (2, "Beta Services Pvt Ltd", 102, "AABCB2222C"),
                             (3, "BadPan Co", 103, "ZZZZ")]:
        dm.append([sl, "", name, i] + [""] * 11 + [pan])
    de = wb.create_sheet("Deduction")
    de.append(["Sl", "DedId", "Name", "", "Label", "", "Paid", "PaidDate", "", "Rate", "Tax"] + [""] * 6 + ["ChallanSer"])
    de.append([""] * 18)
    D = dt.date(2026, 11, 7)
    for sl, did, name, tv, rate, tax, ser in [(1, 101, "Acme Consulting Ltd", 100000, 0.1, 10000, "1"),
                                              (2, 102, "Beta Services Pvt Ltd", 20000, 0.1, 1800, "1"),
                                              (3, 999, "Ghost Co", 5000, 0.1, 500, ""),
                                              (4, 101, "Acme Consulting Ltd", 50000, 0.1, 5000, "2")]:
        de.append([sl, did, name, "", "1027", "", tv, D, "", rate, tax] + [""] * 6 + [ser])
    ch = wb.create_sheet("Challan")
    ch.append(["Ser", "", "", "No", "Date", "BSR", "", "Total"]); ch.append([""] * 8); ch.append([""] * 8)
    ch.append(["1", "", "", "21834", D, "0180002", "", 20000])
    ch.append(["2", "", "", "21835", D, "0180002", "", 3000])
    wb.save(path)


def run():
    d = tempfile.mkdtemp(prefix="tds_selftest_")
    wp = os.path.join(d, "TDS_Working_November_2026.xlsx")
    op = os.path.join(d, "TDS_Working_October_2026.xlsx")
    mp = os.path.join(d, "TDS_Master.xlsx")
    gp = os.path.join(d, "FCRA_GL.xlsx")
    rp = os.path.join(d, "26Q_Q3.xlsx")
    make_working(wp, 11)
    make_working(op, 10, extra_rows=[("194 J", "1026", 2000, "PV-OCT", "INV-001", "Acme Consulting Ltd", "AAACA1111C", 100000, 100000, 0.02)])
    make_master(mp); make_gl(gp); make_return(rp)

    kinds = {os.path.basename(p): detect_kind(p) for p in (wp, mp, gp, rp)}
    assert kinds[os.path.basename(wp)] == "working", kinds
    assert kinds[os.path.basename(mp)] == "master", kinds
    assert kinds[os.path.basename(gp)] == "gl", kinds
    assert kinds[os.path.basename(rp)] == "return", kinds

    F = Findings()
    checks.check_master(load_master(mp), "master", F)
    rows = load_working(wp); checks.check_working(rows, "nov", F); checks.check_anomaly(rows, "nov", F)
    gl = load_gl(gp); checks.check_working_vs_gl(rows, gl, "nov vs gl", F)
    checks.check_return(load_return(rp), "ret", F)
    checks.check_crossperiod([("nov", rows), ("oct", load_working(op))], F)

    def has(check, level=None, sub=None):
        return any(f.check == check and (level is None or f.level == level)
                   and (sub is None or sub in f.message or sub in f.where) for f in F.items)

    expected = {
        "gl FCRA": gl["entity"] == "FCRA",
        "working TDS mismatch": has("TDS does not match", "High", "PV-2"),
        "working bad PAN": has("PAN", "High", "Gamma"),
        "working wrong code": has("Section code", "Medium", "Delta"),
        "working dup invoice": has("Duplicate invoice number"),
        "working reversal": has("Reversal", "Medium"),
        "master two PANs": has("Supplier with two PANs", "High", "Ethos"),
        "master blank": has("PAN missing", "Low"),
        "master bad format": has("PAN format", "Medium"),
        "master one PAN many names": has("One PAN, many names", "Medium"),
        "return tax mismatch": has("Tax does not match", "High"),
        "return no challan": has("No challan link", "High"),
        "return deductee missing": has("Deductee not in master", "Medium"),
        "return deductee PAN": has("Deductee PAN", "Medium"),
        "return challan short": has("Challan short", "High"),
        "gl 194J mismatch": has("GL does not tie", "High", "194 J"),
        "gl no false tie-break": not any(f.check == "GL does not tie" and ("192" in f.where or "194 C" in f.where) for f in F.items),
        "cross invoice two months": has("Invoice in two months"),
        "cross section changed": has("Section changed"),
    }
    ok = True
    for name, passed in expected.items():
        print(("PASS " if passed else "FAIL ") + name)
        ok = ok and passed
    print("\n", len(F), "findings", F.counts())
    return ok


if __name__ == "__main__":
    raise SystemExit(0 if run() else 1)
