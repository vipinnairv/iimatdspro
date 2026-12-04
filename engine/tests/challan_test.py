#!/usr/bin/env python3
"""Self-test for the challan reader and deductee tagging. Uses receipt text fixtures and
synthetic working rows, so it needs no real PDF. Run: python tests/challan_test.py
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))

from tdsintel.challan import (match_challans, parse_challan_text, slots_from_working,
                              tag_deductees)

CORP = """INCOME TAX DEPARTMENT
Challan Receipt
TAN : AHMC02851C
Name : CIIE INITIATIVES
Major Head : Corporation Tax (0020)
Minor Head : TDS/TCS Payable by Taxpayer (200)
Amount (in Rs.) : Rs 20,80,541
CIN : 26120400265686KKBK
Date of Deposit : 04-Dec-2026
BSR code : 0180002
Challan No : 13070
Tender Date : 04/12/2026
TDS/TCS Section-Wise Payment Details
1 Any work 393(1) 1024 Rs 8,283 Rs 0 Rs 0 Rs 8,283
2 Rent 393(1) 1009 Rs 13,012 Rs 0 Rs 0 Rs 13,012
3 Professional 393(1) 1027 Rs 18,58,399 Rs 0 Rs 0 Rs 18,58,399
4 Technical 393(1) 1026 Rs 2,00,847 Rs 0 Rs 0 Rs 2,00,847
"""

OTHER = """INCOME TAX DEPARTMENT
Challan Receipt
TAN : AHMC02851C
Major Head : Income Tax (Other than Companies) (0021)
Amount (in Rs.) : Rs 2,91,565
Date of Deposit : 04-Dec-2026
BSR code : 0180002
Challan No : 12315
1 Salary 392 1002 Rs 1,88,750 Rs 0 Rs 0 Rs 1,88,750
2 Work 393(1) 1023 Rs 3,926 Rs 0 Rs 0 Rs 3,926
3 Work 393(1) 1024 Rs 10,129 Rs 0 Rs 0 Rs 10,129
4 Rent 393(1) 1009 Rs 6,550 Rs 0 Rs 0 Rs 6,550
5 Professional 393(1) 1027 Rs 82,210 Rs 0 Rs 0 Rs 82,210
"""


def row(entity, code, pan, amt, tv=0):
    return {"entity": entity, "code": code, "pan": pan, "amt": amt, "tv": tv or amt,
            "date": dt.date(2026, 11, 5), "sup": "X", "vno": "V" + str(amt)}


def run():
    ok = True

    def check(name, cond):
        nonlocal ok
        print(("PASS " if cond else "FAIL ") + name)
        ok = ok and cond

    c = parse_challan_text(CORP)
    check("corp no", c["no"] == "13070")
    check("corp bsr", c["bsr"] == "0180002")
    check("corp date dd-mm-yyyy", c["date"] == "04-12-2026")
    check("corp total", c["total"] == 2080541)
    check("corp nature", c["nature"] == "Corporate")
    check("corp no salary", c["nonsalary"] == 2080541)
    check("corp sections sum to total", sum(c["sections"].values()) == c["total"])
    check("corp tan", c["tan"] == "AHMC02851C")

    o = parse_challan_text(OTHER)
    check("other nature from inner-paren head", o["nature"] == "Other than Corporate")
    check("other salary parsed", o["sections"].get("1002") == 188750)
    check("other non-salary", o["nonsalary"] == 291565 - 188750)

    # synthetic working: one corporate line, one salary line, one other-than-corporate line
    rows = [row("FCRA", "1027", "AAACA1111C", 1000),   # corporate
            row("FCRA", "1002", "", 500),              # salary, out of the slot
            row("FCRA", "1023", "AAAPA2222A", 300)]    # other than corporate
    slots = slots_from_working(rows)
    check("two slots (salary excluded)", len(slots) == 2)
    corp_slot = next(s for s in slots if s["nature"] == "Corporate")
    oth_slot = next(s for s in slots if s["nature"] == "Other than Corporate")
    check("corporate slot total", round(corp_slot["total"]) == 1000)
    check("other slot total excludes salary", round(oth_slot["total"]) == 300)

    cA = {"no": "111", "nature": "Corporate", "total": 1000, "nonsalary": 1000,
          "sections": {"1027": 1000}, "date": "04-12-2026", "bsr": "0180002", "tan": "AHMC02851C", "ok": True}
    cB = {"no": "222", "nature": "Other than Corporate", "total": 800, "nonsalary": 300,
          "sections": {"1002": 500, "1023": 300}, "date": "04-12-2026", "bsr": "0180002", "tan": "AHMC02851C", "ok": True}
    matches = match_challans([cA, cB], slots)
    check("both challans matched", all(m["slot"] for m in matches))
    check("corporate challan to corporate slot",
          next(m for m in matches if m["challan"]["no"] == "111")["slot"]["nature"] == "Corporate")

    tagged = tag_deductees(rows, matches)
    check("every row tagged", all(t["matched"] for t in tagged))
    by_v = {t["voucher"]: t for t in tagged}
    check("corporate row -> 111", by_v["V1000"]["challan_no"] == "111")
    check("salary row -> other-than-corporate challan 222", by_v["V500"]["challan_no"] == "222")
    check("other row -> 222", by_v["V300"]["challan_no"] == "222")

    return ok


if __name__ == "__main__":
    raise SystemExit(0 if run() else 1)
