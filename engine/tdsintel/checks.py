"""The checks. Each takes loaded data and adds findings. Deterministic, no
external calls, so confidential data stays on the machine.
Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
import math
from collections import defaultdict

from .core import (CODE_ORDER, PAN_RE, SEC, base_name, expected_code,
                   expected_rate, is_tds_account, key_of, nature_of_pan,
                   parse_tv, rnd, section_from_account, pan_type)
from .io import fmt_date, month_key, month_name


# ------------------------------------------------------------------ master
def check_master(master, source, F):
    sup = master["suppliers"]
    by_key = defaultdict(list)
    by_pan = defaultdict(set)
    for name, pan in sup:
        k = key_of(name)
        by_key[k].append((name, pan))
        if pan:
            by_pan[pan].add(k)
            if not PAN_RE.match(pan):
                F.add("Master", "Medium", "PAN format", name,
                      f"PAN '{pan}' is not five letters, four digits, one letter", source)
        else:
            F.add("Master", "Low", "PAN missing", name,
                  "No PAN in the master for this supplier", source)
    for k, rows in by_key.items():
        pans = {p for _, p in rows if p}
        if len(pans) > 1:
            F.add("Master", "High", "Supplier with two PANs", rows[0][0],
                  "Seen with more than one PAN: " + ", ".join(sorted(pans)), source)
        elif len(rows) > 1:
            F.add("Master", "Low", "Duplicate supplier", rows[0][0],
                  f"{len(rows)} rows for the same supplier name", source)
    for pan, keys in by_pan.items():
        if len(keys) > 1:
            names = sorted({n for n, p in sup if p == pan})
            F.add("Master", "Medium", "One PAN, many names", pan,
                  "This PAN is on more than one supplier: " + "; ".join(names), source)


# ------------------------------------------------------------------ working
def check_working(rows, source, F):
    by_inv = defaultdict(set)
    by_amt = defaultdict(set)
    for i, r in enumerate(rows):
        where = f"{r['vno']} {r['sup']}".strip() or f"line {i + 1}"
        code, old, pan = r["code"], r["old"], r["pan"]
        amt, tv, rate = r["amt"], r["tv"], r["rate"]
        salary = code == "1002" or (old or "").startswith("192")

        if amt < 0:
            F.add("Working", "Medium", "Reversal", where,
                  f"Negative TDS {rnd(amt)}. Net it into the original line before the return", source)

        if salary:
            continue

        if not PAN_RE.match(pan):
            F.add("Working", "High" if amt > 0 else "Medium", "PAN", where,
                  f"PAN missing or not valid ('{pan}')", source)

        if tv == 0 and amt > 0:
            F.add("Working", "Medium", "No taxable value", where,
                  "No taxable value on the line, so TDS cannot be checked", source)
        elif tv and rate:
            recomputed = rnd(abs(tv) * rate)
            if abs(recomputed - abs(amt)) >= 0.5:
                F.add("Working", "High", "TDS does not match", where,
                      f"Taxable {rnd(tv)} x {round(rate * 100, 3)}% is {recomputed}, "
                      f"but the TDS on the line is {rnd(amt)}", source)

        want = expected_code(old, rate, pan)
        if code and want and code != want:
            F.add("Working", "Medium", "Section code", where,
                  f"Section code {code} but {old} at {round(rate * 100, 3)}% with PAN type "
                  f"{pan_type(pan) or '?'} looks like {want} ({SEC.get(want, ['', '', ''])[2]})", source)
        if not code:
            F.add("Working", "Medium", "No section code", where,
                  "No new section code on the line", source)

        er = expected_rate(old, pan)
        if er is not None and rate and abs(rate - er) >= 1e-9:
            F.add("Working", "Medium", "Rate vs PAN", where,
                  f"{old} with PAN type {pan_type(pan) or '?'} should be {round(er * 100)}%, "
                  f"the line has {round(rate * 100, 3)}%", source)

        if amt > 0:
            k = key_of(r["sup"])
            si = "".join(ch for ch in r["sinv"].upper() if ch.isalnum())
            if si:
                by_inv[(k, si)].add(r["vno"])
            if r["invoice"] >= 10000:
                by_amt[(k, round(r["invoice"]))].add(r["vno"])

    for (k, si), vs in by_inv.items():
        if len(vs) > 1:
            F.add("Working", "Medium", "Duplicate invoice number", si,
                  "Same supplier invoice number in vouchers " + ", ".join(sorted(vs)), source)
    for (k, amt), vs in by_amt.items():
        if len(vs) > 1:
            F.add("Working", "Low", "Same supplier and amount", f"{amt:,}",
                  "Same supplier and invoice amount in vouchers " + ", ".join(sorted(vs)), source)


def check_working_vs_gl(rows, gl, source, F):
    """Independent recompute: re-derive each TDS ledger's net from the GL dump and
    compare with the working. A difference means the two do not agree."""
    entity = gl["entity"]
    net = defaultdict(float)
    for rec in gl["records"]:
        if not is_tds_account(rec["account"]):
            continue
        old = section_from_account(rec["account"])
        if rec["dr"] > 0:
            if "tds payment" in rec["remarks"].lower():
                continue  # previous month's payment, not this month's deduction
            net[old] -= rec["dr"]  # a reversal
        else:
            net[old] += rec["cr"]
    work = defaultdict(float)
    for r in rows:
        if r["entity"] != entity:
            continue
        work[_old_group(r["old"])] += r["amt"]
    seen = set(net) | set(work)
    for old in seen:
        g = round(net.get(old, 0.0))
        w = round(work.get(old, 0.0))
        if abs(g - w) >= 1:
            F.add("Working", "High", "GL does not tie", f"{entity} {old or '?'}",
                  f"GL net for this ledger is {g:,} but the working has {w:,} "
                  f"(difference {g - w:,})", source)


def _old_group(old):
    o = str(old or "").replace(" ", "")
    if o.startswith("192"):
        return "192 B"
    if "194C" in o:
        return "194 C"
    if "194I" in o:
        return "194 I"
    if "194J" in o:
        return "194 J"
    return old


# ------------------------------------------------------------------ return
def check_return(ret, source, F):
    ded_ids = {round(d["id"]) for d in ret["ded"]}
    for d in ret["ded"]:
        if d["pan"] and not PAN_RE.match(d["pan"]):
            F.add("Return", "Medium", "Deductee PAN", d["name"],
                  f"PAN '{d['pan']}' in the deductee master is not valid", source)
    ch_by_ser = {c["ser"]: c for c in ret["challans"]}
    tax_by_ser = defaultdict(float)
    for x in ret["deductions"]:
        where = f"row {rnd(x['sl'])} {x['name']}".strip()
        if x["tv"] and x["rate"]:
            want = rnd(x["tv"] * x["rate"])
            if abs(want - round(x["tax"])) >= 0.5:
                F.add("Return", "High", "Tax does not match", where,
                      f"Amount paid {rnd(x['tv'])} x {round(x['rate'] * 100, 3)}% is {want}, "
                      f"the return shows {rnd(x['tax'])}", source)
        if x["ded_id"] and round(x["ded_id"]) not in ded_ids:
            F.add("Return", "Medium", "Deductee not in master", where,
                  f"Deductee id {rnd(x['ded_id'])} is not in DedMaster", source)
        ser = x["challan_ser"]
        if not ser:
            F.add("Return", "High", "No challan link", where,
                  "This deduction is not linked to any challan", source)
        elif ser not in ch_by_ser:
            F.add("Return", "High", "Challan link missing", where,
                  f"Linked to challan serial {ser}, which is not in the Challan sheet", source)
        else:
            tax_by_ser[ser] += x["tax"]
    for ser, tax in tax_by_ser.items():
        c = ch_by_ser.get(ser)
        if c and c["total"] and round(c["total"]) < round(tax) - 0:
            if round(c["total"]) < round(tax):
                F.add("Return", "High", "Challan short", f"challan {c['no'] or ser}",
                      f"Challan amount {rnd(c['total'])} is less than the TDS {rnd(tax)} linked to it", source)
    paid = sum(x["tv"] for x in ret["deductions"])
    tax = sum(x["tax"] for x in ret["deductions"])
    F.add("Return", "Info", "Control totals", source,
          f"{len(ret['deductions'])} deductee records, amount paid {rnd(paid):,}, "
          f"tax {rnd(tax):,}, {len(ret['challans'])} challans, "
          f"challan total {rnd(sum(c['total'] for c in ret['challans'])):,}", source)


# ------------------------------------------------------------------ cross period
def check_crossperiod(workings, F):
    """workings: list of (source, rows). Looks across months."""
    all_rows = []
    for source, rows in workings:
        mk = _working_month(rows)
        for r in rows:
            all_rows.append((mk, source, r))
    by_inv = defaultdict(set)
    vendor_amounts = defaultdict(list)
    vendor_codes = defaultdict(set)
    for mk, source, r in all_rows:
        if r["code"] == "1002" or r["amt"] <= 0:
            continue
        k = key_of(r["sup"])
        si = "".join(ch for ch in r["sinv"].upper() if ch.isalnum())
        if si:
            by_inv[(k, si)].add(mk)
        if r["tv"]:
            vendor_amounts[k].append((mk, r["tv"], r["sup"]))
        if r["code"]:
            vendor_codes[k].add(r["code"])
    for (k, si), mks in by_inv.items():
        if len(mks) > 1:
            F.add("Cross-period", "Medium", "Invoice in two months", si,
                  "Same supplier invoice number appears in " + ", ".join(month_name(m) for m in sorted(mks)),
                  "")
    for k, pts in vendor_amounts.items():
        if len(pts) < 4:
            continue
        vals = sorted(v for _, v, _ in pts)
        med = _median(vals)
        mad = _median([abs(v - med) for v in vals]) or 1.0
        name = pts[0][2]
        for mk, v, _ in pts:
            if v > med + 6 * mad and v > med * 3:
                F.add("Cross-period", "Low", "Unusual amount for vendor", name,
                      f"{month_name(mk)} taxable {rnd(v):,} is far above this vendor's usual {rnd(med):,}", "")
    for k, codes in vendor_codes.items():
        if len(codes) > 1:
            name = next((r["sup"] for _, _, r in all_rows if key_of(r["sup"]) == k), k)
            F.add("Cross-period", "Low", "Section changed", name,
                  "This vendor has more than one section code across the quarter: " + ", ".join(sorted(codes)), "")


# ------------------------------------------------------------------ anomaly
def check_anomaly(rows, source, F):
    tvs = [abs(r["tv"]) for r in rows if r["code"] != "1002" and r["tv"]]
    for r in rows:
        if r["code"] == "1002" or not r["tv"]:
            continue
        if r["tv"] > 0 and r["tv"] % 100000 == 0:
            F.add("Anomaly", "Info", "Round taxable value", f"{r['vno']} {r['sup']}".strip(),
                  f"Taxable value {rnd(r['tv']):,} is an exact multiple of 1,00,000, worth a glance", source)
    if len(tvs) >= 50:
        dev = _benford_deviation(tvs)
        if dev > 0.12:
            F.add("Anomaly", "Info", "Benford check", source,
                  f"First digits of the taxable values deviate from the usual pattern "
                  f"(score {dev:.2f}); not a problem by itself, but worth a scan", source)


# ------------------------------------------------------------------ small stats
def _median(xs):
    xs = sorted(xs)
    n = len(xs)
    if not n:
        return 0.0
    return xs[n // 2] if n % 2 else (xs[n // 2 - 1] + xs[n // 2]) / 2


def _benford_deviation(values):
    exp = {d: math.log10(1 + 1 / d) for d in range(1, 10)}
    counts = defaultdict(int)
    n = 0
    for v in values:
        s = str(int(abs(v))).lstrip("0")
        if not s:
            continue
        counts[int(s[0])] += 1
        n += 1
    if not n:
        return 0.0
    return sum(abs(counts[d] / n - exp[d]) for d in range(1, 10))


def _working_month(rows):
    dates = [r["date"] for r in rows if r.get("date")]
    return month_key(max(dates)) if dates else 0
