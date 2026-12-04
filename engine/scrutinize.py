#!/usr/bin/env python3
"""TDS Desk scrutiny engine.

Reads any mix of the app's TDS working files, the supplier master, the Saral
Form 140 return and the ERPNext GL dumps, scrutinises them and writes a report.

Usage:
    python scrutinize.py FILE [FILE ...] [--out report.xlsx] [--text report.md]

What it does with each file is worked out from its contents:
    a TDS working      -> line checks, recompute TDS, anomalies
    a GL dump          -> independent recompute against the matching working
    the master         -> PAN format, duplicates, one name many PANs
    a Saral return     -> deductee to challan links, tax recompute, totals
    two or more months -> cross period checks (same invoice, vendor outliers)

Optional, off by default:
    --ai               ask a language model to summarise the findings. This is
                       the only part that sends anything off the machine; read
                       the note in tdsintel/ai.py first.
    --ai-key KEY       API key (or set ANTHROPIC_API_KEY)
    --ai-model ID      model id (or set ANTHROPIC_MODEL)

Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved."""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from tdsintel import ai, checks, report
from tdsintel.findings import Findings
from tdsintel.io import (detect_kind, label_of, load_gl, load_master,
                         load_return, load_working, month_key, month_name)


def _gl_month(gl):
    dates = [r["date"] for r in gl["records"] if r["date"]]
    return month_key(max(dates)) if dates else 0


def _working_month(rows):
    dates = [r["date"] for r in rows if r.get("date")]
    return month_key(max(dates)) if dates else 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="Scrutinise TDS workings, master, return and GL dumps.")
    ap.add_argument("files", nargs="+", help="xlsx files, in any order")
    ap.add_argument("--out", default="scrutiny_report.xlsx", help="Excel report path")
    ap.add_argument("--text", default="scrutiny_report.md", help="text report path")
    ap.add_argument("--ai", action="store_true", help="add a language model summary (sends findings off the machine)")
    ap.add_argument("--ai-key", default=None)
    ap.add_argument("--ai-model", default=None)
    args = ap.parse_args(argv)

    F = Findings()
    workings, masters, returns, gls = [], [], [], []

    for path in args.files:
        src = label_of(path)
        if not os.path.exists(path):
            F.add("Working", "High", "File missing", src, "File not found", src)
            continue
        try:
            kind = detect_kind(path)
            if kind == "working":
                workings.append((src, load_working(path)))
            elif kind == "master":
                masters.append((src, load_master(path)))
            elif kind == "return":
                returns.append((src, load_return(path)))
            elif kind == "gl":
                gls.append((src, load_gl(path)))
            else:
                F.add("Working", "Low", "Unknown file", src,
                      "Could not tell what this file is (not a working, master, return or GL dump)", src)
            print(f"  read {src}: {kind}")
        except Exception as e:  # noqa: a bad file should not stop the rest
            F.add("Working", "Medium", "Could not read", src, f"{type(e).__name__}: {e}", src)
            print(f"  read {src}: FAILED ({e})")

    for src, m in masters:
        checks.check_master(m, src, F)
    for src, rows in workings:
        checks.check_working(rows, src, F)
        checks.check_anomaly(rows, src, F)
    for src, ret in returns:
        checks.check_return(ret, src, F)

    for gsrc, gl in gls:
        gmk = _gl_month(gl)
        match = None
        for wsrc, rows in workings:
            if _working_month(rows) == gmk and any(r["entity"] == gl["entity"] for r in rows):
                match = (wsrc, rows)
                break
        if match:
            checks.check_working_vs_gl(match[1], gl, f"{match[0]} vs {gsrc}", F)
        else:
            F.add("Working", "Info", "GL not compared", gsrc,
                  f"GL dump for {gl['entity']} {month_name(gmk)} has no matching working to recompute against", gsrc)

    if len(workings) >= 2:
        checks.check_crossperiod(workings, F)

    ai_note = ai.summarize(F, enabled=args.ai, api_key=args.ai_key, model=args.ai_model)

    report.write_excel(F, args.out)
    report.write_text(F, args.text, ai_note or "")

    counts = F.counts()
    print("\nScrutiny done.")
    print("  " + ", ".join(f"{lvl}: {counts.get(lvl, 0)}" for lvl in ["High", "Medium", "Low", "Info"]))
    print(f"  Excel report: {args.out}")
    print(f"  Text report:  {args.text}")
    if ai_note:
        print("\n" + ai_note)
    return 1 if counts.get("High", 0) else 0


if __name__ == "__main__":
    raise SystemExit(main())
