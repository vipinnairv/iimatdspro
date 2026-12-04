# TDS Desk scrutiny engine

A local Python tool that scrutinises the files TDS Desk works with and writes a findings report. It is a second pair of eyes on the numbers, run on your own machine. It does not change any file and does not run on the website; it is separate from the app.

## What it reads

Give it any mix of these, in any order. It works out what each file is from its contents.

| File | What it checks |
|---|---|
| A TDS working (from the app) | Every line: PAN, rate against section and PAN type, section code, taxable value, TDS equals taxable times rate, duplicate invoice numbers, same supplier and amount, reversals. |
| An ERPNext GL dump | Re-derives each TDS ledger's net straight from the GL and compares it with the working. A difference means the two do not agree. |
| The supplier master | PAN format, blanks, one supplier with two PANs, one PAN on two suppliers, duplicate rows. |
| A Saral Form 140 return | Each deduction's tax against taxable times rate, every deduction linked to a challan, deductees present in DedMaster, challan amount covers the TDS linked to it, control totals. |
| Two or more monthly workings | Across the quarter: the same invoice in two months, a vendor's amount far above its usual, a vendor's section code changing. |

## Running it

Needs Python 3.9 or later and openpyxl.

```
pip install -r requirements.txt
python scrutinize.py FILE [FILE ...]
```

For example, a whole quarter at once:

```
python scrutinize.py TDS_Working_October_2026.xlsx TDS_Working_November_2026.xlsx TDS_Working_December_2026.xlsx TDS_Master.xlsx 26Q_Q3.xlsx FCRA_GL_Oct.xlsx NonFCRA_GL_Oct.xlsx
```

It writes two reports next to where you run it: `scrutiny_report.xlsx` (one sheet per area, most serious first) and `scrutiny_report.md` (plain text). Change the names with `--out` and `--text`. The command ends with a non-zero code if there is any High finding, so it can be used in a script.

On Windows you can drag the files onto `run_scrutiny.bat`.

## Severity

- High: almost certainly wrong, fix before filing (TDS does not equal taxable times rate, GL does not tie, no PAN, a deduction with no challan, a challan smaller than the TDS on it).
- Medium: likely wrong or needs a decision (section code, rate against PAN type, duplicate invoice, a reversal to net off).
- Low: worth a glance (same supplier and amount, duplicate master rows).
- Info: context, not a problem (control totals, round-number amounts, the Benford scan).

## The optional AI summary

Off by default. Everything above runs fully on your machine and sends nothing anywhere. If you pass `--ai`, the tool asks a language model to write a short summary of the findings. That is the only part that sends anything off the machine: it sends the findings text, with PANs blanked out first, and never the GL dumps, the working or the master. Supplier names inside a finding are not removed, so use it only if you accept sending those few names to the model's API.

```
set ANTHROPIC_API_KEY=your-key
set ANTHROPIC_MODEL=the-current-model-id
python scrutinize.py ... --ai
```

It needs the `anthropic` package (`pip install anthropic`). Read the note at the top of `tdsintel/ai.py` before turning it on.

## Testing

```
python tests/selftest.py
```

This builds small workbooks with known mistakes in a temporary folder and checks that the engine finds each one and does not raise false alarms.

## Files

| Path | Purpose |
|---|---|
| `scrutinize.py` | Command line entry and orchestration. |
| `tdsintel/core.py` | Section codes, PAN and rate logic, written fresh so it is an independent check. |
| `tdsintel/io.py` | Reads the working, master, return and GL files. |
| `tdsintel/checks.py` | The checks. |
| `tdsintel/report.py` | Excel and text reports. |
| `tdsintel/ai.py` | Optional language model summary, off by default. |
| `tests/selftest.py` | Self-test on synthetic files. |

Prepared by Vipin Nair for CIIE Initiatives. (c) 2026 Vipin Nair. All rights reserved. For CIIE Initiatives' internal use only; not for copying or redistribution.
