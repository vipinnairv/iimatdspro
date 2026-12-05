# TDS Desk

Monthly TDS working and quarterly Form 140 return for CIIE Initiatives.
Prepared by Vipin Nair. Proprietary, see LICENSE.

## What it does

**Monthly working.** Takes the ERPNext GL dumps for FCRA and Non FCRA and builds the month's TDS working. It reads every TDS ledger line, takes the taxable value and rate from the voucher narration, adds the PAN from the supplier master and sets the section code under the Income-tax Act, 2025 (1002, 1023, 1024, 1008, 1009, 1026, 1027). It then lists the challans to pay, one for each entity and nature, and checks the result against the GL. The download has six sheets: Detailed Working, Challan Summary, Summary, Project Summary, GL Reconciliation and Exceptions.

**Quarterly return.** Takes the quarter's three monthly workings and last quarter's Saral TDS file, plus the challan details, and writes the Saral TDS import file for Form 140. That file has the same Deductor, DedMaster, Deduction and Challan sheets. New deductees are added to the deductee master, and every deduction is linked to its challan. You can drop the Income Tax challan receipt PDFs onto the return and the app reads each one and fills in its challan number, date, BSR code and amount against the right month, entity and nature. Older challans (for example an unconsumed March challan) and nil or lower deduction entries are handled too.

**Data Management.** Supplier PAN list and project list, PAN conflict review, a list of what is saved in the browser, and Reset all data (asks you to type RESET). Every file you drop and every challan detail you enter is saved in the browser (IndexedDB and localStorage), so a refresh brings the screens back.

**Guide and License.** The Guide page gives step by step instructions for every part of the app; the License page holds the proprietary licence.

Form 138 (salary) is not built here, because it needs employee wise payroll data.

**Scrutiny engine.** A separate Python tool under engine/, run on your own machine, that reads the same working, master, return and GL files and writes a findings report in Excel and text. It re-derives the numbers independently and flags anything that does not agree: TDS that does not equal taxable times rate, a GL that does not tie to the working, missing or wrong PANs, section codes, duplicate invoices, a deduction with no challan, a challan smaller than the TDS on it, and drift across the quarter. It changes no file and does not run on the website. See engine/README.md.

**Challan reader.** Also under engine/, read_challans.py reads the Income Tax Department challan receipt PDFs and the month's working, pulls the challan number, date, BSR code and amount out of each PDF, works out which month, entity and nature it belongs to, and tags every deductee with the challan number it is paid under. It writes the challan details and the tagging to Excel and text. See engine/README.md.

## Checked against filed returns

* November 2026 working: 150 lines, Rs 39,68,928, nil difference with the TDS ledgers.
* Q2 2026-27 rebuilt from the July, August and September workings and the Q1 Saral file. The control totals agree with the filed Form 140: 423 deductee records, amount paid Rs 4,52,49,589.90, tax deducted Rs 13,84,905, total challan amount Rs 77,57,480. The deductee master grows from 931 to 965, as in the filed file.

## Files

| Path | What it is |
|---|---|
| app/index.html | The app, one self-contained page. Built from src. |
| src/core.js | Reading GL dumps and workbooks, monthly working, return builder, Excel writer. No outside libraries. |
| src/shell.html | Screens and styling (MiyeeBooks theme). |
| build.py | Joins src into app/index.html. Run after any change. |
| tools/make_tds_working.py | Command line version of the monthly working (Python, pandas and openpyxl). |
| tools/Run TDS Working.bat | Windows launcher: drag both GL dumps onto it. |
| engine/Python_Code_Guide.docx | Plain language guide to every Python function. |
| engine/ | Local Python tools: the scrutiny engine (a second pair of eyes on the numbers) and the challan reader (reads challan PDFs and tags deductees). See engine/README.md. |
| data/TDS_Master.xlsx | Supplier PAN master (951 suppliers) and project list. Confidential. |

## Using the app

The app runs in two places. In Claude it is hosted privately and shared only with named people, with a shared supplier master and the quarter's challan details saved for the whole team. On GitHub Pages at https://vipinnairv.github.io/iimatdspro/ it runs standalone: the master, PAN conflicts and challan details are kept in that browser on that device only. Either way files are read inside the browser and never uploaded.

First time: open Data Management and use Import master with data/TDS_Master.xlsx.

Each month: TDS Monthly Working, drop both GL dumps, clear the points to check, pay the listed challans, download the working.

Each quarter: TDS Returns, drop last quarter's final Saral file and the three monthly workings, drop the challan receipt PDFs to fill in each challan (or type them), clear every Must fix item, optionally reconcile against the deposited challan list, download the Saral file, import it in Saral TDS and generate the FVU.

## Keeping it private

* The repository stays private. GitHub Pages is turned on on purpose, served from the docs folder on main, so the app opens at a public link. Pages must stay on the docs folder, never the repo root: docs holds only the built app, so the rest of the repo is not public. The app code on that page can be read by anyone who has the link; the owner accepts this. No supplier data is on it: the master is gitignored, so it is not in the repo, and the app reads files only in the browser.
* Share the Claude artifact only with the people at CIIE Initiatives who prepare TDS.
* data/TDS_Master.xlsx holds supplier PANs. It is kept out of git and must not be copied outside CIIE Initiatives. On the GitHub Pages copy, import it on your own device; it stays in that browser.
