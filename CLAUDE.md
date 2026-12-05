# TDS Desk: project notes for Claude Code

Owner: Vipin Nair, Assistant Manager, Finance and Accounts, CIIE Initiatives (IIMA Ventures), Ahmedabad.
App prepared by Vipin Nair for CIIE Initiatives. Proprietary, see LICENSE. The repository stays private. GitHub Pages is intentionally turned on, served from the `docs` folder on `main`, to host a standalone copy of the app at a public URL (see the GitHub Pages note below). The owner decided this on 4 December 2026, knowing it makes the app code public. Pages must stay on `docs`, never the repo root: the `docs` folder holds only the built app, so nothing else in the repo is on the public site. Serving from the root would publish every file, including this CLAUDE.md with the deductor PAN and TAN, the supplier PANs and the filed tokens, and the source under `src` and `tools`. The master is gitignored and the app reads files only in the browser, so no CIIE data is on the public page.

## Writing and file conventions (always follow)

* No em dashes or en dashes anywhere: code comments, UI text, README, workbook text.
* Plain, human wording. Avoid stock AI phrases (leverage, delve, robust, seamless, crucial), "not X but Y" constructions, rule-of-three lists and bold mini-header bullet stacks.
* Excel outputs: Calibri, bold headings, no colours, formulas instead of hardcoded totals where practical, number format `#,##0;(#,##0);-`, dates `dd-mm-yyyy`.
* UI follows the MiyeeBooks theme (repo vipinnairv/MiyeeBooks, `src/styles.css` and `src/shared/base.css`): saffron gradient top bar `#a9470a` to `#c85a08`, primary `#c05407`, India green accent `#138808`, warm ground `#f7f4f0`, Calibri, stat cards with a 4px coloured top strip, horizontal tab menu.
* Do not write "CIIE Initiatives" in licence, header comment or document text (owner's instruction, 5 December 2026). The one exception is the branding line "Made for CIIE Initiatives by Miyee Tech Labs (Vipin Nair)" in the app header and footer, added at the owner's request. The deductor name also stays where it is data (Saral deductor details, challan fixtures).
* Footer and licence text: "Prepared by Vipin Nair. (c) 2026 Vipin Nair. All rights reserved. For use only by people the owner has shared it with; not for copying or redistribution."

* Footer also carries the feedback contact (email miyee.india@gmail.com, WhatsApp 8160203197, added at the owner's request) and a disclaimer with "Tax rules last updated: dd-mm-yyyy". Change that date whenever section codes or rates are updated.

## Layout

| Path | Purpose |
|---|---|
| `src/core.js` | All logic, no outside libraries: zip read and write (DecompressionStream / CompressionStream), xlsx reader, monthly working builder, Excel writer, quarterly return builder, Saral file writer, PAN learning, challan receipt PDF reading. |
| `src/shell.html` | UI. Contains the marker `/*CORE*/` where core.js is inserted. |
| `build.py` | Joins the two into `app/index.html`. Run after every change. |
| `app/index.html` | The built single page app (published privately as a Claude artifact). |
| `docs/index.html` | The same built page, served by GitHub Pages from the `docs` folder on `main`. `build.py` writes it, with `docs/.nojekyll` beside it. `docs` holds only these two files, so the rest of the repo is not public. |
| `tools/make_tds_working.py` | Older Python CLI for the monthly working only (pandas, openpyxl). The app supersedes it. |
| `engine/` | Local Python scrutiny engine. Reads the working, master, return and GL files, re-derives the numbers independently and writes a findings report (Excel plus text). Separate from the app, runs on the user's machine only, changes no file. See `engine/README.md`. |
| `data/TDS_Master.xlsx` | Supplier PAN master (951 suppliers) and 21 projects. Confidential. |

GitHub Pages: served from the `docs` folder on `main` (source: Deploy from a branch, `main`, `/docs`) at `https://vipinnairv.github.io/iimatdspro/`. The `docs` folder holds only `index.html` and `.nojekyll`, so only the built app is public. Do not switch the source to the repo root: that would publish CLAUDE.md, `src`, `tools` and `build.py` as downloadable files. This copy runs standalone, with no `window.claude`, so there is no shared db and no Claude downloads capability. The app falls back to the browser: the master, PAN conflicts and each quarter's challan details are kept in `localStorage` on that device only (keys `tdsdesk:master`, `tdsdesk:panConflicts`, `tdsdesk:returns:<taxYear>-Q<n>`), nothing is uploaded, and files are saved with an ordinary browser download. The shared, team-wide master lives only in the Claude artifact below. `build.py` writes the page to both `app/index.html` (for the artifact) and `docs/index.html` (for Pages).

Hosted app: the Claude artifact copy was deleted on 5 December 2026 at the owner's request. The app now lives only on GitHub Pages, with all data kept in each user's browser.

## Navigation and browser storage

Menu pages: TDS Monthly Working (`#month`), TDS Returns (`#ret`), Guide (`#guide`), Data Management (`#data`, the old Masters page plus storage list and Reset all data), License (`#license`). The open page is kept in the hash and in `tdsdesk:page`. Dropped files (GL dumps `m:<entity>`, Saral file `r:prev`, monthly workings `r:m:<mk>`) are kept as raw bytes in IndexedDB database `tdsdesk`, store `files`, and fed back through the same readers on load (`restoreFiles`). Reset all data needs RESET typed in a dialog, clears every `tdsdesk:` localStorage key and deletes the IndexedDB database; it does not touch the shared Claude db master. `engine/Python_Code_Guide.docx` explains every Python function in plain words (generated with python-docx; keep it out of `docs`).

## Supplier name matching

`supplierIndex(suppliers).find(name)` in core.js is used by the monthly working, the return builder and the return page's PAN fill. Steps: exact (`keyOf`), name (same words after dropping legal words, titles and a trailing section tag such as "- 94C"; see `NAME_DROP`), close (letter pair and word score at least 0.88 and 0.05 ahead of the next supplier with a different PAN). Anything other than exact is flagged "PAN taken from a similar name ... please confirm" in the working's Exceptions and as a Check point in the return. Tested on the real master: all 73 November supplier names match exactly; "Ventureast Investment Advisors Pvt Ltd" matches "VENTUREAST INVESTMENT ADVISORES PRIVATE LIMITED" at 0.95; "Grey Cube Private Limited" matches "GREY CUBE" by name, which carries an individual PAN, which is why name matches are flagged too.

## Entity and data facts

* Deductor: CIIE INITIATIVES, TAN AHMC02851C, PAN AADCC5039P, deductor type Company. Responsible person Sanea Vakaliya (Director, Fin and Legal). BSR code used for challans: 0180002.
* Two books in ERPNext: FCRA (accounts end "- FC") and Non FCRA (accounts end "- NFC"). Detect the entity from the account suffix.
* GL dump: ERPNext "Query Report" export, header row has Posting Date, Account, Debit (INR), Credit (INR), Voucher No, Vendor Invoice (VIH), Supplier Invoice No, Party Type, Party, Cost Center, Remarks. First data row is "Opening".
* TDS ledgers: "TDS Payment to Contractor (Other then Advertisement)" = 194C, "TDS Professional & Technical Services" = 194J, "TDS on Rent" / "TDS on Rent of Building" = 194I, "TDS on Salary" = 192. "TDS Receivable" is excluded.
* Debits on TDS ledgers with narration "TDS payment made for the month of ..." are payment of the previous month and are kept out of the working. Any other debit is a reversal (for example JV-NFC-2026-27-769, Rs 1,700) and is flagged.
* Narration carries the taxable value and rate, for example "on 4960X1 percent", "on 17711864/- at 10 percent", "on 6,35,593X10 percent". Match the pair whose rounded product equals the TDS credit. Rounding is half up (Excel ROUND).
* Project = longest project name in the master that the cost centre starts with (after removing the FC/NFC suffix and non-alphanumerics). Non FC projects paid from their own bank: IDEX 22, IIMAvericks, Innocity - Infra, SAP 2024-25; their TDS is transferred to General by JV.

## Section codes (Income-tax Act, 2025, from 1 April 2026)

| Code | Section | Old | Use |
|---|---|---|---|
| 1002 | 392 | 192 | Salary to non government employees. Do not use 392(7) / 1004, that is PF accumulated balance (old 192A). The user's old workings wrongly labelled salary "392 (7)". |
| 1023 | 393(1) 6(i) D(a) | 194C | Contractor, individual or HUF (PAN 4th letter P or H), 1% |
| 1024 | 393(1) 6(i) D(b) | 194C | Contractor, others, 2% |
| 1008 | 393(1) 2(ii) D(a) | 194I(a) | Rent of plant and machinery, 2% |
| 1009 | 393(1) 2(ii) D(b) | 194I(b) | Rent of land, building, furniture, 10% |
| 1026 | 393(1) 6(iii) D(a) | 194J(a) | Fees for technical services, 2% |
| 1027 | 393(1) 6(iii) D(b) | 194J(b) | Professional fees, 10% |

Labels written in files look like `1024-393(1)-6(i) D(b) [194C]`. Nature for challans: PAN 4th letter C = Corporate, anything else = Other than Corporate.

## Monthly working (verified)

Output sheets: TDS Detailed Working, Challan Summary (code wise plus "Challans to pay", one per entity and nature), Summary, Project Summary (with internal transfer table), GL Reconciliation, Exceptions. Checks: missing PAN, taxable value not in narration, rate vs PAN type, same supplier invoice number in two vouchers, same supplier and amount (invoice 10,000 and above), vouchers with more than one TDS line, reversals.

November 2026 test: 150 lines, Rs 39,68,928 (FCRA 35,05,944, Non FC 4,62,984), GL difference nil, 17 points to check. Challan slots: Non FC Corporate 1,73,119; Non FC Other 1,01,115; FCRA Corporate 20,80,541; FCRA Other 4,65,038; salary 1,88,750 + 9,60,365.

## Quarterly return, Form 140 (verified)

* CIIE files with Saral TDS (Relyon). The import workbook has sheets Deductor, DedMaster, Deduction, Challan, Temp (hidden), plus an external link, data validations and named lists. The app fills last quarter's final file in place by editing the sheet XML, removes calcChain, and keeps everything else.
* Deduction sheet, data from row 3: A serial, B deductee identifier (DedMaster col D), C name, E section label, G amount paid (taxable value), H paid or credited date as text dd-mm-yyyy, J rate as decimal, K tax, P tax deducted date (same as H), Q tax paid date (challan date, real date), R challan serial as text, V remark (for example "A-Lower Deduction/No Deduction u/s 395(1)"), W certificate number.
* Challan sheet, data from row 4: A serial, B "IT Act 2025", C "200-Payable by Taxpayer", D challan number, E date, F BSR "0180002", G "Cash/ePayment", H total challan amount as per counterfoil (includes salary portion), section and amount pairs in K/L, P/Q, T/U, X/Y, AJ/AK, AN/AO and so on, AF formula summing the amount columns.
* DedMaster from row 3: A serial, C name, D identifier, L "All", P PAN, Q "Companies" or "Other Than Companies", R "No", S branch (= serial). New deductees are appended with the next serial, matched by PAN.
* The Q1 template's first Deduction row has stale formats from an older layout, so the writer uses a General style and takes the date style from the Challan sheet column E.
* Challan rule found from Q2: one challan per month per entity per nature (Corporate / Other than Corporate) for non-salary TDS. Salary is paid in the same challan and reported in Form 138.
* Older challans (unconsumed March 2026 challans 21291 for Rs 30,642 under 1027 and 21467 for Rs 57,238 under 1026 were used in August) are entered with the slot, code and amount used. The app first looks for deductions that add up exactly, otherwise it splits the largest deduction: older part taxable = amount used / rate, remainder stays on the month's challan. The filed Q2 split Khaitan and Co (30,642 + 4,421) and Daily Sachet (57,238 + 2,084); the app splits Khaitan the same way and Bhagwandas Retail instead of Daily Sachet. Both tie.
* Nil or lower deduction entries are entered by hand (no GL line exists). Q2 had CIIE Regional Innovation Foundation, Rs 3,75,000, 30-09-2026, remark A, certificate 1AA0426BCQ, linked to the September Non FC Other than Corporate challan.
* Q2 rebuild from the July to September workings plus the Q1 Saral file matched the filed Form 140 exactly: 423 records, amount paid 4,52,49,589.90, tax 13,84,905, 14 challans, challan total 77,57,480, DedMaster 931 to 965.
* Filed control totals for reference: Q1 229 records, paid 3,03,85,549.00, tax 11,31,390, challan total 40,84,720, 12 challans, token 334899600550690, receipt QWIFQZHB, filed 29 July 2026. Q2 filed 27 October 2026.
* Q3 (October to December 2026) is due 31 January 2027. Inputs: final Q2 Saral file, October, November and December workings, challan details.

## Scrutiny engine (`engine/`, verified)

A separate local Python tool, run on the user's own machine, that reads the same files and writes a findings report. It never changes a file and is not part of the website or the app. It is a second pair of eyes, written fresh so its section, PAN and rate logic is an independent check of the app's.

* Layout: `scrutinize.py` is the command line entry; the package `tdsintel` has `core.py` (sections, PAN and rate logic, rewritten from scratch so a shared bug cannot hide), `io.py` (readers that work out each file's kind from its contents), `checks.py` (the checks), `report.py` (Excel and text), `ai.py` (optional language model summary, off by default). `tests/selftest.py` builds synthetic workbooks with planted mistakes and asserts each is caught with no false alarm.
* Run: `python scrutinize.py FILE [FILE ...]`, any mix of workings, master, return and GL in any order. Writes `scrutiny_report.xlsx` (one sheet per area, most serious first, Calibri bold headers, numFmt `#,##0;(#,##0);-`) and `scrutiny_report.md`. Exits non-zero if any High finding. `run_scrutiny.bat` is the Windows drag and drop launcher. Needs openpyxl only.
* Checks: working (TDS equals taxable times rate, PAN present and valid, section code and rate against PAN type, duplicate invoice, same supplier and amount, reversals); GL recompute (re-derives each TDS ledger net straight from the GL by month and entity and compares with the working, excluding the "TDS payment made for the month of" debits); master (PAN format, blanks, one supplier two PANs, one PAN two suppliers, duplicate rows); return (tax equals taxable times rate, every deduction linked to a challan, deductees in DedMaster, deductee PAN valid, challan covers the TDS on it, control totals); cross-period over two or more workings (same invoice in two months, a vendor's amount far above its usual, a vendor's section code changing); anomaly scan (round numbers, Benford). Salary lines are skipped, not flagged.
* AI summary: off unless `--ai`. It is the only part that sends anything off the machine, and only the findings text with PANs blanked first, never the GL, working or master. Needs `ANTHROPIC_API_KEY`, `ANTHROPIC_MODEL` and the `anthropic` package.
* Testing: `python tests/selftest.py` passes all 19 named checks (7 High, 12 Medium, 3 Low, 4 Info on the synthetic set). Keep adding a planted case to the self-test for every new check.

## Challan PDF reading (in the app and in the engine, verified)

The owner asked to drop the challan receipt PDFs (Income Tax Department "Challan Receipt", ITNS 281N, the new Act 2025 format) onto the app instead of typing the challan details. This is now built in two places: step 3 of the quarterly return has a drop zone that reads the PDFs in the browser, and `engine/read_challans.py` does the same in Python and also tags each deductee with its challan number.

In the app (`src/core.js`, no outside libraries): `pdfText` inflates the FlateDecode streams with DecompressionStream, reads each font's ToUnicode map and turns the Type0 glyph codes back into text; `parseChallanText` pulls out TAN, Challan No, BSR code, Date of Deposit, Amount, Major Head (0020 Corporate, 0021 Other than Corporate) and the section wise amounts; `matchChallanSlot` ties a challan to the one return slot whose non-salary TDS equals the challan amount less salary, among slots of the same nature. The receipts draw the bold labels in one font and the values in another, and a stray "[" from the "[] 0 d" dash operator first made the TJ reader run past a font change; matching the TJ array with `[^\]]*` (an array never contains "]") fixed it. The drop zone fills each month, entity and nature's Challan No, Date, BSR and amount, warns on a TAN that is not AHMC02851C, and flags a PDF that matches no slot. Verified end to end in headless Chromium: the four November challans dropped onto the loaded November working filled all four slots (13070, 12842, 12474, 12315).

The Python tool `engine/read_challans.py` is for bulk or audit use and adds the deductee tagging:

* `tdsintel/challan.py`: `read_pdf_text` (pdfplumber first, pypdf fallback), `parse_challan_text` (pure; pulls TAN, CIN, Challan No, BSR code, Date of Deposit, Amount, Major Head and the section wise amounts), `slots_from_working`, `match_challans` (ties a challan to its month, entity and nature by matching its non-salary amount to the working's slot total, among slots of the same nature from the Major Head: 0020 Corporate, 0021 Other than Corporate), `tag_deductees` (stamps each deductee row with its challan number; salary 1002 is tagged to the entity's Other than Corporate challan).
* `read_challans.py`: CLI, takes the challan PDFs plus the month's working, writes `challan_details.xlsx` (Challans, Deductee tagging, Points to check) and `challan_details.md`. `read_challans.bat` is the Windows drag and drop launcher. Exits non-zero if a challan did not match or a deductee could not be tagged.
* io.load_working now derives the section code from the leading number of "TDS Section (New)" when there is no separate "Section Code" column, because the real workings carry the code only inside that label (for example "1023-393(1)-6(i) D(a) [194C]"). This also helps the scrutiny checks on that file shape.
* Verified against the four November 2026 challans (FC and Non FC, Corporate and Other than Corporate) and the November working: all four matched the right month, entity and nature, and all 149 deductee rows were tagged, with the section amounts tying to each challan total (FC Corporate 20,80,541 challan 13070; FC Other 14,25,403 challan 12842; Non FC Corporate 1,71,419 challan 12474; Non FC Other 2,91,565 challan 12315, all deposited 04-12-2026, BSR 0180002).
* Testing: `python tests/challan_test.py` passes 20 checks on receipt text fixtures and synthetic rows (no real PDF needed). Needs pdfplumber or pypdf.

## Open items

1. Six suppliers have two different PANs across files; confirm with the user: Ethos (AABFE1472F / AABEF1472F), S.R.Batliboi Associates LLP (ACHFS9118A / ACHFS9180N), Rajiv Nehru (AAUPN6513D / AAVPN6513D), Vinish Kathuria (AUZPK1197R / AUZPK1107R), Aagam Xerox (GHMPS2987H / HUDPS4167J), Dev Accelerator Private Limited (AAHDC9502C / AAHCD9502C). The master keeps the first one seen, but a PAN conflict review is now in Masters: when a supplier is read with a different PAN (learning from files or importing a master), it is listed there and the user keeps or switches the PAN, or dismisses. Conflicts are shared through db at `master/panConflicts` `{list:[{n,key,cands,srcs}]}`. Re-learn from the source files to surface the six.
2. Form 138 (salary return) is not built. It needs an employee wise payroll register (PAN, salary paid, TDS per employee); the GL has salary TDS only by project JV.
3. November working review points raised with the user: Venture East rent booked twice with the same supplier invoice number (VIA/26-27/SL/008 and the same with a trailing dot); Grey Cube Rs 3,54,000 booked in both FCRA and Non FCRA with the same invoice number; JV-NFC-2026-27-769 reversal of Rs 1,700 against Interglobe JV-715 with no party; IIT Mandi roadshow advance taken under 194I; Sunlight Event AV hire under 194I(b) at 10%. The user chose to leave the section judgement points.
4. Challan reconciliation is now built: step 6 of the quarterly return takes a pasted or typed list of deposited challans (one per line: challan number, date, BSR, amount, split by tab, comma or wider spacing) and flags any return challan that is missing or whose number, date, BSR or amount does not match, plus deposited challans not used in the return. It is a read-only check (pure `parseDeposited` and `reconcileChallans` in core.js) and is saved with the rest of the quarter's challan details as `recon` in the `returns/<taxYear>-Q<n>` db document. Older challans that are absent from the deposited list are shown as a soft point, not an error, since they were paid in an earlier quarter.
5. Still not built, because they need sample files of the new Income-tax Act 2025 formats that the owner does not currently have: FVU text file generation (needs a filed/validated FVU input sample; Saral TDS already makes the FVU from the import file this app produces), full 26AS / Form 168 reconciliation against the department's record (needs a sample download layout; the challan reconciliation in item 4 is the format-agnostic slice), and Form 138 salary return (blocked at source: the GL carries salary TDS only as a project JV, so there is no employee-wise payroll register of PAN, salary and TDS per person to build from).

## Testing approach used

Core logic was tested in Node by evaluating `src/core.js` with `new Function(...)` and feeding the real files: November GL dumps, July to October workings, Q1 and Q2 Saral files. Generated workbooks were recalculated in LibreOffice and compared cell by cell. The UI was checked in headless Chromium (Playwright) at 1300px and 390px widths with no script errors. Keep this approach when changing anything: rebuild Q2 and compare against the control totals above before shipping.
