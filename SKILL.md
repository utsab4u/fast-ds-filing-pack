---
name: fast-ds-filing-pack
description: Prepare an Indian FAST-DS 2026 Form 1 declaration for unreported foreign income (e.g. US dividends, sale gains, interest and securities-lending income via INDmoney/Vested/Alpaca) - collect ITRs, broker tax reports, AIS and Foreign Assets Information PDFs, ask for what's missing, reconcile year by year, build the computation statement PDF and attachment ZIP, and give step-by-step portal, payment and Form 3 instructions. Use when someone wants to file FAST-DS / FADS 2026 Form 1, check which years' foreign dividends were missed, or prepare the Form 1 supporting ZIP.
metadata:
  scope: category-1b-income
  deadline: "2026-12-31"
---

## What I do
- Identify every document (kind, owner, period, duplicates, encrypted) and ask only for what's missing.
- Reconcile each financial year: broker foreign dividends vs ITR dividends vs AIS Indian dividends → which years go into Form 1.
- Build `01_Computation_Statement.pdf` and `FAST-DS_Form1_Supporting.zip` (≤ 5 MB, audited), plus a filled-in entry guide.
- Review the user's saved Form 1 Preview, then guide Form 2 → payment → Form 3 → Form 4.

**Scope:** Category 1(b) — undisclosed foreign *income* (dividends/interest). Category 2 (₹1 lakh, missed Schedule FA assets) and Category 1(a) need Rule 3 valuation: point the user to `~/fast-ds-2026-skill` (bhavykhatri) if present, or a CA. Explain the trade-off once: declaring income only leaves missed Schedule FA years outside immunity (₹20 lakh relief is unsettled for defaults before 1-Oct-2024).

## Hard rules
1. Say once that you're not a CA. Form 1 can be refiled only until Form 2 issues (FAQ Q84); nothing paid is refundable.
2. **Never** take portal credentials, log in, e-verify, submit or pay. The user does all portal actions; you prepare and review.
3. **Mask PANs in chat** (`ABCDE****F`). Write the full PAN only inside the statement PDF (read from the broker report, never retyped). Delete temp text extracts when done. Also mask foreign TINs (Schedule FSI/TR rows), broker account numbers and addresses. Never dump whole sheets or forms: Vested's "User Details" sheet has the DriveWealth and Vested account IDs, and Part A of Form 1 has the address. Print only the rows you need.
4. **Check the owner of every file.** Family members' reports get mixed in (same surname, same broker). `scan` prints owner and flags duplicates; stop if PANs differ from the ITRs. Confirm the folder with the user before reading tax documents; `~/Downloads` usually holds other people's AIS/ITRs too.
5. Deadline: Form 1 by **31-Dec-2026**. Leave days for portal issues.
6. **Foreign income is more than dividends.** Check every section of every broker report for: dividends, sales (capital gain, including corporate cash-outs such as the Twitter take-private on 31-Oct-2022), interest on uninvested cash, securities lending (SLIP) and spinoffs. Anything left out of Form 1 is not covered by immunity, even ₹2.

## Setup
```bash
T=${TMPDIR:-/tmp}/fastds; python3 -m venv $T/venv && $T/venv/bin/pip -q install openpyxl pypdf reportlab
P="$T/venv/bin/python"; S=<this skill dir>/scripts/fastds_pack.py
$P $S selftest            # must print "selftest OK"
```

**Browser UI (optional, for users who prefer clicking):** `<skill dir>/run.sh` (first run sets up a venv in `~/.cache/fastds-venv`) → opens `http://127.0.0.1:8765`. Second tab "Schedule FA" lists each uploaded ITR's broker/bank accounts and holdings (same parser as `fa`). `run.sh <subcommand> ...` runs any `fastds_pack.py` subcommand with the same venv (e.g. `run.sh fa ~/Downloads/Form_pdf_*.pdf`). It explains the scheme, takes uploads, flags missing/locked/duplicate documents, shows the per-FY verdicts (tick years to declare), and builds the statement PDF, ZIP and entry guide in the page. Local only; uploads are deleted on Ctrl+C or "Delete all".

## Workflow (create a todo list with these phases)

### 1. Intake
Ask where the files are (usually `~/Downloads`), then `$P $S scan <files...>`.

| Need | Per | How the user gets it |
|---|---|---|
| ITR PDFs (acknowledgement + full form) | every AY since the foreign account opened | e-File → Income Tax Returns → View Filed Returns → download form PDF |
| Broker US-stocks tax report (xlsx) | every FY since opening, per broker | INDmoney app → tax reports (consolidated report also works, `Dividend` sheet). Vested: `Summary-<PAN>-<name>-FY<yr>-Vested Finance.xlsx` only (ignore the Form 67 / Schedule FA/FSI/TR files); gross = received USD × Vested's rate, which is the RBI reference rate, not SBI TT; also lists foreign interest and securities-lending (SLIP) income, declared unless Schedule FSI covers dividends + interest. Vested sales (Short/Long Term Gains sections) are computed: gain = (proceeds − cost) × Vested's rate, netted per FY (s.70), checked against Schedule FSI Capital Gain. Vested reports before FY 2022-23 have no name/PAN, so owner can't be verified from them - confirm with the user. INDmoney sales are read from its Short-term/Long-term sections using its own taxable gain (sale and purchase at their own months' rates) |
| AIS **PDF**, unlocked | each FY being checked | AIS → Download → PDF; open with PAN lowercase + DOB `DDMMYYYY`, save an unlocked copy (Print → Save as PDF). **AIS JSON is encrypted** (AIS Utility only) — ask for PDF |
| Foreign Assets Information, unlocked | CY 2022 → latest | Compliance Portal **home page → Reports → Foreign Assets Information** → year → Download PDF. Not inside the AIS/TIS tabs; same password format. Missing years are normal |

Ask (record answers): resident (ROR) in each declared year? any other foreign holdings ever (other app, bank, crypto, PayPal/Wise, employer RSUs)? any BMA/PMLA notices or e-proceedings? any FAST-DS Form 1 already filed? which category (income only vs + ₹1 lakh Category 2)?

### 2. Reconcile per FY
**Shortcut (no LLM needed):** `$P $S check <broker xlsx...> <ITR PDFs/JSONs...> <unlocked AIS PDFs...> [--json]` matches documents by FY (latest return per AY wins) and prints, per year, `YES ₹declared` / `NO ₹undeclared` / `PARTIAL ₹declared / ₹undeclared` / `LIKELY NO` (no AIS) / `N/A` / `NO RETURN`, with the numbers behind it. It warns if documents belong to different PANs. AIS holds only Indian dividends, so the rule is ITR dividends vs AIS Indian + broker foreign, unless Schedule FSI (Other Sources) already shows it. Use the steps below to explain or override a verdict.

1. `$P $S dividends <broker xlsx...> --csv $T/divs.csv` → per-FY foreign dividends, US tax, and the Rule 115 check (one SBI rate per month). Investigate any "!!" line.
2. `$P $S ais <AIS pdfs...>` → Indian dividends per FY (SFT-015 + TDS-194 entries not already in SFT).
3. `scan` on the ITRs gives `itr_dividends`, Schedule FA rows, and `fsi_country`. `$P $S fa <ITR PDFs...> [--json]` lists each ITR's Schedule FA: broker/custodial (A2) and bank (A1) accounts with institution, masked account, opening date, peak/closing, plus A3 holdings. Use it to spot a broker account missing from Schedule FA (e.g. a Vested DriveWealth account not listed).
4. Decide per FY:

| Evidence | Verdict |
|---|---|
| Schedule FSI lists the foreign income **and** it appears in the matching head (OS dividends / CG schedule) | offered → exclude |
| FSI lists it under the wrong head (e.g. "Capital Gain") but the CG schedule shows 0 foreign gains | **not in total income → declare** |
| ITR dividends ≥ AIS Indian + broker foreign | offered → exclude (surplus is a domestic matter) |
| ITR dividends ≈ AIS Indian, or ITR < AIS Indian + foreign | **not (fully) offered → declare** the year's foreign amount |
| In between / AIS missing | ask for AIS; quarterly breakup (16/3–31/3 bucket matching foreign) is a hint only — round-number splits (1,000/1,000/…) mean nothing |
| Schedule FSI (Other Sources) shows only part of the foreign dividends | **declare only the shortfall** (`check` shows it in Undeclared and the statement subtracts it as "Less: in ITR"). FSI can have one row per TIN, so add them up. If a broker's figure matches FSI exactly, that broker was declared |
| Foreign sale gain: Schedule FSI Capital Gain = 0 | **declare** the broker's gain. Supporting hint: in Schedule CG "F Information about accrual/receipt of capital gain", row 3 (short-term at applicable rates) is 0 in the quarter of the sale |
| Interest / SLIP | declare unless FSI Other Sources ≥ dividends + interest |

Read Schedule FSI yourself whenever a verdict is UNKNOWN, or PARTIAL with the note "split is arithmetic only". The layout differs: ITR-3 numbers "v Other Sources" / "iv Capital Gains"; AY 2022-23 and older print "Dividends Gross" (no comma) and "Schedule TR Details Summary".

If the user brings another analysis (a CA's or another tool's), reconcile it line by line. Small differences usually come from the exchange-rate method: Vested uses the RBI reference rate rather than SBI TT, and INDmoney converts a sale's proceeds and its cost at their own months' rates, where others use one rate for the gain. Keep the figure the attached broker report shows; if unsure, take the higher one. Never drop an item because it's small.

Gotchas: the ITR **PDF** download sometimes saves 0 bytes — ask for the ITR **JSON** (same page) and read `ScheduleOS`/`DividendGross`, `PartA_GEN1.FilingStatus.ResidentialStatus`, and whether `ScheduleFSI`/`ScheduleFA` keys exist. From Apr-2026 AIS uses Income-tax Act 2025 labels ("Tax Year", `TDS-393` dividend codes); `ais` handles both. Unlocked copies may be saved to `~/Documents` — check there too.

Show the user a year table: FY, form, foreign dividends, reported?, evidence, Schedule FA status, action. Note ITR-U is usually impossible here (US 25% withholding ≥ Indian tax on the dividend → no extra tax), and the latest AY can instead be revised (Schedule FSI/TR + Form 67) by 31-Mar of the following year.

### 3. Statement
`$P $S statement --csv $T/divs.csv --fy <FYs to declare> --report <one broker xlsx of the declarant> --out <outdir>/01_Computation_Statement_FAST-DS_Form1.pdf --itr-div FY=N ... --ais-div FY=N ... [--gains <broker xlsx...>] [--interest <Vested xlsx...>] [--offered FY=N ...]` (`--gains`: only for FYs where `check` says the capital gain wasn't in Schedule FSI; `--offered`: the dividends `check` shows as already declared for a PARTIAL year, so only the Undeclared amount goes in)
Open the PDF (Read tool) and check layout and figures. Payable = round(60% × Σ round(FY totals)).

### 4. ZIP
Ask the user to export each declared FY's broker xlsx to PDF (Excel/Numbers → Save as PDF; the active "US Stocks" sheet is enough). Don't automate this: sandboxed Mac Excel's AppleScript `save as … PDF file format` times out on the file-access prompt, then silently writes nothing. Keep xlsx out of the ZIP (upload must be PDF/ZIP; spreadsheets inside are untested). Then:
`$P $S zip --out <outdir>/FAST-DS_Form1_Supporting.zip Computation_Statement=<pdf> INDmoney_US_Stocks_Report_FY<fy>=<pdf> ... AIS_FY<fy>=<pdf> ... Foreign_Assets_Information_CY<yr>=<pdf>`
It rewrites PDFs (fixes Excel's broken xref), numbers them, and audits encryption/text/size. All lines must say `encrypted=False, text=yes` and `OK`.
The UI's Build attaches only INDmoney PDFs and AIS PDFs, so build the ZIP with `zip` when the user has Vested reports: add `Vested_Tax_Report_FY<fy>=<pdf>` for every declared year, especially years with a Vested sale or interest. `scan` doesn't recognise Vested PDF exports; pair them with an FY using the dates inside (reports before FY 2022-23 have no "Financial Year" line). Order: statement, then per FY: INDmoney, Vested, AIS. 13 PDFs for 5 years came to about 4.2 MB.

### 5. Entry guide
Write `<outdir>/00_Form1_Entry_Guide.md` from the template below with the real rows and totals.

### 6. Preview review
User fills Form 1, clicks Preview, saves it as PDF (Cmd+P). Read it and check: Part B = only **2) Undisclosed foreign income**; all asset items "No"; I1 "Yes" with one row per FY, Resident; ZIP attached; 4(ii)/4(iii) = total; 4(iv)–(vi) = 0; 5 = payable; 6 = 0; 7 = payable. **The I1 table scrolls horizontally — the saved PDF cuts off country/type/amount**, so have the user confirm each row's amount on screen (swapped amounts still give the right total). Then they e-verify. Tell them to move/delete the Preview PDF (contains PAN, address, IP).

### 7. After filing
Form 2 within 1 month after the filing month → pay within 2 months from the end of the month it's received (then +2 months at 1%/month; after that void). Then Form 3 once, then Form 4. Archive everything.

The "Filed Form" PDF from View Filed Forms still carries a "Preview" mark and has no acknowledgement number. Have the user confirm on the portal that it's filed and e-verified. Its text does contain every I1 column, so review it with `pdf_text` (print Part B onward only, never Part A).

**Refiling Form 1** (allowed until Form 2 issues, and before 31-Dec): the statement inside the ZIP must match the new Form 1 amounts. Before rebuilding, rename the filed ZIP, statement and entry guide `*_v1_filed.*`; regenerate the statement and the ZIP; have the user attach the new ZIP. Afterwards check that Form 2 shows the new payable amount; if it shows the old one, raise it before paying.

## Portal facts (observed Dec 2026)
- Path: e-File → Income Tax Forms → File Income Tax Forms → **Forms as per other Acts** → Form 1 of FADS 2026 → Online/Original.
- Part B lists four annexures; use **"Annexure to Undisclosed foreign income"** → Provide details. Inside: A1–A6 asset items → **No**; **I1. Any Income → Yes** → + Add Details per FY. "Attach Supporting Documents" sits under I1.
- Text fields reject `> < &`. Passport only if claiming non-resident status.
- I1 "Type of income" accepted 86 characters, e.g. "Dividend, capital gain and interest - US listed shares and ETFs (via INDmoney, Vested)". Use one row per FY; the order of rows doesn't matter.
- Payment: e-Pay Tax → **Income-tax Act, 1961** → New Payment → tile "Foreign Assets of Small Taxpayers Disclosure Scheme, 2026 (ITNS 289)"; AY 2026-27 pre-filled; minor head **116** (non-corporate). Split: (a) Tax = 60% amount, (b) Fee = Category 2 fee, (c) Interest. Wrong head = no correction, no refund.

## Known tool gaps (handle by hand)
- UI Build doesn't attach Vested PDFs → use `zip` (step 4). Don't rebuild from the UI after hand-building the ZIP; it overwrites it.
- Vested "Income from Spinoff" rows and INDmoney interest are not parsed (both were 0 in the reports seen so far). Check those sections for non-zero totals.
- A sale gain that Schedule FSI shows only partly is declared in full.
- INDmoney sale rows are read by position and assume the expense columns are filled (0s). If a gain looks wrong, compare it with the report's "Total" row.
- `check` takes Schedule FSI as the only proof for sales and interest. If the user says a foreign gain was returned in Schedule CG without FSI, verify it and untick that year.

## Entry guide template
```markdown
# FAST-DS 2026 — Form 1 entry guide (internal, do not upload)
Declarant: <name> · Declaration: undisclosed foreign income only · Deadline 31-Dec-2026
## Part A — pre-filled; passport blank
## Part B — tick only: 2) Undisclosed foreign income
## Annexure to Undisclosed foreign income → Provide details
A1–A6: No · I1. Any Income: Yes → + Add Details:
| Field | Row 1 | Row 2 |
|---|---|---|
| Previous year | <FY> | <FY> |
| Residential status | Resident | Resident |
| Type of income | Dividend[, capital gain and interest] - US listed shares and ETFs (via <apps>) | same |
| Country | United States Of America | United States Of America |
| Amount (INR) | <n> | <n> |
Attach Supporting Documents: FAST-DS_Form1_Supporting.zip
## Expected Parts C & D
4(ii) <total> · 4(iii) <total> · 4(iv)-(vi) 0 · 5 <payable> · 6 0 · 7 <payable>
## Verification → Place → Preview (save PDF, confirm I1 amounts on screen) → Proceed to e-Verify
## After filing
1. Download acknowledgement + filed form (View Filed Forms → Forms as per other Acts).
2. Form 2 → pay ITNS 289: AY 2026-27, minor head 116, Tax = <payable>, Fee = 0, Interest = 0. Keep BSR code, challan no., date.
3. Form 3 once the challan shows (30 min–2 working days; never pay twice). Then Form 4.
4. Follow-ups: revise latest AY for Schedule FSI/TR + Form 67 if foreign tax credit unclaimed; next ITR needs Schedule FA (incl. custodial account A2), FSI/TR, Form 67/44.
```
