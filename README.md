# fast-ds-filing-pack

Helps an Indian resident prepare a **FAST-DS 2026 Form 1** declaration (Foreign Assets of Small Taxpayers Disclosure Scheme) for foreign income that was missed in past ITRs, typically US dividends earned via INDmoney, Vested or Alpaca.

It reads your own documents locally and tells you, per financial year, whether the foreign dividends were offered to tax. It then builds the computation statement PDF and the supporting-documents ZIP that Form 1 asks for.

> **Not tax advice.** The author is not a CA. Check every figure before filing. Form 1 can be refiled only until Form 2 is issued, and nothing paid is refundable. Deadline: **31-Dec-2026**.

## What it does
- **scan**: identifies each file (ITR, broker report, AIS, Foreign Assets Information), its owner (masked PAN) and period; flags duplicates and locked PDFs.
- **check**: per FY, broker foreign dividends vs ITR dividends vs AIS Indian dividends → `YES` / `NO` / `PARTIAL` declared. Vested sales (realised capital gain) are checked against Schedule FSI Capital Gain.
- **fa**: lists Schedule FA from ITR PDFs: broker/custodial (A2) and bank (A1) accounts, A3 holdings.
- **statement** / **zip**: builds the computation statement PDF and an audited ZIP (≤ 5 MB) to attach to Form 1.

Scope: Category 1(b), undisclosed foreign *income*. Asset declarations (Category 1(a) / 2) need valuation; see a CA.

## Quick start
Needs Python 3 (tested on 3.12), macOS or Linux.

```bash
./run.sh                                   # browser UI at http://127.0.0.1:8765
./run.sh check ~/Downloads/*.xlsx ~/Downloads/Form_pdf_*.pdf ~/Downloads/AIS*.pdf
./run.sh fa ~/Downloads/Form_pdf_*.pdf
./run.sh selftest                          # should print "selftest OK"
```

The first run creates a virtualenv in `~/.cache/fastds-venv` with `openpyxl`, `pypdf` and `reportlab`. Run `./run.sh <subcommand> -h` for options.

Documents you'll need (ITR PDFs, broker tax reports, unlocked AIS PDFs, Foreign Assets Information) and the full filing workflow are in [SKILL.md](SKILL.md). That file also works as an [OpenCode](https://opencode.ai) agent skill.

## Privacy
- Everything runs locally. The UI listens on 127.0.0.1 only and deletes uploads on exit or "Delete all".
- PANs and account numbers are masked in output; the full PAN appears only inside the generated statement PDF.
- The tool never logs in to the income-tax portal, submits forms or pays. You do that yourself.
- Don't commit your tax documents: `.gitignore` excludes PDFs, spreadsheets and ZIPs.
