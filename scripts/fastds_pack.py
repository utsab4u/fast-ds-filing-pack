#!/usr/bin/env python3
"""FAST-DS 2026 Form 1 filing pack: scan documents, extract foreign dividends,
sum AIS dividends, build the computation statement PDF and the attachment ZIP.

Requires: openpyxl, pypdf, reportlab (install into a throwaway venv).

Subcommands
  scan       FILE...                         identify each file: kind, owner, masked PAN, period, encrypted, duplicates
  dividends  XLSX... --csv OUT.csv           extract US dividend rows (INDmoney US-stocks or consolidated report)
  ais        AIS.pdf...                      sum Indian dividends in unlocked AIS PDFs (SFT-015 + TDS-194 not already in SFT)
  check      FILES... [--json]               per FY: foreign dividend declared? YES/NO/PARTIAL + amount (broker xlsx + ITR PDF/JSON + AIS PDF)
  statement  --csv ROWS.csv --fy FY... --report XLSX --out OUT.pdf [--itr-div FY=N] [--ais-div FY=N]
  zip        --out OUT.zip LABEL=PATH...     rewrite PDFs cleanly, zip with numbered names, audit (<= 5 MB)
  selftest                                   synthetic end-to-end check
"""
import argparse
import csv
import datetime as dt
import hashlib
import io
import os
import re
import sys
import tempfile
import zipfile
from collections import defaultdict

PAN_RE = re.compile(r"\b([A-Z]{5})\d{4}([A-Z])\b")
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}")
ZIP_LIMIT = 5 * 1024 * 1024


def mask(s):
    """Mask PANs so they never reach chat output."""
    return PAN_RE.sub(r"\1****\2", str(s))


def rup(x):
    """Round to whole rupees, 0.50 up (Python's round() is banker's: round(4.5) == 4)."""
    from decimal import ROUND_HALF_UP, Decimal
    return int(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def fy_of(date_str):
    d = dt.date.fromisoformat(date_str[:10])
    start = d.year if d.month >= 4 else d.year - 1
    return f"{start}-{str(start + 1)[2:]}"


def pdf_text(path):
    import pypdf
    r = pypdf.PdfReader(path)
    if r.is_encrypted:
        return None, 0
    return "\n".join(p.extract_text() or "" for p in r.pages), len(r.pages)


def xlsx_header(path):
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    info = {"sheets": wb.sheetnames}
    for r in ws.iter_rows(min_row=1, max_row=8, values_only=True):
        v = [x for x in r if x not in (None, "")]
        if len(v) >= 2:
            k = str(v[0])
            if k.startswith("Client Name"):
                info["name"] = v[1]
            elif k.startswith("Client PAN"):
                info["pan"] = v[1]
            elif k.startswith(("Financial Year", "Tax Year")):
                info["period"] = f"{k.rstrip(':')} {v[1]}"
    return wb, info


# ---------------------------------------------------------------- scan
def scan_file(f, seen):
    """Identify one file -> dict(file, dup_of, kind, owner/owner_pan, period, ...). `seen` maps md5 -> first path."""
    md5 = hashlib.md5(open(f, "rb").read()).hexdigest()
    dup = seen.get(md5)
    seen.setdefault(md5, f)
    row = {"file": os.path.basename(f), "dup_of": os.path.basename(dup) if dup else ""}
    try:
        if f.lower().endswith(".xlsx"):
            _, info = xlsx_header(f)
            kind = "broker-consolidated" if "LTCG" in info["sheets"] else (
                "broker-us-stocks" if "US Stocks" in info["sheets"] else "xlsx-other")
            row.update(kind=kind, owner=info.get("name", "?"), pan=mask(info.get("pan", "?")),
                       period=info.get("period", "?"))
        elif f.lower().endswith(".pdf"):
            t, _ = pdf_text(f)
            if t is None:
                row.update(kind="pdf-ENCRYPTED (ask for unlocked copy)")
            else:
                if "Foreign Assets Information" in t or ("Bank Account Number" in t and "TSN" in t):
                    kind = "fai"  # checked first: the FAI report may also mention AIS
                elif "Annual Information Statement" in t:
                    kind = "ais"
                elif "Acknowledgement Number" in t and re.search(r"ITR-?\s?[1-4]", t):
                    kind = "itr"
                elif "Form No. 1" in t and "Foreign Assets Of Small Taxpayers" in t:
                    kind = "form1-preview"
                elif "Client PAN" in t:  # shortcut: assumes the Excel->PDF export keeps the "Client PAN:" header row; verify on other brokers
                    kind = "broker-pdf"
                else:
                    kind = "pdf-other"
                # owner = most frequent PAN (company PANs appear once; owner is on every page/header)
                from collections import Counter
                pans = Counter(m.group(0)[:10] for m in re.finditer(r"[A-Z]{5}\d{4}[A-Z](?=\d|\b)", t))
                owner = mask(pans.most_common(1)[0][0]) if pans else "?"
                ay = re.search(r"Assessment\s*Year\D{0,40}?(20\d\d-\d\d)", t)
                fy = (re.search(r"Tax Year\D{0,40}?(20\d\d-\d\d)", t)  # Income-tax Act 2025 label, from Apr-2026
                      or re.search(r"Financial Year\D{0,40}?(20\d\d-\d\d)", t))
                form = re.search(r"\b(ITR-?\s?[1-4])\b", t)
                row.update(kind=kind, owner_pan=owner,
                           period=(f"AY {ay.group(1)}" if ay and kind == "itr" else "") or (f"FY {fy.group(1)}" if fy else ""))
                if kind == "itr":
                    div = re.search(r"Dividends?, Gross.*?1a\s+([\d,]+)", t) or re.search(r"^\s*2 Dividend\s+([\d,]+)", t, re.M)
                    fa = t.lower().find("details of foreign assets")
                    fa_rows = len(re.findall(r"\d{2}/\d{2}/20\d\d", t[fa:fa + 8000])) if fa >= 0 else None
                    if not ay:  # ITR-3 layout: derive AY from Schedule FA's calendar year
                        cy = re.search(r"31st December,?\s*(20\d\d)", t)
                        if cy:
                            y = int(cy.group(1)) + 1
                            row["period"] = f"AY {y}-{(y + 1) % 100:02d}"
                    row.update(form=form.group(1).replace(" ", "").replace("-", "") if form else "",
                               itr_dividends=div.group(1) if div else "?",
                               schedule_fa=("absent (ITR-1/4 has none)" if fa < 0 else f"{fa_rows} dated rows"),
                               fsi_country=bool(re.search(r"\d-UNITED STATES", t)))
        elif f.lower().endswith(".json"):
            head = open(f, "rb").read(80)
            row.update(kind="json-ENCRYPTED (AIS JSON is for the AIS Utility; ask for PDF)"
                       if not head.lstrip().startswith((b"{", b"[")) else "itr-json" if b'"ITR"' in head else "json")
        else:
            row.update(kind="other")
    except Exception as e:  # report and keep scanning
        row.update(kind=f"error: {e}")
    return row


def cmd_scan(a):
    seen = {}
    for f in a.files:
        row = scan_file(f, seen)
        print(" | ".join(f"{k}={v}" for k, v in row.items() if v))


# ---------------------------------------------------------------- dividends
def extract_dividends(path):
    """Return (rows, info). Row = dict(fy,date,company,usd,rate,inr,tax_usd,tax_inr)."""
    wb, info = xlsx_header(path)
    sheet = "US Stocks" if "US Stocks" in wb.sheetnames else "Dividend"
    ws = wb[sheet]
    rows, in_sec = [], False
    for r in ws.iter_rows(values_only=True):
        v = [x for x in r if x not in (None, "")]
        if not v:
            continue
        s = str(v[0])
        if s.startswith(("Dividend (", "Dividends From US")):
            in_sec = True
            continue
        if in_sec and s == "Total":
            in_sec = False
            continue
        if in_sec and len(v) >= 7 and DATE_RE.match(str(v[1])):
            # layout: company, date, SBI rate, USD, INR, tax USD, tax INR, broker
            d = str(v[1])[:10]
            rows.append(dict(fy=fy_of(d), date=d, company=str(v[0]).strip(), rate=float(v[2]),
                             usd=float(v[3]), inr=float(v[4]), tax_usd=float(v[5]), tax_inr=float(v[6])))
    return rows, info


def load_dividends(files):
    """Dividend rows from broker xlsx files, deduped and date-sorted -> (rows, {(name, masked PAN)})."""
    allrows, owners = [], set()
    for f in files:
        rows, info = extract_dividends(f)
        owners.add((info.get("name"), mask(info.get("pan"))))
        allrows += rows
    # dedupe (same FY report downloaded twice, or per-FY + consolidated report)
    uniq = {(r["date"], r["company"], r["usd"], r["inr"]): r for r in allrows}
    return sorted(uniq.values(), key=lambda r: r["date"]), owners


def rate_check(rows):
    """Rule 115 uses one rate per month (SBI TT buy on last day of previous month) -> {month: rates} where >1 rate."""
    month_rates = defaultdict(set)
    for r in rows:
        month_rates[r["date"][:7]].add(r["rate"])
    return {m: sorted(x) for m, x in month_rates.items() if len(x) > 1}


def cmd_dividends(a):
    rows, owners = load_dividends(a.files)
    if len(owners) > 1:
        print(f"!! files belong to different people: {owners} - stop and confirm", file=sys.stderr)
    with open(a.csv, "w", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0].keys()) if rows else ["fy"])
        w.writeheader()
        w.writerows(rows)
    by = defaultdict(lambda: [0, 0.0, 0.0, 0.0])
    for r in rows:
        b = by[r["fy"]]
        b[0] += 1; b[1] += r["usd"]; b[2] += r["inr"]; b[3] += r["tax_inr"]
    for fy in sorted(by):
        n, usd, inr, tax = by[fy]
        print(f"FY {fy}: {n} dividends | US$ {usd:.2f} | INR {inr:.2f} (declare {rup(inr)}) | US tax INR {tax:.2f}")
    odd = rate_check(rows)
    print("rate check: one rate per month" if not odd else f"!! >1 rate in a month (not Rule 115?): {odd}")
    print(f"owner(s): {owners} -> {a.csv}")


# ---------------------------------------------------------------- ais
def ais_dividends(text):
    lines = text.splitlines()
    sft, tds = [], []
    for i, l in enumerate(lines):
        if "SFT-015" in l or "TDS-194 Dividend" in l or re.search(r"TDS-393.*Dividend", l):  # 393 = Income-tax Act 2025 (from Apr-2026)
            m = re.search(r"\s(\d+)\s+([\d,]+)\s*$", l)
            j = i + 1
            while not m and j < min(i + 4, len(lines)):
                m = re.match(r"^(\d+)\s+([\d,]+)\s*$", lines[j].strip())
                j += 1
            if not m:
                continue
            amt = int(m.group(2).replace(",", ""))
            if "SFT-015" in l:
                name = l.split("(SFT-015)")[-1].split("(")[0].strip()
            else:  # TDS line: company sits just before its 10-char TAN in brackets
                mt = re.search(r"\)\s+([A-Za-z0-9][A-Za-z0-9 .&'()-]{2,}?)\s*\([A-Z]{4}\d{5}[A-Z]\)", l)  # names may contain "(INDIA)"
                name = mt.group(1) if mt else l
            (sft if "SFT-015" in l else tds).append((name.upper()[:12], amt))
    extra = [t for t in tds if not any(t[0][:8] == s[0][:8] and t[1] == s[1] for s in sft)]
    return sum(a for _, a in sft) + sum(a for _, a in extra), len(sft), extra


def cmd_ais(a):
    for f in a.files:
        t, _ = pdf_text(f)
        if t is None:
            print(f"{f}: ENCRYPTED - ask for an unlocked copy")
            continue
        fy = re.search(r"Tax Year\D{0,40}?(20\d\d-\d\d)", t) or re.search(r"Financial Year\D{0,40}?(20\d\d-\d\d)", t)
        total, n, extra = ais_dividends(t)
        print(f"{os.path.basename(f)}: FY {fy.group(1) if fy else '?'} | Indian dividends INR {total:,} "
              f"({n} SFT-015 rows + TDS-only {extra})")


# ---------------------------------------------------------------- check
def classify(foreign, itr_div, ais_indian, fsi_os=None, tol=1):
    """Was the year's foreign dividend declared? -> (verdict, declared, undeclared, reason).

    Pure rule, no I/O. AIS holds only *Indian* dividends, so the test is
    ITR dividends vs AIS Indian + broker foreign, unless Schedule FSI (Other Sources) shows it.
    """
    if foreign <= 0:
        return "N/A", 0, 0, "no foreign dividends this year"
    if fsi_os and fsi_os >= foreign - tol:
        return "YES", foreign, 0, f"Schedule FSI (Other Sources) shows {fsi_os}"
    if itr_div is None:
        return "UNKNOWN", 0, 0, "ITR dividend figure not found"
    if ais_indian is None:
        return "LIKELY NO", 0, foreign, f"FSI has no Other Sources income; no AIS to verify (ITR dividends {itr_div})"
    gap = itr_div - ais_indian
    nums = f"ITR {itr_div:,} vs AIS Indian {ais_indian:,} + foreign {foreign:,}"
    if gap >= foreign - tol:
        return "YES", foreign, 0, nums
    if gap <= tol:
        return "NO", 0, foreign, nums
    return "PARTIAL", gap, foreign - gap, nums + "; split is arithmetic only - declare the full foreign amount to be safe"


def _ack_date(t):
    m = re.search(r"Date of [Ff]iling\s*:?\s*(\d{2}-[A-Za-z]{3}-\d{4})", t)
    return dt.datetime.strptime(m.group(1), "%d-%b-%Y").date().isoformat() if m else ""


def itr_facts(path):
    """AY, filing date, owner, dividends returned, Schedule FSI Other Sources / Capital Gain - from ITR PDF or JSON."""
    import json
    from collections import Counter
    if path.lower().endswith(".json"):
        d = json.load(open(path))["ITR"]
        form, body = next(iter(d.items()))

        def find(o, rx):
            if isinstance(o, dict):
                for k, v in o.items():
                    if re.search(rx, k) and isinstance(v, (int, float)):
                        yield v
                    yield from find(v, rx)
        y = next(find(body, r"^AssessmentYear$"), None) or int(re.search(r"20\d\d", json.dumps(body.get(f"Form_{form}", {}))).group(0))
        fsi = body.get("ScheduleFSI")
        return dict(ay=f"{y}-{(int(y) + 1) % 100:02d}", form=form, filed=body.get("CreationInfo", {}).get("JSONCreationDate", ""),
                    owner=mask(re.search(r"[A-Z]{5}\d{4}[A-Z]", json.dumps(body)).group(0)),
                    div=next(find(body.get("ScheduleOS", body), r"^Dividend(Gross)?$"), None),
                    fsi_os=(sum(find(fsi, r"(?i)othsrc|othersrc|incfromos")) if fsi else None), fsi_cg=None)
    t, _ = pdf_text(path)
    if t is None:
        raise SystemExit(f"{path}: encrypted")
    ay = re.search(r"Assessment\s*Year\D{0,40}?(20\d\d-\d\d)", t)
    filed = _ack_date(t)
    if ay:
        ay = ay.group(1)
    elif (cy := re.search(r"31st December,?\s*(20\d\d)", t)):  # ITR-3 layout: Schedule FA's calendar year + 1
        ay = f"{int(cy.group(1)) + 1}-{(int(cy.group(1)) + 2) % 100:02d}"
    elif filed:  # last resort: the AY is the financial year the return was filed in (fine for 139(1)/(4)/(5))
        d = dt.date.fromisoformat(filed)
        y = d.year if d.month >= 4 else d.year - 1
        ay = f"{y}-{(y + 1) % 100:02d}"
    else:
        ay = None
    div = re.search(r"Dividends?, Gross.*?1a\s+([\d,]+)", t) or re.search(r"^\s*\d? ?Dividend\s+([\d,]+)\s*$", t, re.M)
    fsi = re.search(r"(?is)schedule fsi\s*-?\s*details of income from outside india(.*?)schedule tr\s*-?\s*summary", t)
    num = lambda rx: (lambda m: int(m.group(1).replace(",", "")) if m else 0)(re.search(rx, fsi.group(1))) if fsi else None
    pans = Counter(m.group(0)[:10] for m in re.finditer(r"[A-Z]{5}\d{4}[A-Z](?=\d|\b)", t))
    form = re.search(r"\b(ITR-?\s?[1-4])\b", t)
    return dict(ay=ay, form=form.group(1).replace(" ", "").replace("-", "") if form else "", filed=filed,
                owner=mask(pans.most_common(1)[0][0]) if pans else "?",
                div=int(div.group(1).replace(",", "")) if div else None,
                fsi_os=num(r"iv\s+Other Sources\s+([\d,]+)"), fsi_cg=num(r"iii\s+Capital Gain\s+([\d,]+)"))


def analyze(files):
    """Per-FY verdicts from broker xlsx + ITR PDF/JSON + AIS PDF -> dict(years, rows, itrs, ais, owners, warnings)."""
    from collections import Counter
    itrs, ais, owners, warn = {}, {}, Counter(), []
    rows, xowners = load_dividends([f for f in files if f.lower().endswith(".xlsx")])
    foreign = defaultdict(float)
    for r in rows:
        foreign[r["fy"]] += r["inr"]
    for _, pan in xowners:
        owners[pan] += 1
    for f in files:
        low = f.lower()
        if low.endswith(".json"):
            if not open(f, "rb").read(1) == b"{":
                warn.append(f"skip {os.path.basename(f)}: encrypted JSON (AIS Utility format) - use the AIS PDF")
                continue
            x = itr_facts(f)
        elif low.endswith(".pdf"):
            t, _ = pdf_text(f)
            if t is None:
                warn.append(f"skip {os.path.basename(f)}: encrypted - use an unlocked copy")
                continue
            if "Annual Information Statement" in t and "Foreign Assets Information" not in t:
                fy = re.search(r"Tax Year\D{0,40}?(20\d\d-\d\d)", t) or re.search(r"Financial Year\D{0,40}?(20\d\d-\d\d)", t)
                if not fy:
                    warn.append(f"skip {os.path.basename(f)}: AIS financial year not found")
                    continue
                ais[fy.group(1)] = ais_dividends(t)[0]
                continue
            if not ("Acknowledgement Number" in t and re.search(r"ITR-?\s?[1-4]", t)):
                continue
            x = itr_facts(f)
        else:
            continue
        if not x.get("ay"):
            warn.append(f"skip {os.path.basename(f)}: assessment year not found")
            continue
        owners[x["owner"]] += 1
        fy = f"{int(x['ay'][:4]) - 1}-{x['ay'][2:4]}"
        if fy not in itrs or x["filed"] >= itrs[fy]["filed"]:  # keep the latest (revised) return per year
            itrs[fy] = x
    if len(owners) > 1:
        warn.append(f"!! documents belong to different PANs: {dict(owners)} - results mix people")
    out = []
    for fy in sorted(set(foreign) | set(itrs)):
        it = itrs.get(fy, {})
        if not it:  # e.g. current year, return not filed yet
            v, dec, und, why = "NO RETURN", 0, 0, "no ITR supplied for this year (not filed yet?)"
        else:
            v, dec, und, why = classify(rup(foreign.get(fy, 0)), it.get("div"), ais.get(fy), it.get("fsi_os"))
        if it.get("fsi_cg"):
            why += f"; FSI lists {it['fsi_cg']} under Capital Gain (check CG schedule)"
        out.append(dict(fy=fy, verdict=v, declared=dec, undeclared=und, foreign=rup(foreign.get(fy, 0)),
                        itr=f"{it.get('form', '-')} filed {it.get('filed', '-')}", reason=why))
    return dict(years=out, rows=rows, itrs=itrs, ais=ais, owners=dict(owners), warnings=warn)


def cmd_check(a):
    import json
    res = analyze(a.files)
    for w in res["warnings"]:
        print(w, file=sys.stderr)
    out = res["years"]
    if a.json:
        print(json.dumps(out, indent=2))
        return
    for o in out:
        amt = {"YES": f"₹{o['declared']}", "NO": f"₹{o['undeclared']} undeclared", "LIKELY NO": f"₹{o['undeclared']} undeclared?",
               "PARTIAL": f"₹{o['declared']} declared / ₹{o['undeclared']} undeclared"}.get(o["verdict"], "-")
        print(f"FY {o['fy']} | {o['verdict']:<9} | {amt:<32} | {o['itr']} | {o['reason']}")


# ---------------------------------------------------------------- statement
def build_statement(rows, fys, name, pan, out, itr_div=None, ais_div=None, note=None):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    ss = getSampleStyleSheet()
    H, B = ss["Heading2"], ss["BodyText"]
    S = B.clone("small", fontSize=8, leading=10)
    grid = TableStyle([("GRID", (0, 0), (-1, -1), 0.4, colors.grey),
                       ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e8e8e8")),
                       ("FONTSIZE", (0, 0), (-1, -1), 8), ("VALIGN", (0, 0), (-1, -1), "TOP")])

    def tbl(data, widths, bold_last=False, span_last=False):
        data = [[Paragraph(c, S) if isinstance(c, str) and len(c) > 45 else c for c in r] for r in data]
        t = Table(data, colWidths=[w * mm for w in widths], repeatRows=1)
        t.setStyle(grid)
        if bold_last:
            t.setStyle(TableStyle([("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold")]))
        if span_last:
            t.setStyle(TableStyle([("SPAN", (0, -1), (1, -1))]))
        return t

    sel = [r for r in rows if r["fy"] in fys]
    agg = {fy: [sum(r[k] for r in sel if r["fy"] == fy) for k in ("usd", "inr", "tax_inr")] for fy in fys}
    declared = {fy: rup(agg[fy][1]) for fy in fys}
    total = sum(declared.values())
    tax = total * 0.30
    payable = rup(total * 0.60)
    assert total > 0 and payable == rup(2 * tax), "payable must be 30% tax + equal amount"
    assert total <= 1_00_00_000, "Category 1 cap exceeded (Rs 1 crore) - scheme not available"

    el = [Paragraph("Statement of Computation of Undisclosed Foreign Income", ss["Title"]),
          Paragraph("Foreign Assets of Small Taxpayers Disclosure Scheme, 2026 (Finance Act 2026, Chapter IV) - Form 1, Annexure I1", B),
          Spacer(1, 4 * mm),
          tbl([["Declarant", name], ["PAN", pan],
               ["Residential status (each previous year)", "Resident (other than not ordinarily resident)"],
               ["Nature of declaration", "Undisclosed foreign income - s.133 Table Sl. No. 1 (Form 1 Part B, type 2)"],
               ["Source of income", "Cash dividends on US-listed shares/ETFs held in a foreign custodial (brokerage) account"]],
              [60, 110]),
          Spacer(1, 5 * mm), Paragraph("1. Summary of income declared", H),
          tbl([["Previous year", "Nature of income", "Country", "Gross (US$)", "Gross (INR)", "Amount declared (INR)"]]
              + [[fy, "Dividend", "United States of America", f"{agg[fy][0]:.2f}", f"{agg[fy][1]:.2f}", f"{declared[fy]:,}"] for fy in fys]
              + [["Total", "", "", "", "", f"{total:,}"]], [24, 24, 38, 22, 24, 38], bold_last=True),
          Spacer(1, 5 * mm), Paragraph("2. Amount payable (s.133 Table Sl. No. 1)", H),
          tbl([["Undisclosed foreign income", f"{total:,}"], ["Tax @ 30%", f"{tax:.2f}"],
               ["Additional amount (100% of tax)", f"{tax:.2f}"], ["Total payable (rounded)", f"{payable:,}"]],
              [110, 60], bold_last=True),
          Spacer(1, 5 * mm), Paragraph("3. Basis of computation", H)]
    basis = [
        "(a) Income is the gross dividend credited to the custodial account, before US withholding tax. No foreign tax credit or DTAA relief is claimed (CBDT FAQ Q87).",
        "(b) Each dividend is converted at the SBI telegraphic transfer buying rate on the last day of the month preceding the month of receipt (Rule 115, Income-tax Rules, 1962).",
        "(c) The previous year is the Indian financial year (1 April - 31 March) in which the dividend was received.",
    ]
    if itr_div and ais_div:
        pairs = "; ".join(f"FY {fy}: returned INR {itr_div[fy]:,} vs AIS Indian dividends INR {ais_div[fy]:,}"
                          for fy in fys if fy in itr_div and fy in ais_div)
        basis.append(f"(d) This income was not offered to tax in the returns for these years ({pairs}).")
    elif note:
        basis.append(f"(d) {note}")
    basis.append("(e) US tax withheld is shown in Annexure A for information only.")
    el += [Paragraph(p, B) for p in basis]
    el += [PageBreak(), Paragraph("Annexure A - Dividend-wise computation", H)]
    for fy in fys:
        data = [["Date received", "Company", "Gross (US$)", "SBI TT buy rate", "Gross (INR)", "US tax (INR)"]]
        data += [[r["date"], Paragraph(r["company"].title(), S), f"{r['usd']:.2f}", f"{r['rate']}", f"{r['inr']:.2f}", f"{r['tax_inr']:.2f}"]
                 for r in sel if r["fy"] == fy]
        data.append(["Total", "", f"{agg[fy][0]:.2f}", "", f"{agg[fy][1]:.2f}", f"{agg[fy][2]:.2f}"])
        el += [Paragraph(f"Previous year {fy}", ss["Heading3"]), tbl(data, [26, 58, 22, 26, 22, 22], True, True), Spacer(1, 4 * mm)]
    SimpleDocTemplate(out, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm, topMargin=15 * mm,
                      bottomMargin=15 * mm, title="FAST-DS 2026 - Computation Statement").build(el)
    return declared, total, payable


def parse_kv(items):
    return {k: int(v) for k, v in (x.split("=") for x in items or [])}


def cmd_statement(a):
    rows = [dict(r, usd=float(r["usd"]), inr=float(r["inr"]), tax_inr=float(r["tax_inr"])) for r in csv.DictReader(open(a.csv))]
    _, info = xlsx_header(a.report)  # name/PAN come from the report, never retyped
    declared, total, payable = build_statement(rows, a.fy, info["name"], info["pan"], a.out,
                                               parse_kv(a.itr_div), parse_kv(a.ais_div), a.note)
    print(f"declared {declared} total {total} payable {payable} -> {a.out}")


# ---------------------------------------------------------------- zip
def build_zip(out, items):
    import pypdf
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for i, (label, path) in enumerate(items, 1):
            r = pypdf.PdfReader(path)
            if r.is_encrypted:
                raise SystemExit(f"{path} is password-protected - ask for an unlocked copy")
            w = pypdf.PdfWriter(clone_from=r)  # rewrite fixes broken xref tables (Excel exports)
            b = io.BytesIO()
            w.write(b)
            z.writestr(f"{i:02d}_{label}.pdf", b.getvalue())
    size = os.path.getsize(out)
    report = []
    with zipfile.ZipFile(out) as z:
        assert z.testzip() is None
        for n in z.namelist():
            r = pypdf.PdfReader(io.BytesIO(z.read(n)))
            txt = "".join(p.extract_text() or "" for p in r.pages)
            report.append((n, len(r.pages), r.is_encrypted, len(txt) > 200))
    return size, report


def cmd_zip(a):
    items = [x.split("=", 1) for x in a.items]
    size, report = build_zip(a.out, items)
    for n, pages, enc, txt in report:
        print(f"  {n}: {pages} pages, encrypted={enc}, text={'yes' if txt else 'NO'}")
    print(f"{a.out}: {size / 1048576:.2f} MB ->", "OK" if size <= ZIP_LIMIT else "TOO LARGE (split or compress)")


# ---------------------------------------------------------------- selftest
def cmd_selftest(_a):
    import openpyxl
    tmp = tempfile.mkdtemp()
    x = os.path.join(tmp, "report.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "US Stocks"
    ws.append(["Client Name:", "Test Person"])
    ws.append(["Client PAN:", "ABCDE1234F"])
    ws.append(["Financial Year:", "2022-23"])
    ws.append(["Dividend (Categorised as Income from Other Sources)"])
    ws.append(["Name of the company", "Date Received", "Rate", "Amount"])
    ws.append(["APPLE INC.", "2022-05-12", 76, 0.07, 5.32, 0.01, 0.76, "Alpaca"])
    ws.append(["NIKE INC.", "2023-04-03", 81.72, 0.16, 13.08, 0.04, 3.27, "Alpaca"])
    ws.append(["Total", 0.23, 18.40, 0.05, 4.03])
    wb.save(x)
    rows, info = extract_dividends(x)
    assert [r["fy"] for r in rows] == ["2022-23", "2023-24"], rows
    assert info["pan"] == "ABCDE1234F" and mask(info["pan"]) == "ABCDE****F"
    pdf = os.path.join(tmp, "s.pdf")
    declared, total, payable = build_statement(rows, ["2022-23", "2023-24"], info["name"], info["pan"], pdf)
    assert declared == {"2022-23": 5, "2023-24": 13} and total == 18 and payable == 11, (declared, total, payable)
    size, report = build_zip(os.path.join(tmp, "p.zip"), [("Computation_Statement", pdf)])
    assert size < ZIP_LIMIT and report[0][0] == "01_Computation_Statement.pdf" and not report[0][2]
    txt = "SR\n1 SFT-015 Dividend income (SFT-015) TATA CONSULTANCY SERVICES LIMITED (X.AZ803) 1 1,368\n" \
          "2 TDS-194 Dividend received (Section 194) CESC LTD. (CALC00188G) 1 45\n" \
          "3 SFT-015 Dividend income (SFT-015) OIL AND NATURAL GAS CORPORATION LIMITED \n(X.AZ850)\n1 560\n"
    assert ais_dividends(txt)[0] == 1368 + 560 + 45
    assert fy_of("2024-03-31") == "2023-24" and fy_of("2024-04-01") == "2024-25"
    assert rup(4.5) == 5 and rup(232.8) == 233 and rup(56.4) == 56  # 0.50 rounds up, not to even
    # classify(): cases taken from real reconciliations
    assert classify(158, 3571, 3581)[:3] == ("NO", 0, 158)
    assert classify(845, 9960, 8384)[0] == "YES"
    assert classify(73, 12121, 12096)[:3] == ("PARTIAL", 25, 48)
    assert classify(594, 8884, None, fsi_os=594)[0] == "YES"
    assert classify(5, 4461, None)[0] == "LIKELY NO" and classify(0, 100, 100)[0] == "N/A"
    print("selftest OK", tmp)


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sp = p.add_subparsers(dest="cmd", required=True)
    s = sp.add_parser("scan"); s.add_argument("files", nargs="+"); s.set_defaults(fn=cmd_scan)
    s = sp.add_parser("dividends"); s.add_argument("files", nargs="+"); s.add_argument("--csv", required=True); s.set_defaults(fn=cmd_dividends)
    s = sp.add_parser("ais"); s.add_argument("files", nargs="+"); s.set_defaults(fn=cmd_ais)
    s = sp.add_parser("statement")
    s.add_argument("--csv", required=True); s.add_argument("--fy", nargs="+", required=True)
    s.add_argument("--report", required=True, help="broker xlsx to read declarant name/PAN from")
    s.add_argument("--out", required=True); s.add_argument("--itr-div", nargs="*"); s.add_argument("--ais-div", nargs="*")
    s.add_argument("--note", help="free-text basis (d) explaining why the income was not offered, when --itr-div/--ais-div don't fit")
    s.set_defaults(fn=cmd_statement)
    s = sp.add_parser("zip"); s.add_argument("--out", required=True); s.add_argument("items", nargs="+", help="LABEL=PATH, in order"); s.set_defaults(fn=cmd_zip)
    s = sp.add_parser("check", help="per FY: was the foreign dividend declared? YES/NO/PARTIAL + amount")
    s.add_argument("files", nargs="+", help="broker xlsx + ITR PDFs/JSONs + unlocked AIS PDFs, any order")
    s.add_argument("--json", action="store_true"); s.set_defaults(fn=cmd_check)
    s = sp.add_parser("selftest"); s.set_defaults(fn=cmd_selftest)
    a = p.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
