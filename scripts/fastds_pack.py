#!/usr/bin/env python3
"""FAST-DS 2026 Form 1 filing pack: scan documents, extract foreign dividends,
sum AIS dividends, build the computation statement PDF and the attachment ZIP.

Requires: openpyxl, pypdf, reportlab (install into a throwaway venv).

Subcommands
  scan       FILE...                         identify each file: kind, owner, masked PAN, period, encrypted, duplicates
  dividends  XLSX... --csv OUT.csv           extract US dividend rows (INDmoney US-stocks/consolidated, or Vested Summary xlsx), per broker
  ais        AIS.pdf...                      sum Indian dividends in unlocked AIS PDFs (SFT-015 + TDS-194 not already in SFT)
  check      FILES... [--json]               per FY: foreign dividend declared? YES/NO/PARTIAL + amount (broker xlsx + ITR PDF/JSON + AIS PDF)
  fa         ITR.pdf... [--json]             Schedule FA: foreign broker/custodial + bank accounts and holdings (account numbers masked)
  statement  --csv ROWS.csv --fy FY... --report XLSX --out OUT.pdf [--itr-div FY=N] [--ais-div FY=N]
  zip        --out OUT.zip LABEL=PATH...     rewrite PDFs cleanly, zip with numbered names, audit (<= 5 MB)
  selftest                                   synthetic end-to-end check
"""
import argparse
import csv
import datetime as dt
import functools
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
RATE_BASIS = {  # how each broker's report converts USD -> INR (shown in the statement's basis of computation)
    "INDmoney": "SBI telegraphic transfer buying rate on the last day of the preceding month (Rule 115, Income-tax Rules, 1962)",
    "Vested": "RBI reference rate on the last day of the preceding month (Vested uses RBI reference rates in place of SBI TT buying rates)",
}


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


def open_pdf(path):
    """PdfReader that also accepts the tax portal's ITR download, which wraps the PDF in a Java-serialized Object[]."""
    import pypdf
    b = open(path, "rb").read()
    if not b:
        raise ValueError("empty file (0 bytes) - download again, or use the ITR JSON")
    if b.startswith(b"\xac\xed\x00\x05") and b"%PDF" in b:
        b = b[b.index(b"%PDF"):]  # PDF is the last array element and runs to EOF; its xref offsets count from here
    return pypdf.PdfReader(io.BytesIO(b))


def pdf_text(path):
    """(text, pages), or (None, 0) if encrypted. Cached per file version: big ITRs take ~1s each and are read by scan, check and itr_facts."""
    st = os.stat(path)
    return _pdf_text(path, st.st_mtime_ns, st.st_size)


@functools.lru_cache(maxsize=64)
def _pdf_text(path, _mtime, _size):
    r = open_pdf(path)
    if r.is_encrypted:
        return None, 0
    return "\n".join(p.extract_text() or "" for p in r.pages), len(r.pages)


def load_xlsx(path):
    """openpyxl workbook; strips Vested's invalid <tabColor rgb="#3355FF\\t"/> that openpyxl rejects."""
    import openpyxl
    try:
        return openpyxl.load_workbook(path, data_only=True)
    except ValueError:
        zin, buf = zipfile.ZipFile(path), io.BytesIO()
        with zipfile.ZipFile(buf, "w") as z:
            for n in zin.namelist():
                d = zin.read(n)
                z.writestr(n, re.sub(rb"<tabColor[^>]*/>", b"", d) if n.startswith("xl/worksheets/") else d)
        return openpyxl.load_workbook(buf, data_only=True)


def xlsx_header(path):
    """(workbook, info) - info: sheets, broker, name, pan, period. INDmoney: top of first sheet; Vested: 'User Details' sheet."""
    wb = load_xlsx(path)
    vested = "User Details" in wb.sheetnames
    ws = wb["User Details"] if vested else wb.worksheets[0]
    info = {"sheets": wb.sheetnames, "broker": "Vested" if vested else "INDmoney"}
    for r in ws.iter_rows(min_row=1, max_row=8, values_only=True):
        v = [x for x in r if x not in (None, "")]
        if len(v) >= 2:
            k = str(v[0]).strip()
            if k.startswith("Client Name") or k == "Name":
                info["name"] = v[1]
            elif k.startswith("Client PAN") or k == "PAN":
                info["pan"] = v[1]
            elif k.startswith(("Financial Year", "Tax Year")):
                y = re.match(r"\d\d/\d\d/(20\d\d)\s*-", str(v[1]))  # Vested: "01/04/2024 - 31/03/2025"
                info["period"] = f"Financial Year {y.group(1)}-{(int(y.group(1)) + 1) % 100:02d}" if y else f"{k.rstrip(':')} {v[1]}"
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
            sh = info["sheets"]
            kind = ("broker-vested" if "Transaction History" in sh else
                    "broker-consolidated" if "LTCG" in sh else
                    "broker-us-stocks" if "US Stocks" in sh else "xlsx-other")
            row.update(kind=kind, broker=info["broker"] if kind.startswith("broker-") else "",
                       owner=info.get("name", "?"), pan=mask(info.get("pan", "?")), period=info.get("period", "?"))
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
def _vested_rows(wb):
    """Vested 'Transaction History': (dividends, other income incl. sales). Gross INR = USD received x Vested's rate (matches its Summary)."""
    rows, other, sec = [], [], None
    for r in wb["Transaction History"].iter_rows(values_only=True):
        c = list(r[:11]) + [None] * (11 - len(r[:11]))
        if c[0] in ("Dividends", "Interest Income", "SLIP Income") or str(c[0]).endswith("Gains (Losses)"):
            sec = c[0]
            continue
        if sec == "Dividends" and DATE_RE.match(str(c[1])):
            # Security, Dividend Date, per share, Received USD, Tax USD (negative), Net USD, rate, Net INR (after tax - not used)
            d, usd, tax, rate = str(c[1])[:10], float(c[3]), abs(float(c[4] or 0)), float(c[6])
            rows.append(dict(fy=fy_of(d), date=d, company=str(c[0]).strip(), rate=rate, usd=usd,
                             inr=usd * rate, tax_usd=tax, tax_inr=tax * rate, broker="Vested"))  # unrounded: totals match Vested's Summary
        elif sec in ("Interest Income", "SLIP Income") and DATE_RE.match(str(c[0])):
            usd, rate = float(c[1]), float(c[2] if sec == "Interest Income" else c[4])  # SLIP: date, USD, tax, net, rate, INR
            other.append(dict(fy=fy_of(str(c[0])), date=str(c[0])[:10], kind=sec.split()[0].title(), usd=usd,
                              inr=usd * rate, broker="Vested"))
        elif str(sec).endswith("Gains (Losses)") and DATE_RE.match(str(c[4])):
            # Security, qty, acquired, buy price, sold, sell price, proceeds USD, cost USD, gain USD (often blank), rate, gain INR (often blank)
            usd, rate = float(c[6]) - float(c[7]), float(c[9])
            other.append(dict(fy=fy_of(str(c[4])), date=str(c[4])[:10], kind="Capital gain", usd=usd, inr=usd * rate, broker="Vested",
                              company=str(c[0]).strip(), term=sec.split()[0], acquired=str(c[2])[:10], qty=float(c[1]),
                              proceeds=float(c[6]), cost=float(c[7]), rate=rate))
    return rows, other


def net_gain(sales):
    """One FY's taxable foreign capital gain (INR): short-term loss offsets any gain, long-term loss only long-term gain (s.70)."""
    st = sum(s["inr"] for s in sales if s["term"] == "Short")
    lt = sum(s["inr"] for s in sales if s["term"] == "Long")
    return max(0.0, st + max(lt, 0.0))


def extract_dividends(path):
    """Return (rows, info). Row = dict(fy,date,company,usd,rate,inr,tax_usd,tax_inr,broker).
    info["other_income"] = foreign interest/SLIP rows (Vested), not part of the dividend check."""
    wb, info = xlsx_header(path)
    info["other_income"] = []
    if "Transaction History" in wb.sheetnames:
        rows, info["other_income"] = _vested_rows(wb)
        return rows, info
    if "US Stocks" not in wb.sheetnames and "Dividend" not in wb.sheetnames:
        return [], info  # not a dividend report (e.g. Vested Form 67 / Schedule FA helper xlsx)
    sheet = "US Stocks" if "US Stocks" in wb.sheetnames else "Dividend"
    ws = wb[sheet]
    rows, in_sec, cg = [], False, None
    for r in ws.iter_rows(values_only=True):
        v = [x for x in r if x not in (None, "")]
        if not v:
            continue
        s = str(v[0])
        if s.startswith(("Short-term (", "Long-term (")):
            cg = s.split("-")[0]
            continue
        if cg and s == "Total":
            cg = None
            continue
        if cg and len(v) >= 17 and DATE_RE.match(str(v[1])) and DATE_RE.match(str(v[2])):
            # name, sold, bought, qty, sell/buy per unit, sell/buy total US$, 2 expenses US$, sell/buy rate, sell/buy INR,
            # 2 expenses INR, [long-term: indexed cost], taxable gain INR, broker - sale and purchase use their own months' rates
            gain = v[-2] if isinstance(v[-1], str) else v[-1]
            info["other_income"].append(dict(fy=fy_of(str(v[1])), date=str(v[1])[:10], kind="Capital gain", usd=float(v[6]) - float(v[7]),
                                             inr=float(gain), broker="INDmoney", company=str(v[0]).strip(), term=cg,
                                             acquired=str(v[2])[:10], qty=float(v[3]), proceeds=float(v[6]), cost=float(v[7]),
                                             rate=f"{v[10]}/{v[11]}"))
            continue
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
                             usd=float(v[3]), inr=float(v[4]), tax_usd=float(v[5]), tax_inr=float(v[6]), broker="INDmoney"))
    return rows, info


def _union(groups, key):
    """Merge rows from several files: a row repeated inside one file is real (two credits the same day) and is kept;
    the same row appearing again in another file (re-download, per-FY + consolidated) is dropped."""
    from collections import Counter
    keep, out = Counter(), []
    for rows in groups:
        seen = Counter()
        for r in rows:
            k = key(r)
            seen[k] += 1
            if seen[k] > keep[k]:
                keep[k] += 1
                out.append(r)
    return out


def load_dividends(files):
    """Broker xlsx files -> (dividend rows, {(name, masked PAN)}, other-income rows), deduped and date-sorted."""
    groups, owners, ogroups = [], set(), []
    for f in files:
        rows, info = extract_dividends(f)
        if info.get("pan"):
            owners.add((info.get("name"), mask(info.get("pan"))))
        groups.append(rows)
        ogroups.append(info["other_income"])
    # broker in key: two apps can pay the same cents on the same day
    rows = _union(groups, lambda r: (r["broker"], r["date"], r["company"], r["usd"], r["inr"]))
    other = _union(ogroups, lambda r: (r["broker"], r["date"], r["kind"], r["usd"], r["inr"]))
    return sorted(rows, key=lambda r: r["date"]), owners, sorted(other, key=lambda r: r["date"])


def rate_check(rows):
    """Rule 115 uses one rate per month (SBI TT buy on last day of previous month) -> {broker month: rates} where >1 rate."""
    month_rates = defaultdict(set)
    for r in rows:  # per broker: INDmoney (SBI TT) and Vested (RBI ref) legitimately differ in the same month
        month_rates[f"{r.get('broker', '')} {r['date'][:7]}".strip()].add(r["rate"])
    return {m: sorted(x) for m, x in month_rates.items() if len(x) > 1}


def cmd_dividends(a):
    rows, owners, other = load_dividends(a.files)
    if len(owners) > 1:
        print(f"!! files belong to different people: {owners} - stop and confirm", file=sys.stderr)
    with open(a.csv, "w", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=list(rows[0].keys()) if rows else ["fy"])
        w.writeheader()
        w.writerows(rows)
    by = defaultdict(lambda: [0, 0.0, 0.0, 0.0])
    for r in rows:
        b = by[(r["fy"], r["broker"])]
        b[0] += 1; b[1] += r["usd"]; b[2] += r["inr"]; b[3] += r["tax_inr"]
    for fy, broker in sorted(by):
        n, usd, inr, tax = by[(fy, broker)]
        print(f"FY {fy} {broker}: {n} dividends | US$ {usd:.2f} | INR {inr:.2f} (declare {rup(inr)}) | US tax INR {tax:.2f}")
    oth = defaultdict(float)
    for r in other:
        oth[(r["fy"], r["broker"], r["kind"])] += r["inr"]
    for (fy, broker, kind), inr in sorted(oth.items()):
        print(f"!! FY {fy} {broker}: foreign {kind.lower()} INR {inr:.2f} - not a dividend, not in this check; declare it too if it was not returned")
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
    if fsi_os:  # FSI is direct evidence of what was offered; beats the AIS arithmetic
        return "PARTIAL", fsi_os, foreign - fsi_os, f"Schedule FSI (Other Sources) shows {fsi_os:,} of foreign {foreign:,}"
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
    # AY 2022-23 and older print "Dividends Gross" (no comma)
    div = re.search(r"Dividends?,? Gross.*?1a\s+([\d,]+)", t) or re.search(r"^\s*\d? ?Dividend\s+([\d,]+)\s*$", t, re.M)
    fsi = re.search(r"(?is)schedule fsi\W+details of income from outside india(.*?)schedule tr\b", t)
    # one FSI block per country/TIN row, so sum them; ITR-3 numbers heads differently (v Other Sources, iv Capital Gains)
    num = lambda rx: sum(int(x.replace(",", "")) for x in re.findall(rx, fsi.group(1), re.M)) if fsi else None
    pans = Counter(m.group(0)[:10] for m in re.finditer(r"[A-Z]{5}\d{4}[A-Z](?=\d|\b)", t))
    form = re.search(r"\b(ITR-?\s?[1-4])\b", t)
    return dict(ay=ay, form=form.group(1).replace(" ", "").replace("-", "") if form else "", filed=filed,
                owner=mask(pans.most_common(1)[0][0]) if pans else "?",
                div=int(div.group(1).replace(",", "")) if div else None,
                fsi_os=num(r"^\s*[ivx]+\s+Other Sources\s+([\d,]+)"), fsi_cg=num(r"^\s*[ivx]+\s+Capital Gains?\s+([\d,]+)"))


def analyze(files):
    """Per-FY verdicts from broker xlsx + ITR PDF/JSON + AIS PDF -> dict(years, rows, itrs, ais, owners, warnings)."""
    from collections import Counter
    itrs, ais, owners, warn = {}, {}, Counter(), []
    rows, xowners, other = load_dividends([f for f in files if f.lower().endswith(".xlsx")])
    gains = [r for r in other if r["kind"] == "Capital gain"]
    other = [r for r in other if r["kind"] != "Capital gain"]
    foreign, by_broker, other_by = defaultdict(float), defaultdict(lambda: defaultdict(float)), defaultdict(lambda: defaultdict(float))
    for r in rows:
        foreign[r["fy"]] += r["inr"]
        by_broker[r["fy"]][r["broker"]] += r["inr"]
    for r in other:
        other_by[r["fy"]][f"{r['broker']} {r['kind'].lower()}"] += r["inr"]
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
            try:
                t, _ = pdf_text(f)
            except Exception as e:  # one broken download must not sink the whole check
                warn.append(f"skip {os.path.basename(f)}: unreadable PDF ({e})")
                continue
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
    for fy in sorted(set(foreign) | set(itrs) | set(other_by) | {g["fy"] for g in gains}):
        it = itrs.get(fy, {})
        gain = rup(net_gain([g for g in gains if g["fy"] == fy]))
        if not it:  # e.g. current year, return not filed yet
            v, dec, und, why = "NO RETURN", 0, 0, "no ITR supplied for this year (not filed yet?)"
        else:
            v, dec, und, why = classify(rup(foreign.get(fy, 0)), it.get("div"), ais.get(fy), it.get("fsi_os"))
        div_v, div_dec, gain_und = v, dec, False
        if gain and it:
            # shortcut: only Schedule FSI counts as proof; a foreign gain returned in Schedule CG without FSI shows as undeclared - untick it then
            cg = min(it.get("fsi_cg") or 0, gain)
            why += f"; foreign capital gain {gain:,} vs Schedule FSI Capital Gain {it.get('fsi_cg') or 0:,}"
            dec += cg
            if cg < gain:
                gain_und, und = True, und + gain - cg
                v = "NO" if v in ("N/A", "NO") and not cg else v if v in ("LIKELY NO", "PARTIAL") else "PARTIAL"
        elif it.get("fsi_cg"):
            why += f"; FSI lists {it['fsi_cg']} under Capital Gain (check CG schedule)"
        oth = rup(sum(other_by[fy].values()))
        oth_und = bool(oth and it) and (it.get("fsi_os") or 0) < rup(foreign.get(fy, 0)) + oth  # FSI must cover dividends + interest
        if oth_und:
            und += oth
            why += f"; foreign interest/securities lending {oth:,} not in Schedule FSI"
            v = "NO" if v == "N/A" else "PARTIAL" if v == "YES" else v
        out.append(dict(fy=fy, verdict=v, declared=dec, undeclared=und, foreign=rup(foreign.get(fy, 0)),
                        by_broker={b: round(x, 2) for b, x in sorted(by_broker[fy].items())},
                        other_income={k: round(x, 2) for k, x in sorted(other_by[fy].items()) if x},
                        gain=gain, gain_undeclared=gain_und, div_verdict=div_v, div_offered=div_dec, other_undeclared=oth_und,
                        itr=f"{it.get('form', '-')} filed {it.get('filed', '-')}", reason=why))
    return dict(years=out, rows=rows, gains=gains, other=other, itrs=itrs, ais=ais, owners=dict(owners), warnings=warn)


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
        split = ", ".join(f"{b} {x:.2f}" for b, x in {**o["by_broker"], **o["other_income"]}.items())
        print(f"FY {o['fy']} | {o['verdict']:<9} | {amt:<32} | {o['itr']} | {o['reason']}" + (f" | {split}" if split else ""))


# ---------------------------------------------------------------- fa (Schedule FA: foreign brokers/banks/holdings in an ITR)
FA_HEADS = [("bank", "Details of Foreign Depository Accounts"), ("custodial", "Details of Foreign Custodial Accounts"),
            ("equity", "Details of Foreign Equity and Debt Interest"), (None, "Details of Foreign Cash Value Insurance")]
ACCT_ROW = re.compile(r"^(\S+)\s+(.+?)\s+(BENEFICIAL\s*_?\s*OWNER|BENEFICIARY|OWNER)\s+(\d{2}/\d{2}/\d{4})\s+([\d,]+)\s+([\d,]+)\s*(.*)$", re.I)
HOLD_ROW = re.compile(r"^(.*?)\s*([A-Za-z]+)\s+(\d{2}/\d{2}/\d{4})\s+([\d,]+(?:\s+[\d,]+)*)\s*$")
NAME_END = re.compile(r"(?i)(\b(llc|inc\.?|ltd\.?|limited|corp\.?|corporation|plc|n\.v\.|s\.a\.|ag|co\.|class [a-c]|etf|bank)|\))\s*$")
# shortcut: country lines are taken while upper-case; known names stop early so all-caps entity names aren't eaten - extend if a country is misread
COUNTRIES = {"UNITED STATES OF AMERICA", "UNITED KINGDOM", "SINGAPORE", "IRELAND", "CANADA", "NETHERLANDS", "GERMANY",
             "UNITED ARAB EMIRATES", "AUSTRALIA", "HONG KONG", "JAPAN", "SWITZERLAND", "LUXEMBOURG", "FRANCE", "CHINA", "TAIWAN"}
_amt = lambda s: int(s.replace(",", ""))
_iso = lambda d: f"{d[6:]}-{d[3:5]}-{d[:2]}"


def mask_acct(a):
    """Account numbers never leave the tool in full."""
    return "…" + a[-4:] if len(a) > 4 else "…"


def _fa_rows(lines):
    """Split a Schedule FA table into row blocks. A row starts with its serial 'k' followed by a '<code>-<COUNTRY>' line."""
    rows, k = [], 1
    for i, l in enumerate(lines):
        if l == str(k) and i + 1 < len(lines) and re.match(r"^\d+-[A-Z]", lines[i + 1]):
            rows.append([])
            k += 1
        elif rows:
            rows[-1].append(l)
    return rows


def _join(lines):
    """Join PDF-wrapped cell lines; a line starting lower-case continues the previous word ("Amazon.co" + "m Inc.")."""
    s = ""
    for l in lines:
        s += l if s and re.match(r"[a-z](?![A-Z])", l) and not s.endswith((" ", ",", "&", "-")) else f" {l}"
    s = re.sub(r"(\w)- (\w)", r"\1-\2", re.sub(r"\s+,", ",", s))  # "Novo- Nordisk"
    return re.sub(r"\(([^)]*)\)", lambda m: f"({m.group(1).replace(' ', '')})", s).strip()  # "(GOO GL)" ticker wraps


def _fa_name(block):
    """(country, institution/entity name) from the lines before the row's anchor line. Names wrap; the address follows."""
    i, country = 0, ""
    while i < len(block) and not re.search(r"[a-z]", block[i]) and re.sub(r"^\d+-", "", country) not in COUNTRIES:
        country = f"{country} {block[i]}".strip()
        i += 1
    name, word = [], lambda l: re.sub(r"\W", "", l.split()[0]).lower()
    for l in block[i:]:
        address = l[:1].isdigit() or re.match(r"(?i)(one|two|three|p\.?o\.? box)\b", l) or (name and word(l) == word(name[0]))
        if name and address and not name[-1].endswith(("&", "-", ",")):  # address starts: street number, or name repeated
            break
        name.append(l)
        if NAME_END.search(l) or len(name) == 5:
            break
    return re.sub(r"^\d+-", "", country), _join(name)


def schedule_fa(t):
    """Schedule FA of an ITR PDF's text -> dict(cy, bank, custodial, equity), or None if the ITR has no Schedule FA.
    bank/custodial rows: country, institution, account, status, opened, peak, closing, nature, amount (INR).
    equity rows: country, entity, nature, acquired, initial, peak, closing, other (paid/credited and/or sale proceeds -
    blank cells vanish from PDF text, so a single extra value can be either)."""
    # ITR templates vary heading case ("Debt Interest"/"Debt interest") and the PDF text sometimes drops spaces
    pos = {k: m.start() if (m := re.search(r"\s*".join(map(re.escape, h.split())), t, re.I)) else -1 for k, h in FA_HEADS}
    if pos["custodial"] < 0:
        return None
    cy = re.search(r"Details of Foreign Custodial Accounts.*?31st December,?\s*(20\d\d)", t, re.S)
    out = dict(cy=int(cy.group(1)) if cy else None, bank=[], custodial=[], equity=[])
    for k, _ in FA_HEADS[:3]:
        if pos[k] < 0:
            continue
        end = min([p for p in pos.values() if p > pos[k]] or [len(t)])
        end = t.rfind("\n", 0, end) + 1 or end  # cut at the next heading's line start, else its "A3" label leaks into the last row
        lines = [l.strip() for l in t[pos[k]:end].splitlines() if l.strip()
                 and not l.startswith(("Acknowledgement Number", "*If the return is verified", "return (Notification"))]
        for block in _fa_rows(lines):
            rx = HOLD_ROW if k == "equity" else ACCT_ROW
            j = next((n for n, l in enumerate(block) if rx.match(l)), None)
            if j is None:
                continue
            m = rx.match(block[j])
            country, name = _fa_name(block[:j])
            if k == "equity":
                nums = [_amt(x) for x in m.group(4).split()]
                out[k].append(dict(country=country, entity=name, nature=m.group(2), acquired=_iso(m.group(3)),
                                   initial=nums[0], peak=nums[1] if len(nums) > 1 else None,
                                   closing=nums[2] if len(nums) > 2 else None, other=nums[3:]))
            else:
                tail = _join([m.group(7)] + block[j + 1:])
                amt = re.search(r"([\d,]+)\s*$", tail)
                nature = re.sub(r"\s+", " ", tail[:amt.start()] if amt else tail).strip()
                out[k].append(dict(country=country, institution=name, account=re.sub(r"\s+", "", m.group(2)),
                                   status=re.sub(r"[\s_]+", " ", m.group(3)).upper(), opened=_iso(m.group(4)),
                                   peak=_amt(m.group(5)), closing=_amt(m.group(6)),
                                   nature="" if nature.lower().startswith("no amount") else nature,
                                   amount=_amt(amt.group(1)) if amt else 0))
    return out


def fa_report(files, warn=None):
    """Schedule FA of each ITR PDF -> [dict(file, form, ay, owner, fa)], account numbers masked. Unreadable files go to warn."""
    res = []
    for f in files:
        try:
            t, _ = pdf_text(f)
        except Exception as e:  # e.g. the portal's 0-byte downloads: report and carry on
            (warn if warn is not None else []).append(f"{os.path.basename(f)}: unreadable ({e})")
            continue
        if t is None:
            (warn if warn is not None else []).append(f"{os.path.basename(f)}: encrypted - use an unlocked copy")
            continue
        x, fa = itr_facts(f), schedule_fa(t)
        if fa:
            for r in fa["bank"] + fa["custodial"]:
                r["account"] = mask_acct(r["account"])
        res.append(dict(file=os.path.basename(f), form=x["form"], ay=x["ay"], owner=x["owner"], fa=fa))
    return res


def cmd_fa(a):
    import json
    from collections import Counter
    warn = []
    res = fa_report(a.files, warn)
    for w in warn:
        print(w, file=sys.stderr)
    if a.json:
        print(json.dumps(res, indent=2, ensure_ascii=False))
        return
    for r in res:
        fa = r["fa"]
        print(f"{r['file']} | {r['form']} AY {r['ay']} | {r['owner']} | "
              + (f"Schedule FA, calendar year {fa['cy']}" if fa else "no Schedule FA (ITR-1/4, or not filled)"))
        if not fa:
            continue
        for k, label in (("custodial", "Broker/custodial accounts (A2)"), ("bank", "Bank accounts (A1)")):
            print(f"  {label}: {len(fa[k])}")
            for c in fa[k]:
                print(f"    {c['institution']} [{c['country']}] acct {c['account']} opened {c['opened']} | peak ₹{c['peak']:,} "
                      f"closing ₹{c['closing']:,} | paid/credited: {c['nature'] or 'none'} ₹{c['amount']:,}")
        n = Counter(e["entity"] for e in fa["equity"])
        print(f"  Holdings (A3): {len(fa['equity'])} lots in {len(n)} entities, initial ₹{sum(e['initial'] for e in fa['equity']):,}, "
              f"closing ₹{sum(e['closing'] or 0 for e in fa['equity']):,}")
        if n:
            print("    " + ", ".join(f"{e} ×{c}" if c > 1 else e for e, c in n.items()))


# ---------------------------------------------------------------- statement
def build_statement(rows, fys, name, pan, out, itr_div=None, ais_div=None, note=None, gains=(), offered=None, other=()):
    """rows = dividend rows, gains = sale rows (kind 'Capital gain'), other = interest/SLIP rows; only years in fys are used.
    offered = {fy: INR of that year's foreign dividends already returned in the ITR}; only the balance is declared.
    Returns ({fy: amount declared}, total, payable)."""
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

    sel = [dict(r, broker=r.get("broker") or "INDmoney") for r in rows if r["fy"] in fys]  # old CSVs have no broker column
    gsel = [g for g in gains if g["fy"] in fys]
    osel = [o for o in other if o["fy"] in fys]
    brokers = sorted({r["broker"] for r in sel} | {g["broker"] for g in gsel} | {o["broker"] for o in osel})
    agg = {fy: [sum(r[k] for r in sel if r["fy"] == fy) for k in ("usd", "inr", "tax_inr")] for fy in fys}
    gain = {fy: rup(net_gain([g for g in gsel if g["fy"] == fy])) for fy in fys}
    intr = {fy: rup(sum(o["inr"] for o in osel if o["fy"] == fy)) for fy in fys}
    offered = {fy: min((offered or {}).get(fy, 0), rup(agg[fy][1])) for fy in fys}
    div = {fy: rup(agg[fy][1]) - offered[fy] for fy in fys}
    declared = {fy: div[fy] + gain[fy] + intr[fy] for fy in fys}
    total = sum(declared.values())
    tax = total * 0.30
    payable = rup(total * 0.60)
    assert total > 0 and payable == rup(2 * tax), "payable must be 30% tax + equal amount"
    assert total <= 1_00_00_000, "Category 1 cap exceeded (Rs 1 crore) - scheme not available"
    summary = []
    for fy in fys:
        if div[fy]:
            summary.append([fy, "Dividend", "United States of America", f"{agg[fy][0]:.2f}", f"{agg[fy][1]:.2f}", f"{rup(agg[fy][1]):,}"])
        if div[fy] and offered[fy]:
            summary.append([fy, "Less: in ITR", "Schedule FSI", "", "", f"-{offered[fy]:,}"])
        if gain[fy]:
            g = [x for x in gsel if x["fy"] == fy]
            summary.append([fy, "Capital gain", "United States of America", f"{sum(x['usd'] for x in g):.2f}",
                            f"{sum(x['inr'] for x in g):.2f}", f"{gain[fy]:,}"])
        if intr[fy]:
            o = [x for x in osel if x["fy"] == fy]
            summary.append([fy, "Interest", "United States of America", f"{sum(x['usd'] for x in o):.2f}",
                            f"{sum(x['inr'] for x in o):.2f}", f"{intr[fy]:,}"])
    source = ", ".join(k for k, on in (("cash dividends on", sel), ("gains on sale of", gsel)) if on)
    source = (source + " US-listed shares/ETFs" if source else "") + (" and " if source and osel else "") + \
        ("interest on uninvested cash and securities lending income" if osel else "")

    el = [Paragraph("Statement of Computation of Undisclosed Foreign Income", ss["Title"]),
          Paragraph("Foreign Assets of Small Taxpayers Disclosure Scheme, 2026 (Finance Act 2026, Chapter IV) - Form 1, Annexure I1", B),
          Spacer(1, 4 * mm),
          tbl([["Declarant", name], ["PAN", pan],
               ["Residential status (each previous year)", "Resident (other than not ordinarily resident)"],
               ["Nature of declaration", "Undisclosed foreign income - s.133 Table Sl. No. 1 (Form 1 Part B, type 2)"],
               ["Source of income", source[0].upper() + source[1:] + " - foreign custodial (brokerage) account(s) via " + ", ".join(brokers)]],
              [60, 110]),
          Spacer(1, 5 * mm), Paragraph("1. Summary of income declared", H),
          tbl([["Previous year", "Nature of income", "Country", "Gross (US$)", "Gross (INR)", "Amount declared (INR)"]]
              + summary + [["Total", "", "", "", "", f"{total:,}"]], [24, 24, 38, 22, 24, 38], bold_last=True)]
    if len({r["broker"] for r in sel}) > 1:
        split = [[fy, b, f"{sum(r['usd'] for r in sel if (r['fy'], r['broker']) == (fy, b)):.2f}",
                  f"{sum(r['inr'] for r in sel if (r['fy'], r['broker']) == (fy, b)):.2f}"]
                 for fy in fys for b in brokers if any((r["fy"], r["broker"]) == (fy, b) for r in sel)]
        el += [Spacer(1, 3 * mm), Paragraph("Split by broker", ss["Heading3"]),
               tbl([["Previous year", "Broker", "Gross (US$)", "Gross (INR)"]] + split, [30, 60, 40, 40])]
    el += [Spacer(1, 5 * mm), Paragraph("2. Amount payable (s.133 Table Sl. No. 1)", H),
           tbl([["Undisclosed foreign income", f"{total:,}"], ["Tax @ 30%", f"{tax:.2f}"],
                ["Additional amount (100% of tax)", f"{tax:.2f}"], ["Total payable (rounded)", f"{payable:,}"]],
               [110, 60], bold_last=True),
           Spacer(1, 5 * mm), Paragraph("3. Basis of computation", H)]
    rate_basis = "; ".join(f"{b}: {RATE_BASIS.get(b, 'rate applied in the broker report')}" for b in brokers)
    basis = [
        "(a) Income is the gross dividend credited to the custodial account, before US withholding tax. No foreign tax credit or DTAA relief is claimed (CBDT FAQ Q87).",
        "(b) Each dividend is converted at the SBI telegraphic transfer buying rate on the last day of the month preceding the month of receipt (Rule 115, Income-tax Rules, 1962)."
        if brokers == ["INDmoney"] else f"(b) Each dividend is converted at the rate applied in the broker's tax report - {rate_basis}.",
        "(c) The previous year is the Indian financial year (1 April - 31 March) in which the dividend was received.",
    ]
    if itr_div and ais_div:
        pairs = "; ".join(f"FY {fy}: returned INR {itr_div[fy]:,} vs AIS Indian dividends INR {ais_div[fy]:,}"
                          for fy in fys if fy in itr_div and fy in ais_div)
        basis.append(f"(d) This income was not offered to tax in the returns for these years ({pairs}).")
    elif note:
        basis.append(f"(d) {note}")
    basis.append("(e) US tax withheld is shown in Annexure A for information only.")
    if gsel:
        basis.append("(f) Capital gain = sale proceeds less cost basis for each lot, converted as in the broker's tax report (Annexure B: Vested "
                     "converts the US$ gain at one rate for the month of sale; INDmoney converts proceeds and cost at the rates for the months of "
                     "sale and purchase). Within a year, short-term losses are set off against gains and long-term losses only against "
                     "long-term gains (s.70). The gain is not shown under Capital Gain in Schedule FSI of the return for that year.")
    part = [f"FY {fy}: INR {offered[fy]:,} of INR {rup(agg[fy][1]):,}" for fy in fys if div[fy] and offered[fy]]
    if part:
        basis.append(f"(g) Part of the year's foreign dividends was already offered to tax in the return (Schedule FSI, Other Sources) - "
                     f"{'; '.join(part)}. Only the balance is declared here.")
    if osel:
        basis.append("(h) Interest = interest on uninvested cash and securities lending (SLIP) income credited by the broker, at the rate in its "
                     "tax report (Annexure C). It is not shown in Schedule FSI of the return for that year.")
    el += [Paragraph(p, B) for p in basis]
    if any(div.values()):
        el += [PageBreak(), Paragraph("Annexure A - Dividend-wise computation", H)]
    for fy in (fy for fy in fys if div[fy]):  # short names are tickers (Vested): keep them upper-case
        data = [["Date received", "Company", "Broker", "Gross (US$)", "Rate (INR/US$)", "Gross (INR)", "US tax (INR)"]]
        data += [[r["date"], Paragraph(r["company"] if len(r["company"]) <= 5 else r["company"].title(), S), r["broker"], f"{r['usd']:.2f}", f"{r['rate']}", f"{r['inr']:.2f}", f"{r['tax_inr']:.2f}"]
                 for r in sel if r["fy"] == fy]
        data.append(["Total", "", "", f"{agg[fy][0]:.2f}", "", f"{agg[fy][1]:.2f}", f"{agg[fy][2]:.2f}"])
        el += [Paragraph(f"Previous year {fy}", ss["Heading3"]), tbl(data, [22, 46, 20, 20, 24, 22, 22], True, True), Spacer(1, 4 * mm)]
    if gsel:
        el += [PageBreak(), Paragraph("Annexure B - Sale-wise capital gain computation", H)]
    for fy in (fy for fy in fys if any(g["fy"] == fy for g in gsel)):
        g = [x for x in gsel if x["fy"] == fy]
        data = [["Sold", "Security", "Bought", "Term", "Qty", "Proceeds $", "Cost $", "Gain $", "Rate", "Gain (INR)"]]
        data += [[x["date"], Paragraph(x["company"], S), x["acquired"], x["term"], f"{x['qty']:g}", f"{x['proceeds']:.2f}", f"{x['cost']:.2f}",
                  f"{x['usd']:.2f}", f"{x['rate']}", f"{x['inr']:.2f}"] for x in g]
        data.append(["Taxable gain", "", "", "", "", "", "", "", "", f"{gain[fy]:,}"])
        el += [Paragraph(f"Previous year {fy}", ss["Heading3"]), tbl(data, [17, 20, 17, 10, 15, 17, 15, 14, 24, 21], True, True),
               Spacer(1, 4 * mm)]
    if osel:
        el += [PageBreak(), Paragraph("Annexure C - Interest and securities lending income", H)]
    for fy in (fy for fy in fys if intr[fy]):
        o = [x for x in osel if x["fy"] == fy]
        data = [["Date credited", "Nature", "Broker", "US$", "INR"]]
        data += [[x["date"], "Securities lending" if x["kind"] == "Slip" else x["kind"], x["broker"], f"{x['usd']:.2f}", f"{x['inr']:.2f}"] for x in o]
        data.append(["Total", "", "", f"{sum(x['usd'] for x in o):.2f}", f"{sum(x['inr'] for x in o):.2f}"])
        el += [Paragraph(f"Previous year {fy}", ss["Heading3"]), tbl(data, [30, 40, 30, 35, 35], True, True), Spacer(1, 4 * mm)]
    SimpleDocTemplate(out, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm, topMargin=15 * mm,
                      bottomMargin=15 * mm, title="FAST-DS 2026 - Computation Statement").build(el)
    return declared, total, payable


def parse_kv(items):
    return {k: int(v) for k, v in (x.split("=") for x in items or [])}


def cmd_statement(a):
    rows = [dict(r, usd=float(r["usd"]), inr=float(r["inr"]), tax_inr=float(r["tax_inr"])) for r in csv.DictReader(open(a.csv))]
    _, info = xlsx_header(a.report)  # name/PAN come from the report, never retyped
    gains = [r for r in load_dividends(a.gains)[2] if r["kind"] == "Capital gain"]
    other = [r for r in load_dividends(a.interest)[2] if r["kind"] != "Capital gain"]
    declared, total, payable = build_statement(rows, a.fy, info["name"], info["pan"], a.out,
                                               parse_kv(a.itr_div), parse_kv(a.ais_div), a.note, gains, parse_kv(a.offered), other)
    print(f"declared {declared} total {total} payable {payable} -> {a.out}")


# ---------------------------------------------------------------- zip
def build_zip(out, items):
    import pypdf
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for i, (label, path) in enumerate(items, 1):
            r = open_pdf(path)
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
    ws.append(["Short-term (Categorised as Income from Capital Gains)"])
    ws.append(["Name of Stock", "Sell date", "Purchase date", "Qty sold"])
    ws.append(["TWITTER INC.", "2022-10-31", "2022-04-25", 0.494462025, 54.2, 50.56, 26.8, 25, 0, 0, 81.22, 75.32, 2176.68, 1883, 0, 0, 293.68, "Alpaca"])
    ws.append(["Total", 26.8, 25, 0, 0, 2176.68, 1883, 0, 0, 293.68])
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
    wrapped = os.path.join(tmp, "Form_pdf_x.pdf")  # tax-portal ITR download: Java-serialized Object[] around the PDF
    open(wrapped, "wb").write(b"\xac\xed\x00\x05ur\x00\x13[Ljava.lang.Object;" + b"\x00" * 200 + open(pdf, "rb").read())
    assert "Computation" in pdf_text(wrapped)[0]
    # Vested: User Details sheet, gross = received USD x rate, tax negative, invalid tabColor that openpyxl rejects
    v = os.path.join(tmp, "vested.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Transaction History"
    ws.sheet_properties.tabColor = "FF3355FF"
    hdr = ["Security", "Quantity Sold", "Date Acquired", "Buying Price (USD)", "Date Sold", "Selling Price (USD)", "Proceeds (USD)",
           "Cost Basis (USD)", "Gains/Losses (USD)", "USD-INR Conversion Rate", "Gains/Losses (INR)"]
    for r in [["Short Term Gains (Losses)"], hdr, ["NTNX", 7, "2023-04-29", 20.71, "2024-08-27", 36.57, "255.99", "144.97", None, 74.3871, None],
              ["Long Term Gains (Losses)"], hdr, ["AAPL", 1, "2020-01-01", 300, "2024-09-02", 200, "200.00", "300.00", None, 80.0, None],
              ["Dividends"], ["Security", "Dividend Date", "Per Share", "Received", "Tax", "Net", "Rate", "Net INR"],
              ["META", "2024-06-27", 0.5, 0.08, -0.02, 0.06, 83.2988, "5.00"],
              ["NIKE INC.", "2023-04-03", 0.4, 0.16, -0.04, 0.12, 82.0, "9.84"],  # same company/date as INDmoney row: must not dedupe
              ["Interest Income"], ["Interest Paid Date", "USD", "Rate", "INR"], ["2024-04-02", 0.01, 83.3739, "0.83"],
              ["2024-04-02", 0.01, 83.3739, "0.83"]]:  # two real credits on one day: both must survive dedupe
        ws.append(r)
    u = wb.create_sheet("User Details")
    for r in [["User Details"], ["Financial Year", "01/04/2024 - 31/03/2025"], ["Name", "Test Person"], ["PAN", "ABCDE1234F"]]:
        u.append(r)
    wb.save(v)
    zin, buf = zipfile.ZipFile(v), io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for n in zin.namelist():
            z.writestr(n, zin.read(n).replace(b'rgb="FF3355FF"', b'rgb="#3355FF\t"'))
    open(v, "wb").write(buf.getvalue())
    vrows, vinfo = extract_dividends(v)
    assert vinfo["broker"] == "Vested" and vinfo["pan"] == "ABCDE1234F" and vinfo["period"] == "Financial Year 2024-25", vinfo
    assert abs(vrows[0]["inr"] - 0.08 * 83.2988) < 1e-9 and vrows[0]["tax_usd"] == 0.02 and vrows[0]["broker"] == "Vested", vrows
    assert vinfo["other_income"][2]["kind"] == "Interest" and vinfo["other_income"][2]["fy"] == "2024-25"
    sales = vinfo["other_income"][:2]  # ST gain 111.02 x 74.3871 = 8258.36; LT loss -8000 can't offset ST gain
    assert [s["kind"] for s in sales] == ["Capital gain"] * 2 and rup(net_gain(sales)) == 8258, sales
    assert net_gain([dict(term="Short", inr=-50), dict(term="Long", inr=80)]) == 30 and net_gain([dict(term="Short", inr=-5)]) == 0
    allrows, owners, other = load_dividends([x, v, v])  # v twice: re-download must not double, same-day repeats must stay
    assert len(allrows) == 4 and len(owners) == 1 and len(other) == 5, (allrows, owners, other)
    assert rate_check(allrows) == {}  # INDmoney and Vested rates in the same month are not a Rule 115 problem
    res = analyze([x, v])
    y = {o["fy"]: o for o in res["years"]}
    assert y["2023-24"]["by_broker"] == {"INDmoney": 13.08, "Vested": 13.12} and y["2024-25"]["other_income"] == {"Vested interest": 1.67}, y
    assert y["2024-25"]["gain"] == 8258 and len(res["gains"]) == 3 and y["2022-23"]["gain"] == 294, y["2022-23"]
    declared, _, _ = build_statement(allrows, ["2023-24", "2024-25"], "Test Person", "ABCDE1234F", pdf, gains=res["gains"])
    assert declared == {"2023-24": 26, "2024-25": 7 + 8258}, declared  # META 0.08 x 83.2988 = 6.66
    st = pdf_text(pdf)[0]
    assert "Split by broker" in st and "RBI reference rate" in st and "Annexure B" in st, st[:400]
    declared, total, _ = build_statement(allrows, ["2023-24"], "Test Person", "ABCDE1234F", pdf, offered={"2023-24": 20})
    assert declared == {"2023-24": 6} and total == 6 and "Only the balance" in pdf_text(pdf)[0], declared  # 26 - 20 already in ITR
    # INDmoney sale (taxable gain as INDmoney computed it) + Vested interest 2 x 0.83
    declared, _, _ = build_statement(allrows, ["2022-23", "2024-25"], "Test Person", "ABCDE1234F", pdf, gains=res["gains"], other=res["other"])
    assert declared == {"2022-23": 5 + 294, "2024-25": 7 + 8258 + 2} and "Annexure C" in pdf_text(pdf)[0], declared
    # schedule_fa(): layout of real ITR-2 PDF text (wrapped names/accounts, page-footer noise, trailing nature lines)
    fa = schedule_fa("\n".join([
        "A1 Details of Foreign Depository Accounts held ... 31st December, 2025", "1 2 3",
        "A2", "Details of Foreign Custodial Accounts held ... 31st December, 2025", "1 2 3 4",
        "1", "2-UNITED", "STATES OF", "AMERICA", "DriveWealth", ", LLC", "15", "Exchange", "Place, NJ",
        "07302 ZZZZ00012 3 BENEFICIAL _OWNER 24/03/2025 1,23,335 5,424 Interest 60",
        "2", "2-UNITED", "STATES OF", "AMERICA", "E-trade", "200 Hudson", "Acknowledgement Number : 1 Date of Filing : 30-Jul-2026*",
        "07311 120- 1999-204 BENEFICIAL _OWNER 24/09/2021 3,19,829 0", "No Amount", "paid/credite", "d", "0",
        "A3 Details of Foreign Equity and Debt interest held ... 31st December, 2025",
        "1", "2-UNITED", "STATES OF", "AMERICA", "Amazon.co", "m Inc.", "410 Terry", "98109 Company 08/04/2025 4,242 6,153 5,674",
        "2", "2-UNITED", "STATES OF", "AMERICA", "SERVICENO", "W INC.", "2225 Lawson", "95054 Company 03/11/2025 4,397 4,477 3,808",
        "3", "2-UNITED", "STATES OF", "AMERICA", "Johnson &", "Johnson", "One Johnson & Johnson Plaza", "08933 Company 08/04/2025 1,697 2,494 2,425 44",
        "A4 Details of Foreign Cash Value Insurance Contract"]))
    assert fa["cy"] == 2025 and fa["bank"] == [], fa
    c = fa["custodial"]
    assert [x["institution"] for x in c] == ["DriveWealth, LLC", "E-trade"] and c[0]["account"] == "ZZZZ000123", c
    assert (c[0]["nature"], c[0]["amount"], c[0]["peak"], c[0]["opened"]) == ("Interest", 60, 123335, "2025-03-24"), c[0]
    assert (c[1]["account"], c[1]["nature"], c[1]["amount"], c[1]["closing"]) == ("120-1999-204", "", 0, 0), c[1]
    assert [e["entity"] for e in fa["equity"]] == ["Amazon.com Inc.", "SERVICENO W INC.", "Johnson & Johnson"], fa["equity"]
    assert fa["equity"][2]["other"] == [44] and fa["equity"][0]["country"] == "UNITED STATES OF AMERICA"
    assert mask_acct("ZZZZ000123") == "…0123" and schedule_fa("no schedule here") is None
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
    assert classify(4692, 24628, 21025, fsi_os=3793)[:3] == ("PARTIAL", 3793, 899)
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
    s.add_argument("--gains", nargs="*", default=[], help="broker xlsx whose sales (in --fy years) are declared as capital gain")
    s.add_argument("--interest", nargs="*", default=[], help="Vested xlsx whose interest/SLIP income (in --fy years) is declared")
    s.add_argument("--offered", nargs="*", help="FY=N foreign dividends already returned in that year's ITR (check's 'declared'); only the balance is declared")
    s.set_defaults(fn=cmd_statement)
    s = sp.add_parser("zip"); s.add_argument("--out", required=True); s.add_argument("items", nargs="+", help="LABEL=PATH, in order"); s.set_defaults(fn=cmd_zip)
    s = sp.add_parser("check", help="per FY: was the foreign dividend declared? YES/NO/PARTIAL + amount")
    s.add_argument("files", nargs="+", help="broker xlsx + ITR PDFs/JSONs + unlocked AIS PDFs, any order")
    s.add_argument("--json", action="store_true"); s.set_defaults(fn=cmd_check)
    s = sp.add_parser("fa", help="Schedule FA of ITR PDFs: foreign broker/custodial + bank accounts and holdings (accounts masked)")
    s.add_argument("files", nargs="+"); s.add_argument("--json", action="store_true"); s.set_defaults(fn=cmd_fa)
    s = sp.add_parser("selftest"); s.set_defaults(fn=cmd_selftest)
    a = p.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
