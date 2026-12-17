#!/usr/bin/env python3
"""Local web UI for the FAST-DS 2026 Form 1 filing pack.

    python3 fastds_ui.py [--port 8765]

Serves on 127.0.0.1 only. Uploads live in a temp dir that is deleted on exit (Ctrl+C) or via "Delete all".
Same deps as fastds_pack.py (openpyxl, pypdf, reportlab).
"""
import argparse
import datetime as dt
import json
import os
import re
import shutil
import signal
import sys
import tempfile
import webbrowser
from http.server import BaseHTTPRequestHandler, HTTPServer
from urllib.parse import parse_qs, urlparse

from fastds_pack import ZIP_LIMIT, analyze, build_statement, build_zip, mask, rate_check, scan_file, xlsx_header

HERE = os.path.dirname(os.path.abspath(__file__))
ALLOWED_EXT = (".pdf", ".xlsx", ".json")
MAX_UPLOAD = 25 * 1024 * 1024
WORK = tempfile.mkdtemp(prefix="fastds-ui-")
UP, OUT = os.path.join(WORK, "uploads"), os.path.join(WORK, "out")
DECLARE = ("NO", "LIKELY NO", "PARTIAL")  # verdicts pre-ticked for declaration


def reset():
    """Wipe and recreate the work dirs."""
    for d in (UP, OUT):
        shutil.rmtree(d, ignore_errors=True)
        os.makedirs(d)


def uploaded():
    return sorted(os.path.join(UP, f) for f in os.listdir(UP))


def next_fy(fy):
    y = int(fy[:4]) + 1
    return f"{y}-{(y + 1) % 100:02d}"


def current_fy():
    d = dt.date.today()
    y = d.year if d.month >= 4 else d.year - 1
    return f"{y}-{(y + 1) % 100:02d}"


def mask_name(s):
    """Like mask(), but also catches PANs glued to _ or digits in file names."""
    return re.sub(r"([A-Z]{5})\d{4}([A-Z])", r"\1****\2", str(s))


def missing_docs(scanned, res):
    """Flags for the UI: dict(level=error|warn|info, title, how)."""
    m = []
    add = lambda level, title, how="": m.append(dict(level=level, title=mask_name(title), how=how))
    kinds = [s.get("kind", "") for s in scanned]
    if not any(k.startswith("broker-") and k != "broker-pdf" for k in kinds):
        add("error", "Broker US-stocks tax report (xlsx) - one per FY since the account opened",
            "INDmoney / Vested app -> Tax reports -> US stocks -> download xlsx. A consolidated report (with a Dividend sheet) also works.")
    if not any(k in ("itr", "itr-json") for k in kinds):
        add("error", "ITR for every assessment year since the foreign account opened",
            "incometax.gov.in -> e-File -> Income Tax Returns -> View Filed Returns -> download the form PDF (or JSON if the PDF saves as 0 bytes).")
    for s in scanned:
        k, name = s.get("kind", ""), mask(s["file"])
        if "ENCRYPTED" in k and k.startswith("json"):
            add("error", f"{name}: AIS JSON is encrypted", "Download the AIS as PDF instead (AIS -> Download -> PDF).")
        elif "ENCRYPTED" in k:
            add("error", f"{name} is password-protected",
                "Open it with password = PAN in lowercase + date of birth DDMMYYYY, then Print -> Save as PDF and upload that copy.")
        elif k.startswith("error"):
            add("warn", f"{name} could not be read", k)
        elif k in ("pdf-other", "xlsx-other", "json", "other"):
            add("info", f"{name} was not recognised and will be ignored")
        if s.get("dup_of"):
            add("warn", f"{name} is a duplicate of {mask(s['dup_of'])}", "Remove one copy.")
    cur = current_fy()
    for y in res.get("years", []):
        fy = y["fy"]
        if y["verdict"] == "NO RETURN":
            if fy >= cur:
                add("info", f"FY {fy}: return not due yet (AY {next_fy(fy)}) - this year is outside FAST-DS")
            else:
                add("warn", f"ITR for AY {next_fy(fy)} (FY {fy}) is missing",
                    "Upload it, or confirm no return was filed for that year.")
        elif y["verdict"] == "LIKELY NO":
            add("error", f"AIS PDF for FY {fy} is missing - needed to confirm the verdict",
                "Compliance portal -> AIS -> Download -> PDF; unlock it (PAN lowercase + DOB DDMMYYYY) and Save as PDF.")
        elif y["verdict"] == "UNKNOWN":
            add("error", f"FY {fy}: dividend figure not found in the ITR", "Upload the ITR JSON for AY " + next_fy(fy) + " (same page as the PDF).")
    fys = sorted({r["fy"] for r in res.get("rows", [])})
    if fys:
        y0, y1 = int(fys[0][:4]), int(fys[-1][:4])
        for y in range(y0, y1 + 1):
            fy = f"{y}-{(y + 1) % 100:02d}"
            if fy not in fys:
                add("warn", f"No dividends found for FY {fy}", "Is the broker report for that year missing? Upload it if dividends were received.")
    broker_pdf_fys = {s.get("period", "").replace("FY ", "") for s in scanned if s.get("kind") == "broker-pdf"}
    for y in res.get("years", []):
        if y["verdict"] in DECLARE and y["fy"] not in broker_pdf_fys:
            add("warn", f"Broker report PDF for FY {y['fy']} (for the ZIP)",
                "Open the broker xlsx in Excel/Numbers -> File -> Save as PDF (the 'US Stocks' sheet is enough) and upload it.")
    if "fai" not in kinds:
        add("info", "Foreign Assets Information PDFs (CY 2022 onwards) - optional, strengthens the ZIP",
            "Compliance portal home -> Reports -> Foreign Assets Information -> year -> Download PDF (unlock as for AIS). Missing years are normal.")
    odd = rate_check(res.get("rows", []))
    if odd:
        add("warn", "More than one exchange rate in a month (Rule 115 uses one SBI rate per month)", json.dumps(odd))
    for w in res.get("warnings", []):
        if "encrypted" not in w:  # already flagged per file above
            add("error" if w.startswith("!!") else "warn", w)
    return m


def state():
    files = uploaded()
    seen = {}
    scanned = [scan_file(f, seen) for f in files]
    try:
        res = analyze(files)
    except (Exception, SystemExit) as e:  # bad file shouldn't take the UI down
        res = dict(years=[], rows=[], warnings=[f"analysis failed: {e}"])
    for y in res["years"]:
        y["suggest"] = y["verdict"] in DECLARE
    return dict(files=[dict(s, display=mask_name(s["file"]), dup_of=mask_name(s["dup_of"])) for s in scanned], years=res["years"],
                missing=missing_docs(scanned, res), deadline="2026-12-31")


def label(s):
    return re.sub(r"[^A-Za-z0-9-]+", "_", s).strip("_")


def entry_guide(name, declared, total, payable):
    rows = list(declared.items())
    head = "| Field | " + " | ".join(f"Row {i}" for i in range(1, len(rows) + 1)) + " |"
    line = lambda k, vals: f"| {k} | " + " | ".join(vals) + " |"
    return "\n".join([
        "# FAST-DS 2026 - Form 1 entry guide (internal, do not upload)",
        f"Declarant: {name} · Declaration: undisclosed foreign income only · Deadline 31-Dec-2026",
        "## Part A - pre-filled; passport blank",
        "## Part B - tick only: 2) Undisclosed foreign income",
        "## Annexure to Undisclosed foreign income -> Provide details",
        "A1-A6: No · I1. Any Income: Yes -> + Add Details:",
        head, "|---|" + "---|" * len(rows),
        line("Previous year", [fy for fy, _ in rows]),
        line("Residential status", ["Resident"] * len(rows)),
        line("Type of income", ["Dividend - US listed shares and ETFs"] * len(rows)),
        line("Country", ["United States Of America"] * len(rows)),
        line("Amount (INR)", [str(v) for _, v in rows]),
        "Attach Supporting Documents: FAST-DS_Form1_Supporting.zip",
        "## Expected Parts C & D",
        f"4(ii) {total} · 4(iii) {total} · 4(iv)-(vi) 0 · 5 {payable} · 6 0 · 7 {payable}",
        "## Verification -> Place -> Preview (save PDF, confirm I1 amounts on screen) -> Proceed to e-Verify",
        "## After filing",
        "1. Download acknowledgement + filed form (View Filed Forms -> Forms as per other Acts).",
        f"2. Form 2 -> pay ITNS 289: AY 2026-27, minor head 116, Tax = {payable}, Fee = 0, Interest = 0. Keep BSR code, challan no., date.",
        "3. Form 3 once the challan shows (30 min-2 working days; never pay twice). Then Form 4.",
        "4. Follow-ups: revise latest AY for Schedule FSI/TR + Form 67 if foreign tax credit unclaimed; "
        "next ITR needs Schedule FA (incl. custodial account A2), FSI/TR, Form 67/44.",
    ]) + "\n"


def build(fys):
    files = uploaded()
    res = analyze(files)
    seen = {}
    scanned = {f: scan_file(f, seen) for f in files}
    report = next((f for f, s in scanned.items() if s.get("kind", "").startswith("broker-") and f.endswith(".xlsx")), None)
    if not report:
        raise ValueError("upload the broker xlsx first")
    if not fys:
        raise ValueError("tick at least one year to declare")
    _, info = xlsx_header(report)  # name/PAN come from the report, never retyped
    itr_div = {fy: res["itrs"][fy]["div"] for fy in fys if res["itrs"].get(fy, {}).get("div") is not None}
    ais_div = {fy: res["ais"][fy] for fy in fys if fy in res["ais"]}
    stmt = os.path.join(OUT, "01_Computation_Statement_FAST-DS_Form1.pdf")
    declared, total, payable = build_statement(res["rows"], fys, info["name"], info["pan"], stmt, itr_div, ais_div)
    items, notes = [("Computation_Statement", stmt)], []
    for fy in fys:
        b = [f for f, s in scanned.items() if s.get("kind") == "broker-pdf" and s.get("period") == f"FY {fy}"]
        a = [f for f, s in scanned.items() if s.get("kind") == "ais" and s.get("period") == f"FY {fy}"]
        items += [(f"Broker_US_Stocks_Report_FY{fy}", f) for f in b[:1]]
        items += [(f"AIS_FY{fy}", f) for f in a[:1]]
        if not b:
            notes.append(f"No broker report PDF for FY {fy} in the ZIP")
        if not a:
            notes.append(f"No AIS PDF for FY {fy} in the ZIP")
    items += [(f"Foreign_Assets_Information_{label(os.path.splitext(os.path.basename(f))[0])}", f)
              for f, s in scanned.items() if s.get("kind") == "fai"]
    zpath = os.path.join(OUT, "FAST-DS_Form1_Supporting.zip")
    size, audit = build_zip(zpath, items)
    guide = entry_guide(info["name"], declared, total, payable)
    open(os.path.join(OUT, "00_Form1_Entry_Guide.md"), "w").write(guide)
    return dict(declared=declared, total=total, payable=payable, notes=notes, guide=guide,
                zip_mb=round(size / 1048576, 2), zip_ok=size <= ZIP_LIMIT,
                audit=[dict(name=n, pages=p, encrypted=e, text=t) for n, p, e, t in audit])


class H(BaseHTTPRequestHandler):
    def _send(self, code, body, ctype="application/json", extra=None):
        if not isinstance(body, bytes):
            body = json.dumps(body).encode()
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _local_only(self):
        """Block DNS-rebinding and cross-site requests: Host/Origin must be this local server."""
        port = self.server.server_address[1]
        ok = {f"127.0.0.1:{port}", f"localhost:{port}"}
        origin = self.headers.get("Origin")
        if self.headers.get("Host") not in ok or (origin and urlparse(origin).netloc not in ok):
            self._send(403, {"error": "forbidden"})
            return False
        return True

    def do_GET(self):
        if not self._local_only():
            return
        u = urlparse(self.path)
        if u.path == "/":
            self._send(200, open(os.path.join(HERE, "ui.html"), "rb").read(), "text/html; charset=utf-8")
        elif u.path == "/state":
            self._send(200, state())
        elif u.path.startswith("/out/"):
            name = os.path.basename(u.path[5:])
            if name not in os.listdir(OUT):
                return self._send(404, {"error": "not built yet"})
            ctype = {".pdf": "application/pdf", ".zip": "application/zip"}.get(os.path.splitext(name)[1], "text/plain; charset=utf-8")
            disp = "inline" if name.endswith(".pdf") and "dl" not in u.query else "attachment"
            self._send(200, open(os.path.join(OUT, name), "rb").read(), ctype, {"Content-Disposition": f'{disp}; filename="{name}"'})
        else:
            self._send(404, {"error": "not found"})

    def do_POST(self):
        if not self._local_only():
            return
        u = urlparse(self.path)
        q = parse_qs(u.query)
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_UPLOAD:
            return self._send(413, {"error": "file larger than 25 MB"})
        body = self.rfile.read(n)
        try:
            if u.path == "/upload":
                name = os.path.basename(q.get("name", [""])[0]).replace("\x00", "")
                if not name.lower().endswith(ALLOWED_EXT):
                    return self._send(400, {"error": f"{name}: only PDF, XLSX or JSON files"})
                open(os.path.join(UP, name), "wb").write(body)
                self._send(200, {"ok": True})
            elif u.path == "/remove":
                p = os.path.join(UP, os.path.basename(q.get("name", [""])[0]))
                if os.path.isfile(p):
                    os.remove(p)
                shutil.rmtree(OUT, ignore_errors=True)
                os.makedirs(OUT)
                self._send(200, {"ok": True})
            elif u.path == "/build":
                self._send(200, build(json.loads(body or b"{}").get("fys", [])))
            elif u.path == "/reset":
                reset()
                self._send(200, {"ok": True})
            else:
                self._send(404, {"error": "not found"})
        except (Exception, SystemExit) as e:  # surface to the UI instead of dropping the connection
            self._send(400, {"error": str(e) or e.__class__.__name__})

    def log_message(self, fmt, *args):  # keep file names (may contain PAN) out of the terminal
        pass


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--port", type=int, default=8765)
    p.add_argument("--no-browser", action="store_true")
    a = p.parse_args()
    reset()
    srv = HTTPServer(("127.0.0.1", a.port), H)
    url = f"http://127.0.0.1:{a.port}/"
    print(f"FAST-DS UI on {url}  (Ctrl+C to stop - uploaded files are deleted on exit)")
    if not a.no_browser:
        webbrowser.open(url)
    signal.signal(signal.SIGTERM, lambda *_: sys.exit(0))  # `kill` must also wipe uploaded tax documents
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        shutil.rmtree(WORK, ignore_errors=True)


if __name__ == "__main__":
    main()
