#!/usr/bin/env python3
"""Render the deck to PDF and one PNG per slide, and record font/template state.

    python3 render_preview.py --deck /app/output/slides.pptx --out-dir /app/output/render

Rendering order: LibreOffice (office-renderer) -> PowerPoint COM (Windows) ->
no render, in which case the limitation is recorded instead of being hidden.
Never silently claims a render that did not happen.
"""
import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile

EMU = 914400


def run(cmd, timeout=300):
    try:
        p = subprocess.run(cmd, capture_output=True, timeout=timeout, text=True)
        return p.returncode, (p.stdout or "") + (p.stderr or "")
    except Exception as exc:  # noqa: BLE001
        return 1, str(exc)


def convert_with_office(deck, out_dir):
    """soffice is the office-renderer on the evaluation image; try several names."""
    exe = None
    for name in ("soffice", "libreoffice", "office-renderer", "soffice.bin"):
        exe = shutil.which(name)
        if exe:
            break
    if not exe:
        for cand in ("/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice",
                     "/opt/libreoffice/program/soffice"):
            if os.path.isfile(cand):
                exe = cand
                break
    if not exe:
        return None, "no libreoffice/office-renderer binary found"
    code, log = run([exe, "--headless", "--norestore", "--convert-to", "pdf",
                     "--outdir", out_dir, deck])
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(deck))[0] + ".pdf")
    if code != 0 or not os.path.isfile(pdf):
        return None, "libreoffice conversion failed (code %s): %s" % (code, log.strip()[:300])
    return pdf, None


def convert_with_powerpoint(deck, out_dir):
    try:
        import win32com.client  # noqa: F401
    except Exception as exc:  # noqa: BLE001
        return None, "pywin32 unavailable: %s" % exc
    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        # DispatchEx starts a private instance so Quit() cannot close the user's own deck.
        app = win32com.client.DispatchEx("PowerPoint.Application")
        pres = app.Presentations.Open(os.path.abspath(deck), ReadOnly=True, WithWindow=False)
        pdf = os.path.join(os.path.abspath(out_dir), os.path.splitext(os.path.basename(deck))[0] + ".pdf")
        pres.SaveAs(pdf, 32)  # ppSaveAsPDF
        pres.Close()
        app.Quit()
        return pdf, None
    except Exception as exc:  # noqa: BLE001
        return None, "PowerPoint COM conversion failed: %s" % exc


def pdf_to_png(pdf, out_dir, dpi=110):
    try:
        import pymupdf
    except Exception as exc:  # noqa: BLE001
        return [], "pymupdf unavailable: %s" % exc
    made = []
    doc = pymupdf.open(pdf)
    for i, page in enumerate(doc, start=1):
        dest = os.path.join(out_dir, "slide-%02d.png" % i)
        page.get_pixmap(dpi=dpi).save(dest)
        made.append(dest)
    return made, None


def fonts_in_pptx(path):
    faces = {}
    with zipfile.ZipFile(path) as zf:
        for n in zf.namelist():
            if not re.match(r"ppt/slides/slide\d+\.xml$", n):
                continue
            xml = zf.read(n).decode("utf-8", "replace")
            for m in re.finditer(r'typeface="([^"]+)"', xml):
                faces[m.group(1)] = faces.get(m.group(1), 0) + 1
    return faces


def available_fonts():
    exe = shutil.which("fc-list")
    if not exe:
        return None
    code, out = run([exe, ":", "family"], timeout=60)
    if code != 0:
        return None
    return sorted({line.strip().lower() for line in out.splitlines() if line.strip()})


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out-dir", default="render")
    ap.add_argument("--dpi", type=int, default=110)
    ap.add_argument("--report", default=None)
    args = ap.parse_args()

    out_dir = os.path.abspath(args.out_dir)
    os.makedirs(out_dir, exist_ok=True)
    report = {"deck": os.path.abspath(args.deck), "engine": None, "pdf": None,
              "pngs": [], "fonts_used": fonts_in_pptx(args.deck), "limits": []}

    pdf, err = convert_with_office(args.deck, out_dir)
    if pdf:
        report["engine"] = "libreoffice"
    else:
        report["limits"].append(err)
        pdf, err2 = convert_with_powerpoint(args.deck, out_dir)
        if pdf:
            report["engine"] = "powerpoint-com"
        else:
            report["limits"].append(err2)

    if pdf and os.path.isfile(pdf):
        report["pdf"] = os.path.abspath(pdf)
        pngs, perr = pdf_to_png(pdf, out_dir, dpi=args.dpi)
        report["pngs"] = [os.path.basename(p) for p in pngs]
        if perr:
            report["limits"].append("png preview skipped: %s" % perr)
    else:
        report["limits"].append("no pdf produced: preview render unavailable in this environment")

    have = available_fonts()
    if have is not None:
        report["fonts_missing"] = sorted(f for f in report["fonts_used"] if f and f.lower() not in have)
    else:
        report["fonts_missing"] = None
        report["limits"].append("font availability not checkable (fc-list unavailable)")

    if args.report:
        with open(args.report, "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=1)
    print(json.dumps({k: report[k] for k in ("engine", "pdf", "pngs", "fonts_missing", "limits")},
                     ensure_ascii=False, indent=1))
    return 0 if report["pdf"] else 1


if __name__ == "__main__":
    sys.exit(main())
