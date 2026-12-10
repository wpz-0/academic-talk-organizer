#!/usr/bin/env python3
"""Inventory the case inputs and extract workable source material.

Outputs (under --work, default /app/work):
  inventory.json      every input file, its role guess, size, and what was parsed
  paper_pages.json    [{"page": n, "text": "..."}] per page of every PDF
  template.json       slide size, layouts, placeholders, theme fonts of the template deck
  figures.json       extracted figure images with page + bbox + pixel size
  pages/page-01.png   rendered page images for visual inspection
  summary.txt         short human/agent readable digest (printed to stdout too)

Usage:
  python3 inspect_inputs.py --input /input --work /app/work [--dpi 110]
"""
import argparse
import json
import os
import re
import sys
import zipfile


def ensure(path):
    os.makedirs(path, exist_ok=True)
    return path


def human(n):
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return "%d%s" % (n, unit)
        n /= 1024.0
    return str(n)


# ---------------------------------------------------------------- text layer

def pdf_text_pymupdf(path, work):
    import pymupdf  # noqa: F401  (import error handled by caller)

    doc = pymupdf.open(path)
    pages = []
    for i, page in enumerate(doc, start=1):
        pages.append({"page": i, "text": page.get_text("text") or ""})
    return pages


def pdf_text_pdfminer(path, work):
    from pdfminer.high_level import extract_pages
    from pdfminer.layout import LTTextContainer

    pages = []
    for i, layout in enumerate(extract_pages(path), start=1):
        chunks = []
        for el in layout:
            if isinstance(el, LTTextContainer):
                chunks.append(el.get_text())
        pages.append({"page": i, "text": "".join(chunks)})
    return pages


def pdf_text_cli(path, work):
    import shutil
    import subprocess
    import tempfile

    exe = shutil.which("pdftotext") or shutil.which("pdf-text-tool")
    if not exe:
        raise RuntimeError("no pdftotext compatible cli")
    with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as fh:
        tmp = fh.name
    try:
        subprocess.run([exe, "-layout", path, tmp], check=True,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
        raw = open(tmp, "rb").read().decode("utf-8", "replace")
    finally:
        os.unlink(tmp)
    return [{"page": i, "text": t} for i, t in enumerate(raw.split("\f"), start=1)]


def extract_pdf(path, work):
    """Try text layers from best to worst; report which one worked."""
    attempts = [("pymupdf", pdf_text_pymupdf), ("pdfminer", pdf_text_pdfminer), ("cli", pdf_text_cli)]
    errors = []
    for name, fn in attempts:
        try:
            pages = fn(path, work)
        except Exception as exc:  # noqa: BLE001
            errors.append("%s: %s" % (name, exc))
            continue
        if sum(len(p["text"]) for p in pages) > 200:
            return pages, name, errors
        errors.append("%s: text layer empty (scanned pdf?)" % name)
    return [], None, errors


# ---------------------------------------------------------------- figures

def extract_figures(path, outdir, dpi=150):
    """Pull embedded raster figures with their bounding boxes.

    Vector-only figures have no raster, so the page render stays the fallback:
    every page is also rendered to PNG and the caller can crop a region.
    """
    info = {"images": [], "error": None, "engine": None}
    try:
        import pymupdf
    except Exception as exc:  # noqa: BLE001
        info["error"] = "pymupdf unavailable: %s" % exc
        return info
    ensure(outdir)
    doc = pymupdf.open(path)
    info["engine"] = "pymupdf"
    for pno, page in enumerate(doc, start=1):
        for idx, item in enumerate(page.get_images(full=True), start=1):
            xref = item[0]
            try:
                pix = pymupdf.Pixmap(doc, xref)
                if pix.n - pix.alpha >= 4:  # CMYK -> RGB
                    pix = pymupdf.Pixmap(pymupdf.csRGB, pix)
                name = "fig_p%02d_%d.png" % (pno, idx)
                dest = os.path.join(outdir, name)
                if os.path.exists(dest):
                    continue
                pix.save(dest)
                rects = page.get_image_rects(xref)
                bbox = [round(v, 1) for v in rects[0]] if rects else None
                info["images"].append({
                    "file": dest,
                    "page": pno,
                    "index": idx,
                    "bbox": bbox,
                    "width": pix.width,
                    "height": pix.height,
                    "dpi_hint": round(pix.width / max(1e-6, (rects[0][2] - rects[0][0]) / 72.0)) if rects else None,
                })
            except Exception:  # noqa: BLE001  a single broken xref must not kill the run
                continue
    return info


def render_pages(path, outdir, dpi=110, max_pages=40):
    ensure(outdir)
    made = []
    try:
        import pymupdf
    except Exception:  # noqa: BLE001
        return made, "pymupdf unavailable"
    doc = pymupdf.open(path)
    for pno, page in enumerate(doc, start=1):
        if pno > max_pages:
            break
        dest = os.path.join(outdir, "page-%02d.png" % pno)
        if not os.path.exists(dest):
            page.get_pixmap(dpi=dpi).save(dest)
        made.append(dest)
    return made, None


# ---------------------------------------------------------------- template

def inspect_template(path):
    from pptx import Presentation

    prs = Presentation(path)
    out = {
        "path": os.path.abspath(path),
        "slide_width_in": round(prs.slide_width / 914400, 2),
        "slide_height_in": round(prs.slide_height / 914400, 2),
        "existing_slides": len(prs.slides),
        "masters": len(prs.slide_masters),
        "layouts": [],
        "theme_fonts": {},
        "existing_slide_text": [],
    }
    for mi, master in enumerate(prs.slide_masters):
        for li, layout in enumerate(master.slide_layouts):
            phs = []
            for ph in layout.placeholders:
                phs.append({"idx": ph.placeholder_format.idx,
                            "type": str(ph.placeholder_format.type).split(".")[-1],
                            "name": ph.name,
                            "left_in": round(ph.left / 914400, 2) if ph.left is not None else None,
                            "top_in": round(ph.top / 914400, 2) if ph.top is not None else None,
                            "width_in": round(ph.width / 914400, 2) if ph.width is not None else None,
                            "height_in": round(ph.height / 914400, 2) if ph.height is not None else None})
            out["layouts"].append({"master": mi, "index": li, "name": layout.name, "placeholders": phs})
    try:
        with zipfile.ZipFile(path) as zf:
            names = [n for n in zf.namelist() if re.match(r"ppt/theme/theme\d+\.xml$", n)]
            if names:
                xml = zf.read(sorted(names)[0]).decode("utf-8", "replace")
                for tag in ("majorFont", "minorFont"):
                    m = re.search(r"<a:%s>.*?</a:%s>" % (tag, tag), xml, re.S)
                    if not m:
                        continue
                    block = m.group(0)
                    for slot in ("latin", "ea"):
                        mm = re.search(r'<a:%s typeface="([^"]*)"' % slot, block)
                        if mm:
                            out["theme_fonts"]["%s_%s" % (tag, slot)] = mm.group(1)
    except Exception as exc:  # noqa: BLE001
        out["theme_fonts"]["error"] = str(exc)
    for i, slide in enumerate(prs.slides, start=1):
        texts = []
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text_frame.text.strip():
                texts.append(shape.text_frame.text.strip()[:120])
        out["existing_slide_text"].append({"slide": i, "layout": slide.slide_layout.name, "text": texts})
    return out


# ---------------------------------------------------------------- driver

ROLE_RULES = [
    (r"\.pptx?$", "presentation_template_or_deck"),
    (r"\.pdf$", "paper_or_material"),
    (r"\.md$|\.txt$|\.tex$", "text_material"),
    (r"\.json$", "case_or_config"),
    (r"\.(png|jpg|jpeg|tif|tiff|svg|eps)$", "figure"),
    (r"\.(csv|xlsx?|tsv)$", "data"),
]


def guess_role(name):
    low = name.lower()
    for pat, role in ROLE_RULES:
        if re.search(pat, low):
            return role
    return "other"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--dpi", type=int, default=110)
    args = ap.parse_args()

    work = ensure(args.work)
    root = args.input
    files = []
    for base, _, names in os.walk(root):
        for n in sorted(names):
            p = os.path.join(base, n)
            if os.path.isfile(p):
                files.append({"path": p, "rel": os.path.relpath(p, root), "size": os.path.getsize(p),
                              "role": guess_role(n)})
    files.sort(key=lambda f: f["rel"])

    inventory = {"input_root": root, "files": files, "pdf": {}, "template": None, "notes": []}
    paper_pages, figures = [], []

    for f in files:
        if f["role"] == "paper_or_material":
            pages, engine, errors = extract_pdf(f["path"], work)
            inventory["pdf"][f["rel"]] = {"pages": len(pages), "engine": engine, "errors": errors}
            for p in pages:
                p["source"] = f["rel"]
            paper_pages.extend(pages)
            fig = extract_figures(f["path"], os.path.join(work, "figs"))
            for im in fig.get("images", []):
                im["source"] = f["rel"]
                figures.extend([im])
            if fig.get("error"):
                inventory["notes"].append("%s: %s" % (f["rel"], fig["error"]))
            made, err = render_pages(f["path"], os.path.join(work, "pages"), dpi=args.dpi)
            if err:
                inventory["notes"].append("%s: page render skipped (%s)" % (f["rel"], err))

    templates = [f for f in files if f["role"] == "presentation_template_or_deck"]
    if templates:
        # Prefer an explicitly named template over a starting deck; fall back to the largest.
        named = [t for t in templates if re.search(r"template|模板|master", t["rel"], re.I)]
        target = (named or templates)[0]
        try:
            inventory["template"] = inspect_template(target["path"])
            inventory["template"]["is_template_candidate"] = len(templates) > 1
        except Exception as exc:  # noqa: BLE001
            inventory["notes"].append("template inspection failed for %s: %s" % (target["rel"], exc))
    else:
        inventory["notes"].append("no .pptx/.potx found: build_deck.py will fall back to a blank deck")

    ensure(work)
    with open(os.path.join(work, "inventory.json"), "w", encoding="utf-8") as fh:
        json.dump(inventory, fh, ensure_ascii=False, indent=1)
    with open(os.path.join(work, "paper_pages.json"), "w", encoding="utf-8") as fh:
        json.dump(paper_pages, fh, ensure_ascii=False, indent=1)
    with open(os.path.join(work, "figures.json"), "w", encoding="utf-8") as fh:
        json.dump(figures, fh, ensure_ascii=False, indent=1)

    lines = ["INPUT INVENTORY (%d files under %s)" % (len(files), root)]
    for f in files:
        lines.append("  %-52s %8s  %s" % (f["rel"], human(f["size"]), f["role"]))
    if paper_pages:
        chars = sum(len(p["text"]) for p in paper_pages)
        lines.append("PDF text: %d pages, %d chars, engine=%s" % (
            len(paper_pages), chars, next(iter(inventory["pdf"].values()), {}).get("engine")))
        lines.append("  page char counts: %s" % ", ".join(
            "p%d=%d" % (p["page"], len(p["text"])) for p in paper_pages[:20]))
    if figures:
        lines.append("figures extracted: %d (see work/figs/, manifest work/figures.json)" % len(figures))
    if inventory.get("template"):
        t = inventory["template"]
        lines.append("template: %s  %.2fx%.2f in, %d layouts, %d existing slides" % (
            t["path"], t["slide_width_in"], t["slide_height_in"], len(t["layouts"]), t["existing_slides"]))
        lines.append("  layouts: %s" % " | ".join("%d:%s" % (l["index"], l["name"]) for l in t["layouts"]))
        lines.append("  theme fonts: %s" % json.dumps(t["theme_fonts"], ensure_ascii=False))
    for n in inventory["notes"]:
        lines.append("note: " + n)
    digest = "\n".join(lines)
    with open(os.path.join(work, "summary.txt"), "w", encoding="utf-8") as fh:
        fh.write(digest)
    print(digest)
    return 0


if __name__ == "__main__":
    sys.exit(main())
