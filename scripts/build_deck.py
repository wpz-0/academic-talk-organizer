#!/usr/bin/env python3
"""Build an editable, template-based deck from a deck plan.

    python3 build_deck.py --plan deckplan.json --out /app/output/slides.pptx \
        [--template /input/template.pptx] [--report build_report.json]

The plan is the single source of truth: every slide carries one claim, its
evidence pointers, speaker notes and a time budget. This script only renders
that plan into the organiser's template, so the same plan can be rebuilt after
any correction without re-reading the paper.

Fallbacks, in order: the case template -> any .pptx found in the input dir ->
a blank 16:9 deck. python-pptx missing -> minimal OOXML writer (still editable,
notes included), recorded as a deviation.
"""
import argparse
import json
import os
import re
import sys

EMU = 914400

ROLE_LAYOUT_HINTS = {
    "title": ["title slide", "title", "封面", "标题"],
    "section": ["section", "section header", "节标题", "过渡"],
    "content": ["title and content", "content", "内容", "正文"],
    "figure": ["picture", "image", "图", "content with caption"],
    "table": ["table", "表格", "content"],
    "conclusion": ["conclusion", "summary", "总结", "title and content", "content"],
    "backup": ["title only", "content", "blank", "title and content"],
}


def emu(inches):
    return int(round(inches * EMU))


def load_plan(path):
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def find_template(explicit, plan, search_dirs):
    cands = []
    if explicit:
        cands.append(explicit)
    t = (plan.get("deck") or {}).get("template")
    if t:
        cands.append(t)
    for d in search_dirs:
        if not d or not os.path.isdir(d):
            continue
        for base, _, names in os.walk(d):
            for n in names:
                if n.lower().endswith((".pptx", ".potx")) and not n.startswith("~$"):
                    cands.append(os.path.join(base, n))
    for c in cands:
        if c and os.path.isfile(c):
            return c
    return None


def title_on_top(layout, slide_height):
    """Layouts such as 'Picture with Caption' put the title at the bottom, which
    collides with a caption strip. Only use them for figures when the title is high."""
    for ph in layout.placeholders:
        if ph.placeholder_format.idx == 0 and ph.top is not None:
            return ph.top < 0.45 * slide_height
    return True


def title_wide(layout, slide_width):
    """A narrow title column forces a one-line claim onto three lines."""
    for ph in layout.placeholders:
        if ph.placeholder_format.idx == 0 and ph.width is not None:
            return ph.width >= 0.5 * slide_width
    return True


def pick_layout(prs, role, wanted):
    """Return (layout, deviation). Layouts are matched by name, then by role hint."""
    layouts = [l for m in prs.slide_masters for l in m.slide_layouts]
    h, w = prs.slide_height, prs.slide_width
    if wanted is not None and not isinstance(wanted, str):
        for l in layouts:
            if l.index == int(wanted):
                return l, None
    if isinstance(wanted, str) and wanted:
        for l in layouts:
            if l.name.strip().lower() == wanted.strip().lower():
                return l, None
    for hint in ROLE_LAYOUT_HINTS.get(role, []):
        for l in layouts:
            if hint in l.name.strip().lower() and title_on_top(l, h) and title_wide(l, w):
                return l, None
    if role == "figure":
        ranked = sorted(
            ((i, l) for i, l in enumerate(layouts)
             if any(p.placeholder_format.idx == 1 for p in l.placeholders)
             and title_on_top(l, h) and title_wide(l, w)),
            key=lambda il: (0 if any(p.placeholder_format.idx == 1 and "SUBTITLE" not in str(p.placeholder_format.type)
                                     for p in il[1].placeholders) else 1, il[0]))
        if ranked:
            return ranked[0][1], "no figure layout with a top title; used '%s'" % ranked[0][1].name
    # last resort: first layout with a body placeholder, else first layout
    for l in layouts:
        if any(p.placeholder_format.idx == 1 for p in l.placeholders):
            return l, "role '%s' matched no layout name; used '%s'" % (role, l.name)
    return (layouts[0] if layouts else None), "template has no layouts; blank slide used"


def delete_slide(prs, index):
    lst = prs.slides._sldIdLst
    items = list(lst)
    target = items[index]
    rId = target.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
    lst.remove(target)
    if rId:
        try:
            prs.part.drop_rel(rId)
        except Exception:  # noqa: BLE001
            pass


def apply_font(run, theme_fonts):
    """Keep the template's own theme fonts; only pin east-asian when the theme declares one."""
    ea = theme_fonts.get("minorFont_ea") or theme_fonts.get("majorFont_ea")
    latin = theme_fonts.get("minorFont_latin")
    if latin:
        run.font.name = latin
    if ea:
        from pptx.oxml.ns import qn
        from lxml import etree

        rPr = run._r.get_or_add_rPr()
        for tag in ("a:ea", "a:cs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = etree.SubElement(rPr, qn(tag))
            el.set("typeface", ea)


def style_run(run, size=None, bold=None, theme_fonts=None):
    if size:
        run.font.size = __import__("pptx.util", fromlist=["Pt"]).Pt(size)
    if bold is not None:
        run.font.bold = bold
    if theme_fonts:
        apply_font(run, theme_fonts)


def fill_text_frame(tf, lines, theme_fonts=None, size=None, bold_first=False, level_map=None):
    """Write bullet lines into a placeholder, keeping the template's bullet styles."""
    from pptx.util import Pt

    tf.word_wrap = True
    tf.clear()
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        level = 0
        text = line
        if isinstance(line, dict):
            text = line.get("text", "")
            level = int(line.get("level", 0))
        elif isinstance(line, str) and line.startswith("- "):
            text, level = line[2:], 1
        p.level = level
        run = p.add_run()
        run.text = str(text)
        style_run(run, size=size if not (bold_first and i == 0) else size,
                  bold=True if (bold_first and i == 0) else None, theme_fonts=theme_fonts)


def capacity_chars(ph, font_pt=None):
    """Rough on-slide capacity: CJK glyphs are ~1em wide, latin ~0.55em."""
    w = (ph.width or 0) / EMU
    h = (ph.height or 0) / EMU
    if w <= 0 or h <= 0:
        return 0
    pt = font_pt or 18.0
    return max(1, int((w * 72 / pt) * (h * 72 / pt) / 1.25))


def set_notes(slide, text):
    try:
        slide.notes_slide.notes_text_frame.text = text or ""
    except Exception:  # noqa: BLE001
        pass


def add_footer(slide, text, width_in, height_in):
    if not text:
        return
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN

    box = slide.shapes.add_textbox(Inches(0.45), Inches(height_in - 0.42),
                                   Inches(width_in - 0.9), Inches(0.3))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = text
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
    return box


def fit_picture(slide, image_path, box, caption=None):
    """Place a picture inside a box, preserving aspect ratio, centred."""
    from pptx.util import Inches

    x, y, w, h = box
    if not (image_path and os.path.isfile(image_path)):
        return None, "figure file not found: %s" % image_path
    pic = slide.shapes.add_picture(image_path, Inches(x), Inches(y), width=Inches(w))
    # shrink to fit height if needed
    if pic.height > Inches(h):
        scale = Inches(h) / float(pic.height)
        pic.width = int(pic.width * scale)
        pic.height = int(pic.height * scale)
    pic.left = Inches(x) + int((Inches(w) - pic.width) / 2)
    pic.top = Inches(y) + int((Inches(h) - pic.height) / 2)
    return pic, None


def slide_title_box(slide):
    for ph in slide.placeholders:
        if ph.placeholder_format.idx == 0:
            return ph
    return None


# ---------------------------------------------------------------- main build

def build(plan, template, out_path, report):
    from pptx import Presentation
    from pptx.util import Inches

    deviations = []
    template_info = plan.get("_template_info") or {}
    theme_fonts = template_info.get("theme_fonts") or {}

    if template:
        prs = Presentation(template)
    else:
        prs = Presentation()
        prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
        deviations.append("no template found: blank 16:9 deck used")

    w_in, h_in = prs.slide_width / EMU, prs.slide_height / EMU
    keep = set((plan.get("deck") or {}).get("keep_slides") or [])
    if keep and prs.slides:
        for i in range(len(prs.slides) - 1, -1, -1):
            if (i + 1) not in keep:
                delete_slide(prs, i)
        deviations.append("kept starting-deck slides %s; other starting slides removed" % sorted(keep))
    elif prs.slides:
        # A starting deck is raw material, not the answer: record what was dropped.
        dropped = []
        for i, s in enumerate(prs.slides, start=1):
            txt = " / ".join(sh.text_frame.text.strip()[:60] for sh in s.shapes
                             if sh.has_text_frame and sh.text_frame.text.strip())
            dropped.append("%d:%s" % (i, txt))
        for i in range(len(prs.slides) - 1, -1, -1):
            delete_slide(prs, i)
        deviations.append("starting deck had %d slides not referenced by keep_slides; rebuilt from layouts (%s)"
                         % (len(dropped), "; ".join(dropped)[:400]))

    deck = plan.get("deck") or {}
    slides = plan.get("slides") or []
    built = []

    for spec in slides:
        role = (spec.get("role") or "content").lower()
        layout, dev = pick_layout(prs, role, spec.get("layout"))
        if dev:
            deviations.append("slide %s: %s" % (spec.get("n"), dev))
        slide = prs.slides.add_slide(layout)
        title = spec.get("title") or spec.get("claim") or ""
        bullets = spec.get("bullets") or []
        body_ph, title_ph, subtitle_ph = None, None, None
        for ph in slide.placeholders:
            idx = ph.placeholder_format.idx
            if idx == 0:
                title_ph = ph
            elif ph.placeholder_format.type is not None and "SUBTITLE" in str(ph.placeholder_format.type):
                subtitle_ph = ph
            elif idx == 1 and body_ph is None:
                body_ph = ph

        if title_ph is not None:
            tf = title_ph.text_frame
            tf.word_wrap = True
            tf.clear()
            p = tf.paragraphs[0]
            run = p.add_run()
            run.text = title
            # long titles keep the template's look but must stay inside two lines
            tlen = len(title)
            tsize = 36 if tlen <= 14 else (30 if tlen <= 22 else (26 if tlen <= 34 else 22))
            style_run(run, size=tsize, theme_fonts=theme_fonts)
        elif title:
            box = slide.shapes.add_textbox(Inches(0.5), Inches(0.35), Inches(w_in - 1.0), Inches(0.8))
            fill_text_frame(box.text_frame, [title], theme_fonts=theme_fonts, size=28, bold_first=True)

        if role == "title" and spec.get("subtitle"):
            ph = subtitle_ph or body_ph
            if ph is not None:
                fill_text_frame(ph.text_frame, [spec["subtitle"]], theme_fonts=theme_fonts)

        fig = spec.get("figure") or {}
        img_path = fig.get("path") or fig.get("file")
        if img_path and not os.path.isabs(img_path):
            for base in (os.path.dirname(out_path), os.getcwd(), "/app/work", "/input"):
                cand = os.path.join(base, img_path)
                if os.path.isfile(cand):
                    img_path = cand
                    break
        img = os.path.isfile(img_path) if img_path else False

        if img:
            top = 1.35
            if title_ph is not None and title_ph.top is not None and title_ph.height is not None:
                top = (title_ph.top + title_ph.height) / EMU + 0.08
            top = max(1.1, min(top, h_in * 0.30))  # never let a bottom title push the image off-slide
            cap_h = 0.50 if fig.get("caption") else 0.0
            strip_h = 0.95 if bullets else 0.0
            bottom = h_in - 0.45 - cap_h - strip_h   # keep the footer clear
            box = (0.55, top, w_in - 1.1, bottom - top)
            if box[3] < 0.8:
                deviations.append("slide %s: not enough room for figure; image skipped" % spec.get("n"))
            else:
                pic, err = fit_picture(slide, img_path, box)
                if err:
                    deviations.append("slide %s: %s" % (spec.get("n"), err))
                elif fig.get("caption"):
                    cb = slide.shapes.add_textbox(Inches(box[0]), Inches(box[1] + box[3]),
                                                  Inches(box[2]), Inches(cap_h))
                    from pptx.util import Pt
                    from pptx.enum.text import PP_ALIGN
                    tf = cb.text_frame
                    tf.word_wrap = True
                    p = tf.paragraphs[0]
                    p.alignment = PP_ALIGN.CENTER
                    r = p.add_run()
                    r.text = fig["caption"]
                    r.font.size = Pt(11)
                    style_run(r, theme_fonts=theme_fonts)

        if bullets:
            if img:
                # caption strip instead of a full body: keep the slide to one idea
                if body_ph is not None:
                    body_ph._element.getparent().remove(body_ph._element)
                strip_top = h_in - 0.45 - strip_h
                strip = slide.shapes.add_textbox(Inches(0.55), Inches(strip_top),
                                                 Inches(w_in - 1.1), Inches(strip_h))
                fill_text_frame(strip.text_frame, bullets, theme_fonts=theme_fonts, size=14)
            elif body_ph is not None:
                size = spec.get("font_size")
                if not size:
                    size = 20 if sum(len(b) for b in bullets) < 90 else 17
                cap = capacity_chars(body_ph, size)
                need = sum(len(b) for b in bullets)
                if need > cap:
                    deviations.append("slide %s: body text ~%d chars exceeds ~%d capacity at %spt; "
                                     "autofit may overflow" % (spec.get("n"), need, cap, size))
                fill_text_frame(body_ph.text_frame, bullets, theme_fonts=theme_fonts, size=size)
            else:
                box = slide.shapes.add_textbox(Inches(0.55), Inches(top if img else 1.4),
                                               Inches(w_in - 1.1), Inches(3.6))
                fill_text_frame(box.text_frame, bullets, theme_fonts=theme_fonts, size=18)

        notes = spec.get("notes") or ""
        set_notes(slide, notes)

        src = spec.get("source_line") or build_source_line(spec)
        if deck.get("footer", True) and src:
            add_footer(slide, src, w_in, h_in)

        built.append({"n": spec.get("n"), "role": role, "layout": layout.name,
                      "title": title, "figure": bool(img), "notes_chars": len(notes)})

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    prs.save(out_path)
    report["built"] = built
    report["deviations"] = deviations
    report["slide_size"] = [round(w_in, 2), round(h_in, 2)]
    report["template"] = template or "blank"
    return built


def build_source_line(spec):
    bits = []
    for ev in spec.get("evidence") or []:
        ref = ev.get("ref") or ev.get("locator") or ev.get("kind")
        page = ev.get("page")
        if ref:
            bits.append(str(ref) + ((" p.%s" % page) if page else ""))
    claim_uncertain = spec.get("uncertain")
    line = "来源： " + " · ".join(dict.fromkeys(b for b in bits if b)) if bits else ""
    if claim_uncertain and spec.get("uncertainty_note"):
        line = (line + " · " if line else "") + "不确定： " + str(spec["uncertainty_note"])[:80]
    return line


# ---------------------------------------------------------------- fallback writer

# Minimal theme and notes master, inlined so the fallback writer needs no extra
# resource files. Both are standard OOXML parts: theme1/theme2 and notesMaster1.
THEME_MINIMAL = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Minimal Theme">
  <a:themeElements>
    <a:clrScheme name="Minimal">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Minimal">
      <a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Minimal">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
        <a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
        <a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>"""

NOTES_MASTER_MINIMAL = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Body Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:notesStyle>
    <a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr>
  </p:notesStyle>
</p:notesMaster>"""


def minimal_pptx(plan, out_path, report):
    """Dependency-free writer: valid pptx, one slide per plan entry, notes included."""
    import datetime
    import zipfile

    deck = plan.get("deck") or {}
    title = deck.get("title") or "Presentation"
    ns = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
          'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
    slides, notes, rels, pres_rels = [], [], [], []
    for i, spec in enumerate(plan.get("slides") or [], start=1):
        body = [spec.get("title") or spec.get("claim") or ""]
        body += spec.get("bullets") or []
        shapes = []
        for j, line in enumerate(body):
            top = 700000 + j * 600000
            size = 2800 if j == 0 else 1800
            shapes.append(
                '<p:sp><p:nvSpPr><p:cNvPr id="%d" name="t%d"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="600000" y="%d"/><a:ext cx="11000000" cy="520000"/></a:xfrm>'
                '</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="%d"/>'
                '<a:t>%s</a:t></a:r></a:p></p:txBody></p:sp>' % (j + 2, j, top, size, esc(line)))
        fig = spec.get("figure") or {}
        fpath = fig.get("path") or fig.get("file")
        if fpath and os.path.isfile(fpath):
            rid = "rIdImg%d" % i
            rels.append('<Relationship Id="%s" Type="%s/image" Target="../media/img%d.png"/>'
                        % (rid, ns.split('"')[1].split(' ')[0], i))
            shapes.append(
                '<p:pic><p:nvPicPr><p:cNvPr id="99" name="pic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
                '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                '<p:spPr><a:xfrm><a:off x="600000" y="1800000"/><a:ext cx="8000000" cy="4500000"/>'
                '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>' % rid)
        slides.append('<p:sld %s><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
                      '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>%s</p:spTree>'
                      '</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
                      % (ns, "".join(shapes)))
        notes.append('<p:notes %s><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
                     '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:sp>'
                     '<p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
                     '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
                     '<p:spPr><a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/>'
                     '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody>'
                     '<a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN"/><a:t>%s</a:t></a:r></a:p>'
                     '</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/>'
                     '</p:clrMapOvr></p:notes>' % (ns, esc(spec.get("notes") or "")))
        pres_rels.append('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                         'relationships/slide" Target="slides/slide%d.xml"/>' % (i, i))
    sst = "".join('<p:sldId id="%d" r:id="rId%d"/>' % (255 + i, i)
                  for i in range(1, len(slides) + 1))
    nsdecl = ns
    theme = THEME_MINIMAL
    notes_master = NOTES_MASTER_MINIMAL
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Default Extension="png" ContentType="image/png"/>'
          '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-'
          'officedocument.presentationml.presentation.main+xml"/>'
          '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.'
          'openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
          '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.'
          'openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
          '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.'
          'openxmlformats-officedocument.presentationml.notesMaster+xml"/>'
          '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-'
          'officedocument.theme+xml"/>'
          '<Override PartName="/ppt/theme/theme2.xml" ContentType="application/vnd.openxmlformats-'
          'officedocument.theme+xml"/>'
          + "".join('<Override PartName="/ppt/slides/slide%d.xml" ContentType="application/vnd.'
                    'openxmlformats-officedocument.presentationml.slide+xml"/>' % i
                    for i in range(1, len(slides) + 1))
          + "".join('<Override PartName="/ppt/notesSlides/notesSlide%d.xml" ContentType="application/vnd.'
                    'openxmlformats-officedocument.presentationml.notesSlide+xml"/>' % i
                    for i in range(1, len(slides) + 1))
          + '</Types>')
    root_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                 '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                 'relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>')
    pres = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:presentation %s><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/>'
            '</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rIdNotesMaster"/>'
            '</p:notesMasterIdLst><p:sldIdLst>%s</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/>'
            '<p:notesSz cx="6858000" cy="9144000"/></p:presentation>' % (ns, sst))
    pres_rel = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                'relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
                '<Relationship Id="rIdNotesMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                'relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>'
                + "".join(pres_rels) + '</Relationships>')
    clr_map = ('<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" '
               'accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" '
               'folHlink="folHlink"/>')
    master = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<p:sldMaster %s><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
              '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>%s'
              '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
              '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>'
              % (nsdecl, clr_map))
    master_rel = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                  'relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                  '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                  'relationships/theme" Target="../theme/theme1.xml"/></Relationships>')
    layout = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<p:sldLayout %s><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
              '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
              '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>' % nsdecl)
    layout_rel = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                  'relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>')
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("ppt/presentation.xml", pres)
        z.writestr("ppt/_rels/presentation.xml.rels", pres_rel)
        for i in range(1, len(slides) + 1):
            z.writestr("ppt/slides/slide%d.xml" % i, slides[i - 1])
            z.writestr("ppt/slides/_rels/slide%d.xml.rels" % i,
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       '<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                       'relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                       '<Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/'
                       '2006/relationships/notesSlide" Target="../notesSlides/notesSlide%d.xml"/></Relationships>' % i)
            z.writestr("ppt/notesSlides/notesSlide%d.xml" % i, notes[i - 1])
            z.writestr("ppt/notesSlides/_rels/notesSlide%d.xml.rels" % i,
                       '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                       '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                       '<Relationship Id="rIdNotesMaster" Type="http://schemas.openxmlformats.org/'
                       'officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>'
                       '<Relationship Id="rIdSlide" Type="http://schemas.openxmlformats.org/officeDocument/'
                       '2006/relationships/slide" Target="../slides/slide%d.xml"/></Relationships>' % i)
        z.writestr("ppt/notesMasters/notesMaster1.xml", notes_master)
        z.writestr("ppt/notesMasters/_rels/notesMaster1.xml.rels",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                   'relationships/theme" Target="../theme/theme2.xml"/></Relationships>')
        z.writestr("ppt/theme/theme1.xml", theme)
        z.writestr("ppt/theme/theme2.xml", theme)
        z.writestr("ppt/slideMasters/slideMaster1.xml", master)
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rel)
        z.writestr("ppt/slideLayouts/slideLayout1.xml", layout)
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", layout_rel)
        z.writestr("docProps/core.xml",
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/'
                   'metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">'
                   '<dc:title>%s</dc:title></cp:coreProperties>' % esc(title))
        z.writestr("docProps/app.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                                        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/'
                                        '2006/extended-properties"/>')
    report["deviations"].append("python-pptx unavailable: wrote minimal OOXML deck (editable, notes included)")
    report["built"] = [{"n": s.get("n")} for s in plan.get("slides") or []]
    return report["built"]


def esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            .replace('"', "&quot;"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--template")
    ap.add_argument("--report", default=None)
    args = ap.parse_args()

    plan = load_plan(args.plan)
    report = {"deviations": [], "built": [], "plan": os.path.abspath(args.plan)}
    tpl_info = {}
    tpl_path = find_template(args.template, plan, ["/input", "/app/input", "/app/work", os.getcwd()])
    if tpl_path:
        try:
            sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
            from inspect_inputs import inspect_template

            info = inspect_template(tpl_path)
            tpl_info["theme_fonts"] = info.get("theme_fonts") or {}
            report["template_layouts"] = info.get("layouts")
        except Exception as exc:  # noqa: BLE001
            report["deviations"].append("template inspection failed: %s" % exc)
    plan["_template_info"] = tpl_info

    try:
        from pptx import Presentation  # noqa: F401
    except Exception as exc:  # noqa: BLE001
        report["deviations"].append("python-pptx unavailable (%s); using minimal writer" % exc)
        minimal_pptx(plan, args.out, report)
    else:
        build(plan, tpl_path, args.out, report)

    if args.report:
        os.makedirs(os.path.dirname(os.path.abspath(args.report)), exist_ok=True)
        with open(args.report, "w", encoding="utf-8") as fh:
            json.dump(report, fh, ensure_ascii=False, indent=1)
    print(json.dumps({"out": args.out, "slides": len(report["built"]),
                      "deviations": report["deviations"][:8]}, ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
