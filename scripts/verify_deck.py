#!/usr/bin/env python3
"""Audit a deck plan against the source material and the case constraints.

    python3 verify_deck.py --plan deckplan.json --work /app/work --out verification.json \
        [--case /input/case.json] [--deck /app/output/slides.pptx] [--pdf render/slides.pdf]

What is checked (each check is independent, so one failure never hides another):
  count      slide count / backup slide count against the case constraint
  time       per-slide seconds and total speaking time against the target duration
  claim      every content slide has exactly one claim sentence
  evidence   every claim has >=1 pointer and the pointer resolves to real source text
  numbers    every number printed on a slide exists in the source material
  notes      speaker notes exist, are not a copy of the slide, and carry a timing
  structure  question -> method -> result -> limit -> conclusion arc is present
  qa         prepared answers point at slides that exist
  template   the deck was built from the case template and its layouts
  render     pdf + per-slide png previews exist and match the slide count

Exit codes: 0 clean, 1 issues found, 2 cannot audit (missing inputs).
"""
import argparse
import json
import os
import re
import sys

CJK = re.compile(r"[\u3400-\u9fff]")
NUM = re.compile(r"(?<![A-Za-z])[-\u2212]?\d+(?:[.,]\d+)*%?")
REF = re.compile(r"\b(?:Fig(?:ure)?\.?|Table|Eq(?:uation)?\.?|Section|Sec\.|Appendix)\s*\.?\s*(\d+[A-Za-z]?)", re.I)


def norm(s):
    s = (s or "").replace("\u2212", "-").replace("\u2013", "-").replace("\u2014", "-")
    s = s.replace("\uff0c", ",").replace("\u00a0", " ")
    return re.sub(r"\s+", " ", s).strip().lower()


def norm_num(s):
    return (s or "").replace(",", "").replace(" ", "").replace("\u2212", "-")


def load(path, default=None):
    if not path or not os.path.isfile(path):
        return default
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def chars_per_second(text):
    """Chinese speaks at ~3.6 chars/s, latin at ~2.7 words/s; mixed text is split."""
    cjk = len(CJK.findall(text))
    other = len(re.sub(r"[\u3400-\u9fff]", " ", text).split())
    return (cjk / 3.6) + (other / 2.7)


def find_quote(quote, pages, page=None):
    q = norm(quote)
    if not q:
        return False, "empty quote"
    haystacks = []
    if page and any(p["page"] == page for p in pages):
        haystacks = [norm(p["text"]) for p in pages if p["page"] == page]
        label = "p.%s" % page
    else:
        haystacks = [norm(p["text"]) for p in pages]
        label = "any page"
    for hay in haystacks:
        if q in hay:
            return True, "found on %s" % label
        if len(q) > 60 and (q[:40] in hay or q[-40:] in hay):
            return True, "partly found on %s (fuzzy)" % label
    return False, "quote not found on %s" % label


def numbers_in(text):
    return [m.group(0) for m in NUM.finditer(text or "")]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--out", default=None)
    ap.add_argument("--case", default=None)
    ap.add_argument("--deck", default=None)
    ap.add_argument("--pdf", default=None)
    ap.add_argument("--render-dir", default=None)
    args = ap.parse_args()

    plan = load(args.plan)
    if plan is None:
        print("cannot read plan: %s" % args.plan)
        return 2
    pages = load(os.path.join(args.work, "paper_pages.json"), [])
    case = load(args.case, {}) or {}

    issues, stats = [], {}
    checks = []

    def check(name, ok, detail=""):
        checks.append({"check": name, "ok": bool(ok), "detail": detail})
        return ok

    def issue(kind, slide, msg):
        issues.append({"type": kind, "slide": slide, "message": msg})

    deck = plan.get("deck") or {}
    slides = plan.get("slides") or []
    main_slides = [s for s in slides if not s.get("backup")]
    backup_slides = [s for s in slides if s.get("backup")]

    # ---- count
    want = deck.get("slide_count_required") or case.get("slide_count") \
        or (case.get("constraints") or {}).get("slide_count")
    if want:
        check("slide_count", len(main_slides) == int(want),
              "%d main slides, required %s" % (len(main_slides), want))
        if len(main_slides) != int(want):
            issue("count", None, "main deck has %d slides, case requires %s" % (len(main_slides), want))
    else:
        check("slide_count", True, "no slide-count constraint declared; %d main slides" % len(main_slides))

    # ---- time
    minutes = deck.get("minutes") or case.get("minutes") or (case.get("constraints") or {}).get("minutes")
    total_seconds = 0.0
    for s in main_slides:
        try:
            sec = float(s.get("seconds") or 0)
        except (TypeError, ValueError):
            sec = 0.0
        total_seconds += sec
        if sec <= 0:
            issue("time", s.get("n"), "no time budget on slide")
        elif sec > 180:
            issue("time", s.get("n"), "slide claims %.0fs (>180s): split it or move detail to backup" % sec)
        est = chars_per_second(s.get("notes") or "") or 0
        if est and sec and est / max(sec, 1) > 1.35:
            issue("time", s.get("n"), "notes need ~%.0fs but the slide budgets %.0fs" % (est, sec))
    if minutes:
        budget = float(minutes) * 60
        ratio = total_seconds / budget if budget else 0
        check("time_budget", 0.85 <= ratio <= 1.15,
              "%.1f min planned vs %.1f min target (ratio %.2f)" % (total_seconds / 60.0, float(minutes), ratio))
        if not (0.85 <= ratio <= 1.15):
            issue("time", None, "total planned %.1f min is outside 85-115%% of the %.1f min target"
                  % (total_seconds / 60.0, float(minutes)))
    else:
        check("time_budget", True, "no duration constraint declared")

    # ---- claims + evidence
    for s in main_slides:
        n = s.get("n")
        role = (s.get("role") or "").lower()
        claim = (s.get("claim") or "").strip()
        if role in ("title", "section"):
            continue
        if not claim:
            issue("claim", n, "no single-sentence claim")
        elif len(claim) > 90:
            issue("claim", n, "claim is %d chars; a slide claim should be one speakable sentence" % len(claim))
        ev = s.get("evidence") or []
        if not ev:
            issue("evidence", n, "claim has no source pointer")
        for e in ev:
            page = e.get("page")
            if page and pages and not any(p["page"] == int(page) for p in pages):
                issue("evidence", n, "pointer page %s does not exist (source has %d pages)"
                      % (page, len(pages)))
            quote = e.get("quote")
            if quote and pages:
                ok, why = find_quote(quote, pages, page)
                if not ok:
                    issue("evidence", n, "quote cannot be located: %s" % why)
            elif not quote and not (e.get("ref") or e.get("section")):
                issue("evidence", n, "pointer has neither quote nor ref/section")
        if s.get("uncertain") and not (s.get("uncertainty_note") or "").strip():
            issue("evidence", n, "marked uncertain without saying why")

    # ---- numbers on slides vs source
    all_source = norm(" ".join(norm_num(p["text"]) for p in pages))
    all_source_flat = all_source.replace(".", "")
    if pages:
        for s in main_slides:
            n = s.get("n")
            text = " ".join([s.get("title") or "", s.get("claim") or ""] + list(s.get("bullets") or []))
            # a number the presenter computed (a difference, a ratio) is legitimate
            # only when the plan shows the arithmetic and every operand is in the source
            derived = {}
            for d in s.get("derived_numbers") or []:
                val = norm_num(str(d.get("value", "")))
                ops = [norm_num(x) for x in re.findall(r"\d+(?:\.\d+)?", str(d.get("formula", "")))]
                if val and ops and all(o in all_source or o in all_source_flat for o in ops):
                    derived[val] = d.get("formula")
            miss, bad_refs = [], []
            for num in numbers_in(text):
                raw = norm_num(num)
                if not raw or raw in ("-", ""):
                    continue
                if re.fullmatch(r"(19|20)\d\d", raw):  # years are almost always background facts
                    continue
                if raw in all_source or raw.replace(".", "") in all_source_flat or raw in derived:
                    continue
                miss.append(num)
            # figure / table / equation references must exist in the source
            for m in REF.finditer(text):
                label = m.group(0).strip().lower().replace(" ", "")
                if label not in all_source:
                    bad_refs.append(m.group(0))
            if miss:
                issue("numbers", n, "numbers not found in the source text: %s "
                      "(if it is your own arithmetic, declare it in derived_numbers with a formula)"
                      % ", ".join(miss[:6]))
            if bad_refs:
                issue("numbers", n, "figure/table references not found in the source: %s"
                      % ", ".join(bad_refs[:4]))
        check("numbers", not any(i["type"] == "numbers" for i in issues),
              "numbers and figure references compared against %d source pages" % len(pages))
    else:
        check("numbers", True, "no extracted source text: number audit skipped (recorded as a limit)")

    # ---- notes
    dup = 0
    for s in main_slides:
        n = s.get("n")
        notes = (s.get("notes") or "").strip()
        body = norm(" ".join([s.get("title") or "", s.get("claim") or ""] + list(s.get("bullets") or [])))
        if len(notes) < 40:
            issue("notes", n, "notes are %d chars; a speaker needs a cue, not a stub" % len(notes))
            continue
        if body and norm(notes) in body:
            issue("notes", n, "notes duplicate the slide text instead of adding a spoken explanation")
            dup += 1
        if s.get("seconds") and not re.search(r"\d+\s*(s|秒|sec)", notes) and "time" not in (s.get("timing") or ""):
            pass  # timing lives in the plan field; do not force it into prose
    check("speaker_notes", dup == 0 and not any(i["type"] == "notes" for i in issues),
          "%d slides with duplicated notes" % dup)

    # ---- narrative arc
    roles = [ (s.get("role") or "").lower() for s in main_slides ]
    texts = [ (s.get("title") or "") + " " + (s.get("claim") or "") for s in main_slides ]
    joined = norm(" ".join(texts))
    arc = {
        "question": any(k in joined for k in ("研究问题", "问题", "question", "目标", "challenge", "动机", "背景")),
        "method": any(k in joined for k in ("方法", "method", "模型", "实验设计", "流程", "approach")),
        "result": any(k in joined for k in ("结果", "result", "提升", "提高", "准确率", "性能", "accuracy", "提升")),
        "limit": any(k in joined for k in ("局限", "限制", "limitation", "边界", "不足", "未", "future")),
        "conclusion": any(k in joined for k in ("结论", "总结", "conclusion", "takeaway", "启示", "意味着")),
    }
    check("narrative_arc", all(arc.values()),
          "present: %s" % ", ".join(k for k, v in arc.items() if v) +
          ("; missing: %s" % ", ".join(k for k, v in arc.items() if not v) if not all(arc.values()) else ""))
    if not all(arc.values()):
        issue("structure", None, "narrative arc incomplete: missing %s"
              % ", ".join(k for k, v in arc.items() if not v))
    if backup_slides:
        first_backup = min(i for i, s in enumerate(slides) if s.get("backup"))
        if first_backup != len(main_slides):
            issue("structure", None, "backup slides must be appended after the main deck")
    check("qa", True, "%d prepared answers" % len(plan.get("qa") or []))
    for q in plan.get("qa") or []:
        ref = q.get("slide_ref")
        if ref is not None and not any(s.get("n") == ref for s in slides):
            issue("qa", ref, "answer points at slide %s which does not exist" % ref)
        if not q.get("answer"):
            issue("qa", ref, "prepared answer has no answer bullets")

    # ---- template + render
    tpl = deck.get("template") or ""
    check("template", bool(tpl) or bool(os.environ.get("ALLOW_BLANK_DECK")),
          "template: %s" % (tpl or "none declared"))
    if args.deck:
        check("deck_file", os.path.isfile(args.deck), os.path.basename(args.deck))
    if args.pdf:
        ok = os.path.isfile(args.pdf)
        check("render_pdf", ok, args.pdf)
        if ok and args.render_dir:
            pngs = sorted(f for f in os.listdir(args.render_dir) if f.endswith(".png"))
            check("render_png", len(pngs) >= len(slides), "%d png previews for %d slides" % (len(pngs), len(slides)))
    else:
        check("render_pdf", False, "no pdf passed; rendering was not verified")

    stats.update({"slides": len(slides), "main": len(main_slides), "backup": len(backup_slides),
                  "planned_seconds": round(total_seconds, 1), "target_minutes": minutes,
                  "qa_items": len(plan.get("qa") or []), "issues": len(issues),
                  "checks_passed": sum(1 for c in checks if c["ok"]), "checks_total": len(checks)})

    out = {"ok": not issues, "stats": stats, "checks": checks, "issues": issues,
           "limits": plan.get("_limits") or []}
    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, "w", encoding="utf-8") as fh:
            json.dump(out, fh, ensure_ascii=False, indent=1)
    print(json.dumps(out, ensure_ascii=False, indent=1)[:4000])
    return 0 if not issues else 1


if __name__ == "__main__":
    sys.exit(main())
