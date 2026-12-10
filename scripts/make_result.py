#!/usr/bin/env python3
"""Assemble the case deliverables from a verified deck plan.

    python3 make_result.py --plan deckplan.json --out-dir /app/output \
        --case /input/case.json [--deck slides.pptx] [--verification verification.json]

Writes, from the plan alone so the three stay consistent with the deck:
  notes.md          speaker script with per-slide timing
  evidence_map.json page-level claim -> source locator map
  change_log.md     what was kept, dropped and why (auditable trade-offs)
  qa_bank.md        prepared questions, answers and the slide to jump to
  result.json       the case's output_contract fields plus status/sources/uncertainty

result.json is filled from whatever contract the case declares. Fields this
script cannot produce are set to null and listed in `unmapped_fields`, never
silently invented.
"""
import argparse
import datetime
import json
import os
import sys

STATUS_VALUES = ("complete", "partial", "failed")


def load(path, default=None):
    if not path or not os.path.isfile(path):
        return default
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def dump(path, obj):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=1)


def write(path, text):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        fh.write(text)


def clock(seconds):
    try:
        s = int(round(float(seconds or 0)))
    except (TypeError, ValueError):
        return "--"
    return "%d:%02d" % (s // 60, s % 60)


def notes_md(plan, title):
    deck = plan.get("deck") or {}
    lines = ["# %s" % title, ""]
    if deck.get("minutes"):
        lines += ["总时长目标：%s 分钟 · 主讲 %d 页 · 备用 %d 页" % (
            deck.get("minutes"),
            len([s for s in plan.get("slides") or [] if not s.get("backup")]),
            len([s for s in plan.get("slides") or [] if s.get("backup")])), ""]
    if deck.get("goal"):
        lines += ["**汇报目标**：%s" % deck["goal"], ""]
    if deck.get("audience"):
        lines += ["**听众**：%s" % deck["audience"], ""]
    running = 0
    for s in plan.get("slides") or []:
        sec = float(s.get("seconds") or 0)
        mark = "（备用页）" if s.get("backup") else ""
        lines.append("## 第 %s 页 · %s%s · %s" % (s.get("n"), s.get("title") or "", mark, clock(sec)))
        running += sec
        lines.append("")
        if s.get("claim"):
            lines.append("**一句话主张**：%s" % s["claim"])
            lines.append("")
        src = " · ".join("%s%s" % (e.get("ref") or e.get("kind") or "",
                                  (" p.%s" % e["page"]) if e.get("page") else "")
                          for e in (s.get("evidence") or []))
        if src:
            lines.append("**来源**：%s" % src)
            lines.append("")
        if s.get("evidence_strength"):
            lines.append("**证据强度**：%s" % s["evidence_strength"])
            lines.append("")
        lines.append((s.get("notes") or "").strip())
        lines.append("")
        if s.get("uncertain"):
            lines.append("> 不确定：%s" % (s.get("uncertainty_note") or "未说明"))
            lines.append("")
        lines.append("累计 %s" % clock(running))
        lines.append("")
    return "\n".join(lines)


def evidence_map(plan):
    out = []
    for s in plan.get("slides") or []:
        out.append({
            "slide": s.get("n"),
            "title": s.get("title"),
            "claim": s.get("claim"),
            "evidence_strength": s.get("evidence_strength"),
            "backup": bool(s.get("backup")),
            "sources": [dict(e) for e in (s.get("evidence") or [])],
            "uncertain": bool(s.get("uncertain")),
            "uncertainty_note": s.get("uncertainty_note"),
            "on_slide_text": [s.get("title") or ""] + list(s.get("bullets") or []),
        })
    return out


def change_log(plan, verification, build_report):
    lines = ["# 取舍与变更记录", "",
             "本文件记录从源材料到成稿的取舍，便于他人复核：保留了什么、舍弃了什么、为什么。", ""]
    lines.append("## 保留（进入主讲）")
    lines.append("")
    for s in plan.get("slides") or []:
        if not s.get("backup"):
            lines.append("- 第 %s 页《%s》：%s" % (s.get("n"), s.get("title"), s.get("claim")))
    lines.append("")
    lines.append("## 降级为备用页（问答时使用）")
    lines.append("")
    for s in plan.get("slides") or []:
        if s.get("backup"):
            lines.append("- 第 %s 页《%s》" % (s.get("n"), s.get("title")))
    lines.append("")
    if plan.get("decisions"):
        lines.append("## 主动舍弃的内容及理由")
        lines.append("")
        for d in plan.get("decisions") or []:
            lines.append("- 舍弃：%s；理由：%s" % (d.get("dropped"), d.get("reason")))
        lines.append("")
    if plan.get("kept_out_of_scope"):
        lines.append("## 明确不覆盖的范围")
        lines.append("")
        for k in plan.get("kept_out_of_scope") or []:
            lines.append("- %s" % k)
        lines.append("")
    if verification and verification.get("issues"):
        lines.append("## 自查发现并已处理的问题")
        lines.append("")
        for i in verification["issues"]:
            lines.append("- [%s] 第 %s 页：%s" % (i.get("type"), i.get("slide"), i.get("message")))
        lines.append("")
    if build_report and build_report.get("deviations"):
        lines.append("## 构建与导出偏差")
        lines.append("")
        for d in build_report["deviations"]:
            lines.append("- %s" % d)
        lines.append("")
    return "\n".join(lines)


def qa_md(plan):
    lines = ["# 问答准备", "",
             "每条回答都指向可引用的页面与原文位置；口径与主讲页面一致。", ""]
    for i, q in enumerate(plan.get("qa") or [], start=1):
        lines.append("## Q%d. %s" % (i, q.get("question")))
        lines.append("")
        for a in q.get("answer") or []:
            lines.append("- %s" % a)
        if q.get("slide_ref") is not None:
            lines.append("")
            lines.append("可引用页面：第 %s 页" % q["slide_ref"])
        if q.get("source"):
            lines.append("原文位置：%s" % q["source"])
        lines.append("")
    return "\n".join(lines)


def contract_fields(case):
    """Return the declared output contract as a list of (field, spec) or None."""
    for key in ("output_contract", "outputs", "expected_outputs", "result_schema"):
        val = case.get(key)
        if isinstance(val, dict):
            return [(k, v) for k, v in val.items()]
        if isinstance(val, list):
            return [(v if isinstance(v, str) else v.get("name") or v.get("field"), v) for v in val]
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--out-dir", default="/app/output")
    ap.add_argument("--case", default=None)
    ap.add_argument("--deck", default="slides.pptx")
    ap.add_argument("--verification", default="verification.json")
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--render-report", default=None)
    ap.add_argument("--status", default=None)
    args = ap.parse_args()

    plan = load(args.plan)
    case = load(args.case, {}) or {}
    if plan is None:
        print("cannot read plan: %s" % args.plan)
        return 2
    out = os.path.abspath(args.out_dir)
    os.makedirs(out, exist_ok=True)

    deck = plan.get("deck") or {}
    title = deck.get("title") or case.get("title") or "学术汇报"
    write(os.path.join(out, "notes.md"), notes_md(plan, title))
    dump(os.path.join(out, "evidence_map.json"), {"case_id": case.get("id"), "slides": evidence_map(plan)})

    verification = load(os.path.join(out, args.verification), {})
    build_report = load(os.path.join(out, "build_report.json"), {})
    write(os.path.join(out, "change_log.md"), change_log(plan, verification, build_report))
    write(os.path.join(out, "qa_bank.md"), qa_md(plan))

    status = args.status
    if not status:
        issues = (verification or {}).get("issues") or []
        status = "complete" if not issues else "partial"
    if status not in STATUS_VALUES:
        status = "partial"

    inv = load(os.path.join(args.work, "inventory.json"), {}) or {}
    sources = plan.get("sources") or [{"file": f.get("path"), "role": f.get("role")}
                                      for f in inv.get("files", [])]
    uncertainty = [{"slide": s.get("n"), "note": s.get("uncertainty_note")}
                   for s in plan.get("slides") or [] if s.get("uncertain")]
    limits = (verification or {}).get("limits") or []
    if (build_report or {}).get("deviations"):
        limits = limits + list(build_report["deviations"])

    produced = {
        "case_id": case.get("id") or case.get("case_id"),
        "status": status,
        "main_result": {
            "deck": os.path.join(out, args.deck),
            "slides": len([s for s in plan.get("slides") or [] if not s.get("backup")]),
            "backup_slides": len([s for s in plan.get("slides") or [] if s.get("backup")]),
            "minutes": deck.get("minutes"),
            "audience": deck.get("audience"),
            "goal": deck.get("goal"),
        },
        "editable_presentation": os.path.join(out, args.deck),
        "speaker_notes": os.path.join(out, "notes.md"),
        "evidence_map": os.path.join(out, "evidence_map.json"),
        "qa_preparation": os.path.join(out, "qa_bank.md"),
        "render": (load(os.path.join(out, args.render_report), {}) or {}).get("pdf")
                   if args.render_report else None,
        "verification": os.path.join(out, args.verification) if os.path.isfile(
            os.path.join(out, args.verification)) else None,
        "sources": sources,
        "uncertainty": uncertainty,
        "change_records": os.path.join(out, "change_log.md"),
        "limits": limits,
        "generated_at": datetime.datetime.now().isoformat(timespec="seconds"),
    }

    result = dict(produced)
    unmapped = []
    fields = contract_fields(case)
    if fields:
        for name, spec in fields:
            if not name:
                continue
            key = str(name)
            if key in produced:
                result[key] = produced[key]
            elif key.lower() in produced:
                result[key] = produced[key.lower()]
            elif isinstance(spec, dict) and spec.get("path"):
                p = os.path.join(out, spec["path"])
                result[key] = p if os.path.isfile(p) else None
                if not os.path.isfile(p):
                    unmapped.append(key)
            else:
                result[key] = None
                unmapped.append(key)
    else:
        result.update({k: v for k, v in produced.items() if k not in result})

    result["unmapped_fields"] = unmapped
    result["contract_declared"] = bool(fields)
    dump(os.path.join(out, "result.json"), result)
    print(json.dumps({"result": os.path.join(out, "result.json"), "status": status,
                      "unmapped_fields": unmapped, "files": sorted(os.listdir(out))},
                     ensure_ascii=False, indent=1))
    return 0


if __name__ == "__main__":
    sys.exit(main())
