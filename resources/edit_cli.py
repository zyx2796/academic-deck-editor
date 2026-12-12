#!/usr/bin/env python3
"""One edit, one command.  This is the interface the Agent drives.

The batch path (`edit_compile.py`) only does what the case wrote down.  Wording is
the Agent's job: it reads the paper, decides what page 3 should say, and calls this
to put the text in -- while the skill keeps the package, the evidence map, the
diff and the version history honest.

    python3 edit_cli.py --set-title 3:"P2RY12 loss raises spine elimination 2.4 fold"
    python3 edit_cli.py --set-bullets 3:"18.6% fewer spines at day 7|2.4 fold vs littermates"
    python3 edit_cli.py --compress 4:3 --set-notes 4:"这一页只讲一个数字。"
    python3 edit_cli.py --delete 5 --move 2:3
    python3 edit_cli.py --list-versions
    python3 edit_cli.py --restore v1

Every call re-emits DIFF.md, EVIDENCE_MAP.*, VERSIONS.json, REPORT.md and
result.json, so the delivered folder is always self-consistent after any step.
"""
import argparse
import json
import os
import re
import shutil
import sys
import traceback

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import diff as diff_mod
import edit_compile as ec
import evidence as evidence_mod
import instructions as instr_mod
import pptx_edit as edit_mod
import pptx_read as read_mod
import scan as scan_mod
import version as version_mod

import build as build_mod


def _split_slide(value):
    """'3:text' -> (3, 'text').  The text may contain colons."""
    m = re.match(r"\s*(\d+)\s*[:：]\s*(.*)$", value, re.S)
    if not m:
        raise argparse.ArgumentTypeError("要写成 页码:内容，例如 3:新的标题")
    return int(m.group(1)), m.group(2).strip()


def _split_pair(value):
    m = re.match(r"\s*(\d+)\s*[:：]\s*(\d+)\s*$", value)
    if not m:
        raise argparse.ArgumentTypeError("要写成 原页码:目标页码，例如 2:3")
    return int(m.group(1)), int(m.group(2))


def parse_args(argv=None):
    p = argparse.ArgumentParser(description="对已有 deck 做一次编辑")
    p.add_argument("--input", default="/input")
    p.add_argument("--out", default="/app/output")
    p.add_argument("--work", default="/app/work")
    p.add_argument("--set-title", action="append", default=[], type=_split_slide)
    p.add_argument("--set-bullets", action="append", default=[], type=_split_slide,
                   help="多条用 | 分隔")
    p.add_argument("--set-notes", action="append", default=[], type=_split_slide)
    p.add_argument("--compress", action="append", default=[], type=_split_slide,
                   help="页码:保留条数，例如 4:3")
    p.add_argument("--delete", action="append", default=[], type=int)
    p.add_argument("--duplicate", action="append", default=[], type=int)
    p.add_argument("--move", action="append", default=[], type=_split_pair)
    p.add_argument("--replace-image", action="append", default=[], type=_split_slide,
                   help="页码:图片路径")
    p.add_argument("--reason", default="", help="这一轮为什么改（写进 CHANGES.md）")
    p.add_argument("--list-versions", action="store_true")
    p.add_argument("--restore", default="", help="把某一版放回输出目录")
    return p.parse_args(argv)


def to_ops(args):
    ops = []
    for slide, text in args.set_title:
        ops.append({"op": "set_title", "slide": slide, "text": text})
    for slide, text in args.set_bullets:
        lines = [part.strip() for part in text.split("|") if part.strip()]
        ops.append({"op": "set_bullets", "slide": slide, "lines": lines})
    for slide, text in args.set_notes:
        ops.append({"op": "set_notes", "slide": slide, "text": text})
    for slide, count in args.compress:
        ops.append({"op": "compress", "slide": slide,
                    "max_bullets": int(count) if str(count).isdigit() else 3})
    for slide in args.delete:
        ops.append({"op": "delete", "slide": slide})
    for slide in args.duplicate:
        ops.append({"op": "duplicate", "slide": slide})
    for source, target in args.move:
        ops.append({"op": "move", "slide": source, "to": target})
    for slide, path in args.replace_image:
        ops.append({"op": "replace_image", "slide": slide, "path": path})
    return ops


def pick_base(input_dir, out_dir):
    delivered = os.path.join(out_dir, "deck.pptx")
    if os.path.isfile(delivered):
        return delivered, "在交付稿上继续改"
    starting = ec.find_deck(input_dir, out_dir)
    return starting, "从起始稿开始"


def refresh(out_dir, input_dir, deck_path, base_path, applied, reason, case, limits):
    """Rewrite every derived document from the deck that is on disk right now."""
    deck = read_mod.read_deck(deck_path)
    scan_result = scan_mod.scan(input_dir) if os.path.isdir(input_dir) else {"blocks": []}
    text = ec.material_text(input_dir) if os.path.isdir(input_dir) else ""
    evidence = evidence_mod.map_deck(deck, scan_result.get("blocks") or [], text)

    base = read_mod.read_deck(base_path) if os.path.isfile(base_path) else deck
    diff_doc = diff_mod.compare(base, deck)
    with open(os.path.join(out_dir, "DIFF.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write(diff_mod.to_markdown(diff_doc, "改动前", "改动后"))
    ec._dump(os.path.join(out_dir, "EVIDENCE_MAP.json"), evidence)
    with open(os.path.join(out_dir, "EVIDENCE_MAP.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write(evidence_mod.to_markdown(evidence, "deck.pptx"))
    ec._dump(os.path.join(out_dir, "SLIDE_PLAN.json"), {
        "case_id": case.get("case_id"),
        "slides": [{"index": s["index"], "role": s["role"], "claim": s["title"],
                    "layout": s["layout"], "notes": s["notes"][:400],
                    "evidence_coverage": next((e["coverage"] for e in evidence["slides"]
                                               if e["slide"] == s["index"]), 0)}
                   for s in deck["slides"]],
    })
    with open(os.path.join(out_dir, "SPEAKER_NOTES.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("# 讲稿\n\n" + "\n\n".join(
            "## 第 %d 页 %s\n\n```\n%s\n```" % (s["index"], s["title"][:60],
                                              s["notes"] or "（这一页没有备注）")
            for s in deck["slides"]) + "\n")

    preview = {"mode": "unavailable", "pdf": "", "png": "",
               "notes": ["本轮没有重新导出；`python3 resources/export.py` 可单独导出一次。"]}
    existing = os.path.join(out_dir, "deck.pdf")
    if os.path.isfile(existing):
        preview = {"mode": "soffice", "pdf": existing, "png": "", "renderer": "cached",
                   "notes": ["沿用的是上一轮导出，页面已改则需重新导出。"]}

    checks = ec.check_deck(deck_path, case.get("output_contract") or {}, evidence,
                           diff_doc, True, text)
    ec._dump(os.path.join(out_dir, "CHECKS.json"), checks)
    versions = version_mod.Store(out_dir).latest() or {}
    status = "success" if checks["errors"] == 0 else "partial"
    reason_text = reason or "、".join(applied) or "无改动"
    return ec.write_result(out_dir, case, case.get("output_contract") or {}, "deck.pptx",
                           status, "编辑已应用：%s" % reason_text, deck["count"], evidence,
                           versions.get("version"), preview, limits,
                           {"base": os.path.basename(base_path),
                            "applied": applied})


def main(argv=None):
    args = parse_args(argv)
    os.makedirs(args.out, exist_ok=True)
    os.makedirs(args.work, exist_ok=True)
    store = version_mod.Store(args.out)

    if args.list_versions:
        print(json.dumps({"versions": [
            {"version": e["version"], "created": e["created"], "reason": e["reason"],
             "slides": e["slides"], "sha256": e["sha256"][:16]}
            for e in store.entries["versions"]]}, ensure_ascii=False, indent=1))
        return 0

    if args.restore:
        target = store.restore(args.restore)
        print(json.dumps({"restored": args.restore, "target": os.path.basename(target)},
                         ensure_ascii=False))
        return 0

    ops = to_ops(args)
    if not ops:
        print(json.dumps({"status": "noop",
                          "hint": "没有给任何编辑参数；文档见 SKILL.md 的『编辑命令』一节"},
                         ensure_ascii=False))
        return 0

    case = ec.read_case(args.input)
    base, why = pick_base(args.input, args.out)
    if not base:
        print(json.dumps({"status": "failed", "reason": "输入里没有 .pptx，也没有已交付的 deck"},
                         ensure_ascii=False))
        return 3

    stage = os.path.join(args.work, "stage")
    os.makedirs(stage, exist_ok=True)
    log = []
    try:
        # snapshot before anything is overwritten: the diff has to compare the
        # deck as it was with the deck as it now is, not a file with itself
        previous = os.path.join(stage, "previous.pptx")
        shutil.copyfile(base, previous)
        editor = edit_mod.Editor(previous)
        applied = ec.apply_ops(editor, ops, log)
        edited = os.path.join(stage, "cli_%d.pptx" % os.getpid())
        editor.save(edited)
        deck_path = os.path.join(args.out, "deck.pptx")
        shutil.copyfile(edited, deck_path)
        entry = store.record(deck_path, args.reason or "单步编辑：%s" % "、".join(applied),
                             applied, before=previous)
        limits = ["第 %d 轮编辑，详细对照见 DIFF.md。" % len(store.entries["versions"])]
        result = refresh(args.out, args.input, deck_path, previous, applied,
                         args.reason, case, limits)
        print(json.dumps({"status": result.get("status"), "slides": result.get("slide_count"),
                          "version": entry["version"], "applied": applied,
                          "skipped": [x for x in log if x.get("result") not in ("已应用",)]},
                         ensure_ascii=False))
        return 0
    except Exception as error:
        traceback.print_exc()
        print(json.dumps({"status": "failed", "reason": str(error)}, ensure_ascii=False))
        return 3


if __name__ == "__main__":
    sys.exit(main())
