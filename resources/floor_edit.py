#!/usr/bin/env python3
"""Baseline for the edit path: deliver the starting deck untouched, immediately.

If the engine dies later, the case still has an openable, editable deck in
`/app/output` plus a result.json that says exactly what it is.  An untouched
deck is a real delivery (the audience asked for edits, not for a broken file),
and calling it "the starting point, unedited" is honest; calling it "done" would
not be.
"""
import argparse
import json
import os
import shutil
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import edit_compile as ec
import pptx_read as read_mod


def _dump(path, data):
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
        fh.write("\n")


def run(input_dir, out_dir, work_dir):
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(work_dir, exist_ok=True)
    case = ec.read_case(input_dir)
    contract = case.get("output_contract") or {}
    deck_path = ec.find_deck(input_dir, out_dir)

    if not deck_path:
        # nothing to edit: fall back to the build baseline, which makes a skeleton
        subprocess.run([sys.executable, os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                                     "floor.py"),
                        "--input", input_dir, "--out", out_dir, "--work", work_dir])
        return {"baseline": "build", "slides": 0}

    target = os.path.join(out_dir, "deck.pptx")
    shutil.copyfile(deck_path, target)
    try:
        deck = read_mod.read_deck(target)
        count, size = deck["count"], deck["slide_size"]
    except Exception:
        count, size = 0, (None, None)

    with open(os.path.join(out_dir, "LIMITS.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("# 限制与未完成\n\n"
                 "- 这是**基线交付**：输入里的起始 deck 原样复制，还没有执行任何编辑。\n"
                 "- 若正式结果里 `status` 仍为 `partial`，说明编辑层没有跑完，请看 "
                 "`REPORT.md` 与 `CHECKS.json`。\n")

    artifacts = {}
    for key in contract:
        if key in ("deck", "presentation", "pptx"):
            artifacts[key] = "deck.pptx"
        elif key == "status":
            continue
    artifacts.setdefault("deck", "deck.pptx")

    result = {
        "case_id": case.get("case_id") or os.path.basename(os.path.abspath(input_dir)),
        "status": "partial",
        "status_reason": "基线：起始 deck 已原样交付，编辑层尚未完成",
        "mode": "edit",
        "slide_count": count,
        "artifacts": artifacts,
        "limits": ["基线交付，未经编辑"],
        "uncertainty": [],
        "preview": {"mode": "unavailable"},
    }
    _dump(os.path.join(out_dir, "result.json"), result)
    return {"baseline": "copy", "slides": count,
            "slide_size": [round(x, 2) if x else None for x in size]}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default="/input")
    parser.add_argument("--out", default="/app/output")
    parser.add_argument("--work", default="/app/work")
    args = parser.parse_args()
    print(json.dumps(run(args.input, args.out, args.work), ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
