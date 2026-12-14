#!/usr/bin/env python3
"""One ruler for both sides of the A/B.

The floor layer and the full pipeline are measured by the same function, from
the files each of them actually left on disk.  Nothing here inspects in-memory
state, so the numbers in AB.md can be reproduced by pointing this module at any
output directory.
"""
import json
import os

import pptx_read as read_mod

METRICS = (
    ("slides", "页数", "higher"),
    ("empty_pages", "空页数", "lower"),
    ("notes_coverage", "备注覆盖（每页都有讲稿）", "higher"),
    ("evidence_coverage", "页级证据覆盖率", "higher"),
    ("numbers_untraceable", "材料里查不到的数字", "lower"),
    ("template_parts_changed", "被改动的母版/版式/主题部件", "lower"),
    ("picture_bad", "宽高比被改变的图片", "lower"),
    ("checks_passed", "自检通过项", "higher"),
    ("errors", "error 级问题", "lower"),
    ("deliverables", "交付文件数", "higher"),
)


def measure(out_dir):
    out = dict.fromkeys([key for key, _, _ in METRICS], 0)
    out["slides"] = 0
    out["notes_coverage"] = 0.0
    out["evidence_coverage"] = 0.0
    if not os.path.isdir(out_dir):
        return out

    result = _json(os.path.join(out_dir, "result.json"))
    deck_path = os.path.join(out_dir, "deck.pptx")
    if os.path.isfile(deck_path):
        try:
            deck = read_mod.read_deck(deck_path)
            out["slides"] = deck["count"]
            out["empty_pages"] = len([s for s in deck["slides"]
                                      if not any((x.get("text") or "").strip()
                                                 for x in s["shapes"])])
            if deck["count"]:
                out["notes_coverage"] = round(
                    len([s for s in deck["slides"] if s["notes"].strip()]) / deck["count"], 3)
        except Exception:
            pass
    else:
        out["slides"] = int(result.get("slide_count") or 0)

    evidence = _json(os.path.join(out_dir, "EVIDENCE_MAP.json"))
    out["evidence_coverage"] = _coverage(evidence)

    checks = _json(os.path.join(out_dir, "CHECKS.json"))
    out["checks_passed"] = int(checks.get("passed") or 0)
    out["errors"] = int(checks.get("errors") or 0)
    for item in checks.get("checks") or []:
        if item.get("id") == "numbers_traceable" and not item.get("ok"):
            detail = str(item.get("detail") or "")
            out["numbers_untraceable"] = detail.count("，") + 1 if "：" in detail else 1
        if item.get("id") == "template_parts_unchanged" and not item.get("ok"):
            out["template_parts_changed"] = str(item.get("detail") or "").count(",") + 1
        if item.get("id") == "picture_aspect_preserved" and not item.get("ok"):
            out["picture_bad"] = str(item.get("detail") or "").count("；") + 1

    out["deliverables"] = len([name for name in os.listdir(out_dir)
                               if os.path.isfile(os.path.join(out_dir, name))])
    return out


def _coverage(evidence):
    """Share of page lines that carry a locator into the material.

    Both evidence writers put the locator next to the claim and next to each
    bullet, so one rule covers the edit and the build pipeline.
    """
    if not evidence:
        return 0.0
    if isinstance(evidence.get("coverage"), (int, float)):
        return round(float(evidence["coverage"]), 3)
    total = matched = 0
    for slide in evidence.get("slides") or []:
        lines = []
        claim = slide.get("claim_source") or {}
        if claim:
            lines.append(claim)
        for bullet in slide.get("bullets") or []:
            if isinstance(bullet, dict) and (bullet.get("locator") or bullet.get("match")):
                lines.append(bullet)
        if not lines and slide.get("claim"):
            total += 1
            continue
        for line in lines:
            total += 1
            if (line.get("locator") or "").strip() and line.get("match") != "unmatched":
                matched += 1
    return round(matched / total, 3) if total else 0.0


def _json(path):
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, encoding="utf-8") as fh:
            return json.load(fh)
    except ValueError:
        return {}
