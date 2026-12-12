#!/usr/bin/env python3
"""Page-level evidence for a deck that already exists.

When the skill builds a deck from a paper it knows where every sentence came
from.  When it *edits* someone's deck it does not -- so the locator has to be
recovered: each line on each page is matched back to the source material and gets
the line range (markdown), page number (pdf) or paragraph number (docx) it came
from.  A line that cannot be found is reported as `unmatched`, never given a
made-up locator.
"""
import difflib
import re

WORD = re.compile(r"[0-9A-Za-z\u4e00-\u9fff]+")


def _key(text):
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", str(text or "").lower())


def _tokens(text):
    return WORD.findall(str(text or "").lower())


def build_index(blocks):
    """`blocks` come from scan.scan(); keep the ones that carry a locator."""
    out = []
    for block in blocks or []:
        locator = block.get("locator") or block.get("path")
        text = block.get("text") or ""
        if not locator or not text.strip():
            continue
        out.append({"locator": locator, "text": text, "key": _key(text),
                    "tokens": set(_tokens(text)),
                    "kind": block.get("kind") or "text",
                    "section": block.get("section") or ""})
    return out


def _verdict(score):
    """A rewording is not a quotation.  Say which one it is."""
    if score >= 0.95:
        return "exact"
    if score >= 0.78:
        return "rewritten"
    return "approximate"


def locate(line, index, threshold=0.55):
    """Best locator for one line, or None.  Returns (locator, quote, score)."""
    needle = _key(line)
    if not needle or not index:
        return None
    tokens = set(_tokens(line))

    best = None
    for item in index:
        if not item["key"]:
            continue
        if needle and needle in item["key"]:
            score = 1.0
        elif item["key"] and item["key"] in needle and len(item["key"]) > 12:
            score = 0.95
        else:
            overlap = len(tokens & item["tokens"])
            denom = max(1, min(len(tokens), len(item["tokens"])))
            score = overlap / denom
            if score < threshold:
                continue
            score = min(0.9, score)
        if best is None or score > best[2]:
            best = (item["locator"], item["text"], score)
    if best is None:
        return None
    return best


def map_deck(deck, blocks, material_text=""):
    """One evidence entry per slide: each line with its locator or `unmatched`."""
    index = build_index(blocks)
    flat = _key(material_text)
    slides = []
    for slide in deck["slides"]:
        lines, unmatched = [], []
        for shape in slide["shapes"]:
            text = (shape.get("text") or "").strip()
            if not text or shape.get("ph_type") in ("ftr", "sldNum", "dt"):
                continue
            # a "deck meta" line (audience / source list) is furniture, not a claim
            name = (shape.get("name") or "").lower()
            if shape.get("ph_type") in ("subTitle", "subtitle") or \
                    "meta" in name or "subtitle" in name:
                continue
            for part in [chunk for chunk in text.split("\n") if chunk.strip()]:
                hit = locate(part, index)
                if hit:
                    lines.append({"line": part, "locator": hit[0],
                                  "quote": hit[1][:240], "score": round(hit[2], 2),
                                  "match": _verdict(hit[2])})
                elif flat and _key(part) and _key(part) in flat:
                    lines.append({"line": part, "locator": "材料原文",
                                  "quote": part[:240], "score": 1.0, "match": "exact"})
                else:
                    unmatched.append(part)
        covered = len(lines)
        total = covered + len(unmatched)
        slides.append({
            "slide": slide["index"], "role": slide["role"], "title": slide["title"],
            "layout": slide["layout"],
            "evidence": lines, "unmatched": unmatched,
            "coverage": round(covered / total, 2) if total else 1.0,
            "rewritten": len([e for e in lines if e["match"] in ("rewritten", "approximate")]),
            "notes": slide.get("notes", ""),
        })
    exact = sum(len([e for e in s["evidence"] if e["match"] == "exact"]) for s in slides)
    rew = sum(len([e for e in s["evidence"] if e["match"] != "exact"]) for s in slides)
    return {
        "slides": slides,
        "coverage": round(sum(s["coverage"] for s in slides) / len(slides), 3) if slides else 0.0,
        "exact_lines": exact,
        "rewritten_lines": rew,
        "unmatched_lines": sum(len(s["unmatched"]) for s in slides),
    }


def to_markdown(evidence, deck_path=""):
    lines = ["# 页级证据映射", ""]
    if deck_path:
        lines += ["文件：`%s`" % deck_path, ""]
    lines += ["总体覆盖率 %d%%，其中逐字命中 %d 行、改写后仍可追溯 %d 行、未匹配 %d 行。"
              % (round(evidence["coverage"] * 100), evidence.get("exact_lines", 0),
                 evidence.get("rewritten_lines", 0), evidence["unmatched_lines"]), ""]
    for slide in evidence["slides"]:
        lines += ["## 第 %d 页（%s）%s" % (slide["slide"], slide["role"],
                                         slide["title"][:60]), ""]
        if not slide["evidence"] and not slide["unmatched"]:
            lines += ["_本页没有文字。_", ""]
            continue
        lines += ["| 页面文字 | 定位 | 材料原句 | 匹配 |", "|---|---|---|---|"]
        for item in slide["evidence"]:
            lines.append("| %s | `%s` | %s | %s |" % (
                item["line"][:60].replace("|", "/"), item["locator"],
                item["quote"][:70].replace("|", "/").replace("\n", " "), item["match"]))
        for line in slide["unmatched"]:
            lines.append("| %s | — | _材料中未找到_ | unmatched |" %
                         line[:60].replace("|", "/"))
        lines.append("")
    return "\n".join(lines) + "\n"
