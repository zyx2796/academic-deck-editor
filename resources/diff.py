#!/usr/bin/env python3
"""Per-slide diff between two versions of a deck.

The scoring asks for a diff a stranger can check ("逐页 diff"), so this compares
*content*, not bytes: what the slide said before, what it says now, which numbers
appeared or disappeared, which pages were added, removed or moved.  Numbers are
compared as strings exactly as they appear, because "18.6 → 18.60" is a change
worth seeing even though no reader would call it a different value.
"""
import re

import pptx_read as pr

# a number, not the digits inside a gene name: "P2ry12" carries no measurement
NUM = re.compile(r"(?<![0-9A-Za-z.])\d+(?:\.\d+)?(?![0-9A-Za-z])")
WORD = re.compile(r"[0-9A-Za-z\u4e00-\u9fff]+")


def _norm(text):
    return re.sub(r"\s+", " ", str(text or "")).strip()


CHROME = ("ftr", "sldNum", "dt")


def _content_shapes(slide):
    """Everything except footer / slide number / date: pagination is not content."""
    return [s for s in slide["shapes"] if s.get("ph_type") not in CHROME]


def _slide_text(slide):
    return _norm(" ".join(s.get("text") or "" for s in _content_shapes(slide)))


def numbers(text):
    out = []
    for raw in NUM.findall(str(text or "")):
        out.append(raw)
    return out


def _key(slide):
    """Identity across versions: the title, normalised."""
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", (slide.get("title") or "").lower())[:48]


def _match(old, new):
    """Pair slides between versions by title first, position second."""
    pairs, used = [], set()
    for i, slide in enumerate(old):
        k = _key(slide)
        hit = next((j for j, other in enumerate(new)
                    if j not in used and k and _key(other) == k), None)
        if hit is not None:
            used.add(hit)
            pairs.append((i, hit))
    rest_old = [i for i in range(len(old)) if i not in {p[0] for p in pairs}]
    rest_new = [j for j in range(len(new)) if j not in used]
    for i, j in zip(rest_old, rest_new):
        pairs.append((i, j))
    pairs.sort()
    return pairs


def compare(before, after):
    """`before`/`after` are pptx_read deck dicts.  Returns a diff document."""
    old, new = before["slides"], after["slides"]
    pairs = _match(old, new)
    matched_old = {i for i, _ in pairs}
    matched_new = {j for _, j in pairs}

    slides = []
    for i, j in pairs:
        a, b = old[i], new[j]
        na, nb = numbers(_slide_text(a)), numbers(_slide_text(b))
        slides.append({
            "from_index": i + 1, "to_index": j + 1,
            "title_before": _norm(a["title"]), "title_after": _norm(b["title"]),
            "title_changed": _norm(a["title"]) != _norm(b["title"]),
            "moved": i != j,
            "chars_before": len(_slide_text(a)), "chars_after": len(_slide_text(b)),
            "numbers_before": na, "numbers_after": nb,
            "numbers_added": [n for n in nb if n not in na],
            "numbers_removed": [n for n in na if n not in nb],
            "notes_changed": _norm(a["notes"]) != _norm(b["notes"]),
            "body_before": [_norm(s.get("text")) for s in _content_shapes(a)
                            if s.get("text", "").strip()],
            "body_after": [_norm(s.get("text")) for s in _content_shapes(b)
                           if s.get("text", "").strip()],
            "role_before": a["role"], "role_after": b["role"],
            "empty_after": not _slide_text(b).strip(),
        })

    added = [{"index": j + 1, "title": _norm(new[j]["title"])}
             for j in range(len(new)) if j not in matched_new]
    removed = [{"index": i + 1, "title": _norm(old[i]["title"])}
               for i in range(len(old)) if i not in matched_old]

    changed = [s for s in slides
               if s["title_changed"] or s["numbers_added"] or s["numbers_removed"]
               or s["notes_changed"] or s["chars_before"] != s["chars_after"]]

    return {
        "slides_before": len(old), "slides_after": len(new),
        "added": added, "removed": removed, "slides": slides,
        "changed": len(changed), "unchanged": len(slides) - len(changed),
        "numbers_added": sorted({n for s in slides for n in s["numbers_added"]}),
        "numbers_removed": sorted({n for s in slides for n in s["numbers_removed"]}),
        "empty_pages": [s["to_index"] for s in slides if s["empty_after"]],
    }


def to_markdown(diff, label_before="before", label_after="after"):
    lines = ["# 逐页 diff", "",
             "%s %d 页 → %s %d 页；改动 %d 页，未改 %d 页。"
             % (label_before, diff["slides_before"], label_after,
                diff["slides_after"], diff["changed"], diff["unchanged"]), ""]
    if diff["added"]:
        lines.append("新增页：" + "、".join("第 %d 页「%s」" % (a["index"], a["title"][:40])
                                          for a in diff["added"]))
        lines.append("")
    if diff["removed"]:
        lines.append("删除页：" + "、".join("第 %d 页「%s」" % (r["index"], r["title"][:40])
                                          for r in diff["removed"]))
        lines.append("")
    lines += ["| 页 | 标题（前 → 后） | 字数 | 数字变化 | 备注 |", "|---|---|---|---|---|"]
    for s in diff["slides"]:
        title = s["title_before"][:34] or "（空）"
        if s["title_changed"]:
            title = "%s → %s" % (title, s["title_after"][:34] or "（空）")
        nums = []
        if s["numbers_added"]:
            nums.append("+" + ",".join(s["numbers_added"]))
        if s["numbers_removed"]:
            nums.append("-" + ",".join(s["numbers_removed"]))
        lines.append("| %d→%d | %s | %d→%d | %s | %s |" % (
            s["from_index"], s["to_index"], title.replace("|", "/"),
            s["chars_before"], s["chars_after"], " ".join(nums) or "—",
            "改" if s["notes_changed"] else "—"))
    if diff["empty_pages"]:
        lines += ["", "⚠ 以下页面改动后没有文字：%s" % diff["empty_pages"]]
    return "\n".join(lines) + "\n"
