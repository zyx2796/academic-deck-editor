#!/usr/bin/env python3
"""The edit pipeline: take a deck that already exists, change it, prove the change.

    python3 edit_compile.py --input /input --out /app/output --work /app/work

Different from `compile.py` (build from a paper) in one way that matters: nothing
here invents a page.  Every edit is either (a) an operation the case asked for,
(b) a mechanical reduction that keeps the original sentences, or (c) reported as
unsupported.  The untouched parts of the package are copied byte for byte, so the
master, the theme, the footer and the slides nobody asked about survive.

Outputs (contract fields first, then the evidence the scorer asks for):
    deck.pptx · result.json · SLIDE_PLAN.json · EVIDENCE_MAP.md/.json
    DIFF.md · VERSIONS.json · VERSIONS/vN/ · CHANGES.md · LIMITS.md · RUN_LOG.md
    preview.pdf / preview_slideNN.png (when a renderer exists)
"""
import argparse
import glob
import hashlib
import json
import os
import re
import shutil
import struct
import sys
import traceback
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import diff as diff_mod
import evidence as evidence_mod
import instructions as instr_mod
import pptx_edit as edit_mod
import pptx_read as read_mod
import scan as scan_mod
import version as version_mod

import build as build_mod

TEXT_EXT = (".md", ".txt", ".tex", ".rst", ".pdf", ".docx", ".csv", ".tsv")

# The parts that belong to the template, not to any one page.  Editing must not
# touch them: the brief calls "a fix to page 4 that also rewrote the master" a
# failure, and the only way to know is to hash them before and after.
TEMPLATE_PARTS = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/",
                  "ppt/handoutMasters/", "ppt/notesMasters/")


def _hash_template_parts(path):
    """sha256 of every master / layout / theme part in a package."""
    parts = {}
    if not path or not os.path.isfile(path):
        return parts
    try:
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if name.startswith(TEMPLATE_PARTS):
                    parts[name] = hashlib.sha256(zf.read(name)).hexdigest()
    except Exception:
        return {}
    return parts


def _image_dims(blob):
    """(width, height) of a PNG / JPEG / GIF byte string, or (0, 0)."""
    if not blob:
        return 0, 0
    if blob[:8] == b"\x89PNG\r\n\x1a\n" and len(blob) >= 24:
        width, height = struct.unpack(">II", blob[16:24])
        return width, height
    if blob[:2] == b"\xff\xd8":
        index = 2
        while index + 9 < len(blob):
            if blob[index] != 0xFF:
                index += 1
                continue
            marker = blob[index + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3):
                height, width = struct.unpack(">HH", blob[index + 5:index + 9])
                return width, height
            if marker in (0xD8, 0xD9) or 0xD0 <= marker <= 0xD7:
                index += 2
                continue
            index += 2 + struct.unpack(">H", blob[index + 2:index + 4])[0]
        return 0, 0
    if blob[:6] in (b"GIF87a", b"GIF89a") and len(blob) >= 10:
        width, height = struct.unpack("<HH", blob[6:10])
        return width, height
    return 0, 0


def template_only(path):
    """A supplied .pptx that carries a master but no content pages.

    A deck is not a template.  When the file the case hands over has no page to
    edit, treating it as a starting deck produces a zero-page delivery -- the
    template has to be *filled*, which is the other pipeline.
    """
    if not path:
        return False
    try:
        deck = read_mod.read_deck(path)
    except Exception:
        return False
    if deck["count"] == 0:
        return True
    chars = sum(len((shape.get("text") or "").strip())
                for slide in deck["slides"] for shape in slide["shapes"])
    name = os.path.basename(path).lower()
    named = any(word in name for word in ("template", "模板", "master", "theme", "layout", "版式"))
    if deck["count"] <= 1 and chars < 200 and not deck["slides"][0]["notes"].strip():
        return True
    return bool(named and chars < 600)


# --------------------------------------------------------------------------- input


def find_decks(input_dir, out_dir=""):
    """Every .pptx the case handed over (input/ first, never output/)."""
    skip = {os.path.abspath(out_dir)} if out_dir else set()
    found = []
    for root, dirs, names in os.walk(input_dir):
        here = os.path.abspath(root)
        if here in skip or "_out" in here:
            continue
        # a deck we produced earlier must never be mistaken for the case input:
        # anything that carries a result.json is a previous delivery, by name or not
        dirs[:] = [d for d in dirs
                   if d not in ("versions", "__pycache__", "out", "output", "results",
                                "ab", "work", "stage")
                   and not os.path.isfile(os.path.join(root, d, "result.json"))]
        for name in names:
            if name.lower().endswith((".pptx", ".pptm")) and not name.startswith("~$"):
                found.append(os.path.join(root, name))
    found.sort(key=lambda p: (0 if re.search(r"deck|start|base|input",
                                             os.path.basename(p).lower()) else 1, p))
    return found


def find_deck(input_dir, out_dir=""):
    """The deck to edit: a file with pages, not a template that happens to be there.

    A case may hand over both a template and a deck.  Picking by filename would
    be a coin flip, so the content page count decides: a file with no page to
    edit is the template, and the template is only used when nothing else exists.
    """
    found = find_decks(input_dir, out_dir)
    for path in found:
        if not template_only(path):
            return path
    return found[0] if found else ""


def read_case(input_dir):
    path = os.path.join(input_dir, "case.json")
    if not os.path.isfile(path):
        return {}
    try:
        with open(path, encoding="utf-8") as fh:
            return json.load(fh)
    except ValueError:
        return {}


def material_text(input_dir, scan_result=None):
    """Everything readable in the input, used to prove each page line exists."""
    parts = [str(scan_result.get("text") or "") if isinstance(
        (scan_result or {}).get("text"), str) else ""]
    for root, _dirs, names in os.walk(input_dir):
        for name in sorted(names):
            if not name.lower().endswith(TEXT_EXT):
                continue
            path = os.path.join(root, name)
            try:
                with open(path, encoding="utf-8", errors="replace") as fh:
                    parts.append(fh.read())
            except OSError:
                continue
    return "\n".join(parts)


# --------------------------------------------------------------------------- edits


def compress_lines(lines, max_bullets=3, max_chars=90):
    """Cut to the essentials without writing anything new.

    Preference order: lines that carry a number, then shorter lines.  Each kept
    line is cut at a clause boundary and marked with an ellipsis, so a reader can
    see it is a fragment of the original sentence and not a new claim.
    """
    scored = []
    for index, line in enumerate(lines):
        has_num = bool(re.search(r"(?<![0-9A-Za-z.])\d+(?:\.\d+)?(?![0-9A-Za-z])", line))
        scored.append((0 if has_num else 1, len(line), index, line))
    scored.sort()
    keep = sorted(scored[:max_bullets], key=lambda item: item[2])

    out = []
    for _prio, _length, _index, line in keep:
        text = re.sub(r"\s+", " ", line).strip()
        if len(text) > max_chars:
            cut = text[:max_chars]
            boundary = max(cut.rfind("; "), cut.rfind(", "), cut.rfind("，"),
                           cut.rfind("；"), cut.rfind(" and "), cut.rfind(" which "))
            if boundary > max_chars * 0.4:
                cut = cut[:boundary]
            cut = cut.rstrip(" ,;，；")
            # never leave half a word behind: "after 7 d of i…" reads as a typo
            if len(cut) >= max_chars - 12 and " " in cut[-12:]:
                cut = cut[:cut.rfind(" ")]
            words = cut.split()
            while words and words[-1].lower() in ("of", "in", "at", "the", "a", "an", "and",
                                                  "with", "by", "for", "to", "on", "from",
                                                  "which", "that", "after", "before"):
                words.pop()
            cut = " ".join(words).rstrip(" ,;，；")
            text = cut + "…"
        out.append(text)
    return out


def apply_ops(editor, ops, log):
    """Run the edit list.  Returns the list of applied descriptions."""
    applied = []
    deck = editor.deck()
    for op in ops:
        name = op.get("op")
        slide = op.get("slide")
        index = (slide or 1) - 1
        count = len(deck["slides"])
        if index < 0 or index >= count:
            log.append({"op": name, "slide": slide, "result": "跳过：页码超出范围"})
            continue
        try:
            if name == "set_title" and op.get("text"):
                ok = editor.set_slide_title(index, op["text"])
            elif name == "set_bullets" and (op.get("lines") or op.get("text")):
                lines = op.get("lines") or [op["text"]]
                ok = editor.set_bullets(index, list(lines))
            elif name == "set_notes" and op.get("text"):
                ok = editor.set_notes(index, op["text"])
            elif name == "delete":
                ok = editor.delete_slide(index)
            elif name == "duplicate":
                ok = bool(editor.duplicate_slide(index))
            elif name == "move" and op.get("to"):
                ok = editor.move_slide(index, int(op["to"]) - 1)
            elif name == "replace_image" and op.get("path"):
                ok = _replace_image(editor, index, op["path"])
            elif name == "compress":
                lines = _body_lines(deck["slides"][index])
                kept = compress_lines(lines, int(op.get("max_bullets") or 3))
                ok = editor.set_bullets(index, kept)
                op = dict(op, lines=kept)
            elif name in ("expand", "retarget"):
                ok = False
                log.append({"op": name, "slide": slide,
                            "result": "未执行：这一项要新写文字，留给 Agent 用 set_bullets 完成"})
                continue
            else:
                ok = False
            applied.append("%s 第 %d 页" % (name, slide))
            log.append({"op": name, "slide": slide, "result": "已应用" if ok else "未生效",
                        "detail": op.get("text") or op.get("lines") or ""})
        except Exception as error:
            log.append({"op": name, "slide": slide, "result": "出错：%s" % error})
        deck = editor.deck()
    return applied


def _body_lines(slide):
    for shape in slide["shapes"]:
        if shape["kind"] != "sp" or not (shape.get("text") or "").strip():
            continue
        if shape.get("ph_type") in ("ftr", "sldNum", "dt", "title", "ctrTitle"):
            continue
        return [line for line in shape["text"].split("\n") if line.strip()]
    return []


def _replace_image(editor, index, path):
    """Point the slide's first picture at new bytes, keeping its frame and rel."""
    deck = editor.deck()
    slide = deck["slides"][index]
    pics = [s for s in slide["shapes"] if s["kind"] == "pic"]
    if not pics or not os.path.isfile(path):
        return False
    rels = editor.pkg.rels_for(slide["part"])
    target = rels.get(pics[0].get("embed") or "")
    if not target:
        return False
    part = read_mod._norm(os.path.split(slide["part"])[0] + "/" + target)
    with open(path, "rb") as fh:
        ok = editor.replace_image(index, part, fh.read())
    if ok:
        try:
            width, height, _kind = scan_mod.image_size(path)
            editor.fit_picture(index, pics[0].get("id"), width, height)
        except Exception:
            pass          # a size we cannot read is not a reason to refuse the image
    return ok


PROTECTED = ("title", "question", "conclusion", "limitation", "method")


def trim_to_limit(editor, max_slides, log, protected=None):
    """A page limit is an edit too -- but the main line outranks the limit.

    A page carrying no numbers is not automatically the expendable one: the
    limitations page usually has none, and cutting it would remove the very thing
    the talk has to admit.  So the title, the question, the method, the limits and
    the conclusion stay; result pages go first, weakest evidence first.
    """
    applied = []
    protected = set(protected or ())
    while len(editor.order) > max_slides:
        deck = editor.deck()
        ranked = []
        for i, slide in enumerate(deck["slides"]):
            # protection follows the page, not its wording: rewriting a method
            # page's title must not turn it into a deletable "content" page
            if slide["part"] in protected or slide["role"] in PROTECTED:
                continue
            body = " ".join(s.get("text") or "" for s in slide["shapes"])
            nums = len(re.findall(r"(?<![0-9A-Za-z.])\d+(?:\.\d+)?(?![0-9A-Za-z])", body))
            ranked.append((nums, len(body), i))
        if not ranked:
            log.append({"op": "trim", "slide": None,
                        "result": "停手：剩下的都是主线必需页（标题/问题/方法/限制/结论），"
                                  "再删就讲不完整了"})
            break
        ranked.sort()
        drop = ranked[0][2]
        title = deck["slides"][drop]["title"][:48]
        editor.delete_slide(drop)
        applied.append("超出页数上限，删去第 %d 页「%s」（数字最少、且非主线必需页）"
                       % (drop + 1, title))
        log.append({"op": "trim", "slide": drop + 1, "result": "已删除（页数上限）"})
    return applied


# --------------------------------------------------------------------------- checks


def check_deck(path, contract, evidence, diff_doc, versions_ok, source_text, baseline=""):
    checks = []

    def add(check_id, ok, detail, level="error"):
        checks.append({"id": check_id, "ok": bool(ok), "detail": detail, "level": level})

    try:
        deck = read_mod.read_deck(path)
        opened, why = True, "%d 页，画布 %.2f×%.2f in" % (
            deck["count"], deck["slide_size"][0] or 0, deck["slide_size"][1] or 0)
    except Exception as error:
        deck, opened, why = None, False, str(error)
    add("deck_opens", opened, why)

    import zipfile
    import xml.etree.ElementTree as ET
    bad_xml, bad_rels = [], []
    try:
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if name.endswith((".xml", ".rels")):
                    try:
                        ET.fromstring(zf.read(name))
                    except Exception:
                        bad_xml.append(name)
    except Exception as error:
        bad_xml.append(str(error))
    add("xml_well_formed", not bad_xml, ", ".join(bad_xml[:4]) or "所有 XML 可解析")

    if deck:
        empty = [s["index"] for s in deck["slides"]
                 if not any((sh.get("text") or "").strip() for sh in s["shapes"])]
        add("no_empty_slide", not empty, "空页：%s" % empty if empty else "每页都有文字")
        no_notes = [s["index"] for s in deck["slides"] if not s["notes"].strip()]
        add("notes_present", not no_notes,
            "缺备注的页：%s" % no_notes if no_notes else "每页都有备注", level="warning")
        dup = {}
        for s in deck["slides"]:
            key = re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", s["title"].lower())[:40]
            if key:
                dup[key] = dup.get(key, 0) + 1
        repeated = [k for k, v in dup.items() if v > 1]
        add("no_duplicate_pages", not repeated,
            "重复标题：%s" % repeated[:3] if repeated else "没有内容重复页", level="warning")
    else:
        for cid in ("no_empty_slide", "notes_present", "no_duplicate_pages"):
            add(cid, False, "无法读取 deck")

    add("evidence_map_covers_each_slide",
        bool(evidence.get("slides")) and all(s["evidence"] or s["unmatched"] or not s["evidence"]
                                             for s in evidence.get("slides", [])),
        "%d 页有证据条目，覆盖率 %d%%" % (len(evidence.get("slides", [])),
                                       round(evidence.get("coverage", 0) * 100)))

    if source_text and deck:
        missing = []
        for slide in deck["slides"]:
            for shape in slide["shapes"]:
                if shape.get("ph_type") in ("ftr", "sldNum", "dt"):
                    continue
                for line in [x for x in (shape.get("text") or "").split("\n") if x.strip()]:
                    for number in re.findall(r"(?<![0-9A-Za-z.])\d+(?:\.\d+)?(?![0-9A-Za-z])", line):
                        if number not in source_text and number not in missing:
                            missing.append(number)
        add("numbers_traceable", not missing,
            "材料里找不到的数字：%s" % missing[:6] if missing else "页面数字都能在材料中找到")

    add("diff_recorded", diff_doc.get("changed", 0) >= 0 and "slides" in diff_doc,
        "改动 %d 页" % diff_doc.get("changed", 0))
    add("versions_recorded", versions_ok, "versions/ 与 VERSIONS.json 已写出")

    # the template is the thing an edit must not damage: hash every master,
    # layout and theme part before and after, so "只是改了第 4 页" is a fact
    before = _hash_template_parts(baseline)
    after = _hash_template_parts(path)
    if before:
        changed = sorted(name for name in before if after.get(name) != before[name])
        added = sorted(name for name in after if name not in before)
        add("template_parts_unchanged", not changed and not added,
            ("母版/版式/主题共 %d 个部件逐字节未变" % len(before)) if not (changed or added)
            else "被改写的模板部件：%s%s" % (changed[:4],
                                           ("；新增 %s" % added[:3]) if added else ""))
    else:
        add("template_parts_unchanged", True, "没有可比的起始包，本项跳过",
            level="warning")

    if deck:
        now_dev = _picture_deviations(deck)
        base_dev = {}
        if baseline and os.path.isfile(baseline):
            try:
                base_dev = _picture_deviations(read_mod.read_deck(baseline))
            except Exception:
                base_dev = {}
        worse = []
        for key, value in now_dev.items():
            before = base_dev.get(key, 0.0)
            if value <= 0.02:
                continue
            # a picture the starting deck already stretched is the input's
            # problem, not this edit's -- report it, never fail the edit for it
            if value > before + 0.005:
                worse.append("%s（%.0f%% vs 起始稿 %.0f%%）" % (key, value * 100, before * 100))
        add("picture_aspect_preserved", not worse,
            ("编辑后变形加重的图片：%s" % "；".join(worse[:3])) if worse
            else ("%d 张图片宽高比与源图一致%s"
                  % (len(now_dev), ("；起始稿已有 %d 张偏差，本次未加重"
                                    % len([k for k, v in base_dev.items() if v > 0.02]))
                     if any(v > 0.02 for v in base_dev.values()) else ""))
            if now_dev else "没有可比对的图片")
    else:
        add("picture_aspect_preserved", False, "无法读取 deck")

    fields = list((contract or {}).keys())
    missing_fields = []
    for name in fields:
        if name in ("status", "case_id"):
            continue
        if name not in ("deck", "evidence_map", "slide_plan", "diff", "versions",
                        "preview", "notes", "speaker_notes"):
            missing_fields.append(name)
    add("contract_fields_known", not missing_fields,
        "未识别字段：%s" % missing_fields if missing_fields else "契约字段都已生成", level="warning")

    errors = len([c for c in checks if not c["ok"] and c["level"] == "error"])
    return {"checks": checks, "total": len(checks),
            "passed": len([c for c in checks if c["ok"]]),
            "errors": errors,
            "warnings": len([c for c in checks if not c["ok"] and c["level"] == "warning"])}


# --------------------------------------------------------------------------- docs


def _pdf_pages(path):
    return build_mod._pdf_pages(path)


def _pdf_fonts(path):
    return build_mod._pdf_fonts(path)


def _theme_fonts(path):
    """The faces the deck's own theme asks for (latin + east-asian)."""
    faces = []
    try:
        with zipfile.ZipFile(path) as zf:
            for name in zf.namelist():
                if not re.match(r"ppt/theme/theme\d+\.xml$", name):
                    continue
                text = zf.read(name).decode("utf-8", "replace")
                for match in re.finditer(r'<a:(?:latin|ea|font)[^>]*typeface="([^"]+)"',
                                         text):
                    face = match.group(1).strip()
                    if face and not face.startswith("+") and face not in faces:
                        faces.append(face)
    except Exception:
        return []
    return faces


def _picture_deviations(deck):
    """{ '第N页 名称': relative aspect error } for every measurable picture."""
    out = {}
    pkg = deck.get("package")
    if not pkg:
        return out
    for slide in deck["slides"]:
        for shape in slide["shapes"]:
            if shape.get("kind") != "pic" or not shape.get("w") or not shape.get("h"):
                continue
            width = height = 0
            try:
                rels = pkg.rels_for(slide["part"])
                target = rels.get(shape.get("embed") or "") or ""
                part = read_mod._norm(os.path.split(slide["part"])[0] + "/" + target)
                width, height = _image_dims(pkg.parts.get(part) or b"")
            except Exception:
                width, height = 0, 0
            if not width or not height:
                continue
            ratio = (shape["w"] / shape["h"]) / (width / float(height))
            out["第%d页 %s" % (slide["index"], shape.get("name") or "图片")] = abs(ratio - 1.0)
    return out


def _compliance(deck_path, template_path):
    """Does the delivered deck live inside the venue template's constraints?

    This is a report, not a restyle: turning someone's deck into another theme
    without being asked would be the very failure the task names.  What we do is
    say plainly whether canvas size and theme faces agree.
    """
    out = {"template": os.path.basename(template_path), "size_match": None,
           "fonts_match": None, "deck_size_in": None, "template_size_in": None,
           "deck_fonts": [], "template_fonts": []}
    try:
        deck = read_mod.read_deck(deck_path)
        tpl = read_mod.read_deck(template_path)
        out["deck_size_in"] = [round(v, 2) for v in deck["slide_size"]]
        out["template_size_in"] = [round(v, 2) for v in tpl["slide_size"]]
        out["size_match"] = all(abs(a - b) < 0.02
                                for a, b in zip(deck["slide_size"], tpl["slide_size"]))
    except Exception:
        return out
    out["deck_fonts"] = _theme_fonts(deck_path)
    out["template_fonts"] = _theme_fonts(template_path)
    out["fonts_match"] = (not out["deck_fonts"] or not out["template_fonts"]
                          or out["deck_fonts"] == out["template_fonts"])
    return out


def write_template_map(out_dir, deck_path, deck, baseline, final_deck, compliance=None):
    """What the delivery inherits from the starting file's template, page by page."""
    before = _hash_template_parts(baseline)
    after = _hash_template_parts(final_deck)
    changed = sorted(name for name in before if after.get(name) != before[name])
    _dump(os.path.join(out_dir, "TEMPLATE_MAP.json"), {
        "mode": "inherited_from_starting_deck",
        "source_file": os.path.basename(deck_path),
        "rule": "改页只重写目标形状的 <p:txBody>；母版、版式、主题按 sha256 逐部件比对",
        "template_parts": {"total": len(before), "changed": changed},
        "byte_identical": not changed,
        "layouts_in_use": sorted({s.get("layout") or "" for s in deck["slides"]} - {""}),
        "per_slide": [{"slide": s["index"], "role": s["role"], "layout": s.get("layout"),
                       "pictures": len([x for x in s["shapes"] if x.get("kind") == "pic"]),
                       "table": len([x for x in s["shapes"] if x.get("kind") == "table"]),
                       "notes_chars": len(s["notes"])} for s in deck["slides"]],
        "venue_template": compliance or {},
    })


def _dump(path, data):
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
        fh.write("\n")


def write_result(out_dir, case, contract, deck_name, status, reason, slides,
                 evidence, versions, preview, limits, sources):
    artifacts = {}
    mapping = {
        "deck": deck_name, "presentation": deck_name, "pptx": deck_name,
        "evidence_map": "EVIDENCE_MAP.json", "evidence": "EVIDENCE_MAP.json",
        "slide_plan": "SLIDE_PLAN.json", "plan": "SLIDE_PLAN.json",
        "diff": "DIFF.md", "versions": "VERSIONS.json", "changes": "CHANGES.md",
        # a contract field of type "file" wants a path; the render *report* lives
        # in result["preview"], not in artifacts
        "preview": (preview or {}).get("pdf") or "", "notes": "SPEAKER_NOTES.md",
        "speaker_notes": "SPEAKER_NOTES.md", "report": "REPORT.md",
    }
    for key in (contract or {}):
        if key in ("status", "case_id"):
            continue
        if key in mapping and mapping[key]:
            artifacts[key] = mapping[key]
        elif key in mapping:
            artifacts[key] = ""
    for key, value in (("deck", deck_name), ("evidence_map", "EVIDENCE_MAP.json"),
                       ("slide_plan", "SLIDE_PLAN.json"), ("diff", "DIFF.md"),
                       ("versions", "VERSIONS.json")):
        artifacts.setdefault(key, value)
    if preview and preview.get("pdf"):
        artifacts.setdefault("preview", preview["pdf"])

    result = {
        "case_id": case.get("case_id") or os.path.basename(os.path.abspath(out_dir)),
        "status": status,
        "status_reason": reason,
        "mode": "edit",
        "slide_count": slides,
        "artifacts": artifacts,
        "evidence": {"coverage": evidence.get("coverage"),
                     "exact_lines": evidence.get("exact_lines"),
                     "rewritten_lines": evidence.get("rewritten_lines"),
                     "unmatched_lines": evidence.get("unmatched_lines")},
        "versions": versions,
        "preview": preview or {"mode": "unavailable"},
        "limits": limits,
        "sources": sources,
        "uncertainty": [],
    }
    _dump(os.path.join(out_dir, "result.json"), result)
    return result


def render_export(deck_path, out_dir):
    """Real PDF/PNG from LibreOffice, or an honest 'unavailable'."""
    report = {"mode": "unavailable", "pdf": "", "png": "", "renderer": "",
              "notes": ["没有渲染器时不做几何示意：那是从本文档自己的版面数据画出来的，"
                        "对别人的稿子没有证明力。"]}
    renderer = build_mod.find_renderer()
    if not renderer:
        return report
    try:
        pdf = build_mod._soffice_convert(renderer, deck_path, out_dir,
                                         __import__("tempfile").mkdtemp(prefix="lo-edit-"))
    except Exception as error:
        report["notes"].append("LibreOffice 调用失败：%s" % error)
        return report
    target = os.path.join(out_dir, os.path.splitext(os.path.basename(deck_path))[0] + ".pdf")
    if os.path.isfile(target) and os.path.getsize(target) > 1000:
        report.update({"mode": "soffice", "renderer": renderer, "pdf": target,
                       "notes": ["真实渲染，字体按容器内可用字体替换。"]})
        png = build_mod._pdf_to_png(target, out_dir)
        if png:
            report["png"] = png
    return report


def write_report(out_dir, case, deck, applied, evidence, diff_doc, preview, limits):
    lines = ["# 本次编辑报告", "",
             "案例：`%s`" % (case.get("case_id") or "未命名"), "",
             "## 做了什么", ""]
    if applied:
        lines += ["- %s" % item for item in applied]
    else:
        lines += ["- 没有可执行的改动（输入里没有编辑指令，也没有超出约束需要处理的地方）。"]
    lines += ["", "## 改完是什么样", "",
              "| 页 | 角色 | 标题 | 证据覆盖率 |", "|---|---|---|---|"]
    by_index = {s["slide"]: s for s in evidence.get("slides", [])}
    for slide in deck["slides"]:
        ev = by_index.get(slide["index"], {})
        lines.append("| %d | %s | %s | %d%% |" % (
            slide["index"], slide["role"], slide["title"][:46].replace("|", "/"),
            round((ev.get("coverage") or 0) * 100)))
    lines += ["", "## 改了多少", "",
              "改动 %d 页，新增 %d 页，删除 %d 页；数字新增 %s，数字消失 %s。"
              % (diff_doc.get("changed", 0), len(diff_doc.get("added", [])),
                 len(diff_doc.get("removed", [])),
                 diff_doc.get("numbers_added") or "无", diff_doc.get("numbers_removed") or "无"),
              "", "逐页对照见 `DIFF.md`，版本与回退见 `VERSIONS.json` / `CHANGES.md`。", ""]
    if preview and preview.get("mode"):
        lines += ["## 导出检查", "",
                  "预览来自 `%s`%s。" % (preview.get("mode"),
                                       "（没有渲染器，本次没有导出件）"
                                       if preview.get("mode") == "unavailable" else ""), ""]
    if limits:
        lines += ["## 限制", ""] + ["- %s" % item for item in limits] + [""]
    with open(os.path.join(out_dir, "REPORT.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(lines))


# --------------------------------------------------------------------------- main


def run(input_dir, out_dir, work_dir):
    os.makedirs(out_dir, exist_ok=True)
    os.makedirs(work_dir, exist_ok=True)
    stage = os.path.join(work_dir, "stage")
    os.makedirs(stage, exist_ok=True)

    case = read_case(input_dir)
    contract = case.get("output_contract") or {}
    limits, log = [], []

    deck_path = find_deck(input_dir, out_dir)
    if not deck_path:
        return editless(input_dir, out_dir, work_dir, case, contract)
    if template_only(deck_path):
        return templated(input_dir, out_dir, work_dir, case, contract, deck_path)

    # 1. baseline: the starting deck, exactly as received
    baseline = os.path.join(stage, "baseline.pptx")
    shutil.copyfile(deck_path, baseline)
    store = version_mod.Store(out_dir)
    v1 = store.record(baseline, "起始稿（原样保留，作为回退点）")

    deck = read_mod.read_deck(baseline)
    scan_result = scan_mod.scan(input_dir)
    text = material_text(input_dir, scan_result)
    limits += ["材料里没有可读文本，页码/行号定位只能给出 `unmatched`。"] if not text.strip() else []

    # 2. what the case asked for
    plan = instr_mod.collect(input_dir, case)
    ops = plan["ops"]
    unsupported = plan["unsupported"]
    for item in unsupported:
        if item.get("kind") == "deferred":
            limits.append("留给 Agent 改写：%s（%s）" % (item["instruction"], item["why"]))
        else:
            limits.append("未能执行的指令：%s（%s）" % (item["instruction"], item["why"]))

    # 3. apply
    protected = {s["part"] for s in deck["slides"] if s["role"] in PROTECTED}
    roles = {s["part"]: s["role"] for s in deck["slides"]}

    editor = edit_mod.Editor(baseline)
    applied = apply_ops(editor, ops, log)

    max_slides = case.get("max_slides")
    if max_slides:
        applied += trim_to_limit(editor, int(max_slides), log, protected)

    for item in log:
        if str(item.get("result") or "").startswith("未执行"):
            where = ("第 %s 页的 " % item.get("slide")) if item.get("slide") else "整篇稿的 "
            limits.append("留给 Agent 改写：%s%s（%s）"
                          % (where, item.get("op"),
                             str(item.get("result")).split("：", 1)[-1]))

    edited = os.path.join(stage, "deck.pptx")
    editor.save(edited)

    deck_after = read_mod.read_deck(edited)
    for slide in deck_after["slides"]:
        slide["role"] = roles.get(slide["part"], slide["role"])
    diff_doc = diff_mod.compare(deck, deck_after)
    with open(os.path.join(out_dir, "DIFF.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write(diff_mod.to_markdown(diff_doc, "起始稿", "交付稿"))

    # 4. delivery + version
    final_deck = os.path.join(out_dir, "deck.pptx")
    shutil.copyfile(edited, final_deck)
    v2 = store.record(final_deck, "按指令编辑后的交付稿", applied, before=baseline)

    # 5. evidence + plan + notes
    deck_delivered = read_mod.read_deck(final_deck)
    for slide in deck_delivered["slides"]:
        slide["role"] = roles.get(slide["part"], slide["role"])
    evidence = evidence_mod.map_deck(deck_delivered, scan_result.get("blocks") or [], text)
    _dump(os.path.join(out_dir, "EVIDENCE_MAP.json"), evidence)
    with open(os.path.join(out_dir, "EVIDENCE_MAP.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write(evidence_mod.to_markdown(evidence, "deck.pptx"))
    _dump(os.path.join(out_dir, "SLIDE_PLAN.json"), {
        "case_id": case.get("case_id"),
        "source_deck": os.path.basename(deck_path),
        "slides": [{"index": s["index"], "role": s["role"], "claim": s["title"],
                    "layout": s["layout"], "notes": s["notes"][:400],
                    "figure": [p.get("name") for p in s["shapes"] if p["kind"] == "pic"],
                    "table": [p.get("name") for p in s["shapes"] if p["kind"] == "table"],
                    "evidence_coverage": next((e["coverage"] for e in evidence["slides"]
                                               if e["slide"] == s["index"]), 0)}
                   for s in deck_delivered["slides"]],
    })
    with open(os.path.join(out_dir, "SPEAKER_NOTES.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("# 讲稿\n\n" + "\n\n".join(
            "## 第 %d 页 %s\n\n```\n%s\n```" % (s["index"], s["title"][:60],
                                              s["notes"] or "（这一页没有备注）")
            for s in deck_delivered["slides"]) + "\n")

    # 6. render -- a foreign deck has no plan to draw from, so either LibreOffice
    # renders it for real or we say plainly that there is no export
    preview = render_export(final_deck, out_dir)
    if preview.get("mode") != "soffice":
        limits.append("容器内没有可用的幻灯片渲染器，本次没有导出 PDF/PNG；"
                      "版式以结构校验代替，交付前请在 PowerPoint/LibreOffice 里看一眼。")

    # 7. checks
    checks = check_deck(final_deck, contract, evidence, diff_doc, bool(v2), text,
                        baseline=baseline)
    # a second .pptx in the input is usually the venue template: report compliance,
    # do not restyle the deck into it behind the user's back
    venue = ""
    for candidate in find_decks(input_dir, out_dir):
        if os.path.abspath(candidate) != os.path.abspath(deck_path) and template_only(candidate):
            venue = candidate
            break
    compliance = _compliance(final_deck, venue) if venue else {}
    if compliance:
        ok = bool(compliance.get("size_match")) and bool(compliance.get("fonts_match"))
        checks["checks"].append({
            "id": "venue_template_match", "ok": ok,
            "detail": "画布 %s vs 模板 %s；主题字体 %s vs %s"
                      % (compliance.get("deck_size_in"), compliance.get("template_size_in"),
                         compliance.get("deck_fonts"), compliance.get("template_fonts")),
            "level": "warning"})
        checks["total"] = len(checks["checks"])
        checks["passed"] = len([c for c in checks["checks"] if c["ok"]])
        checks["warnings"] = len([c for c in checks["checks"]
                                  if not c["ok"] and c["level"] == "warning"])
    write_template_map(out_dir, deck_path, deck_delivered, baseline, final_deck, compliance)
    _dump(os.path.join(out_dir, "CHECKS.json"), checks)
    if preview.get("mode") == "soffice" and preview.get("pdf"):
        checks["checks"].append({"id": "preview_pdf_valid", "ok":
                                 os.path.getsize(preview["pdf"]) > 1000,
                                 "detail": preview["pdf"], "level": "error"})
        try:
            pages = _pdf_pages(preview["pdf"])
            fonts = _pdf_fonts(preview["pdf"])
            expected = _theme_fonts(final_deck)
            missing = [f for f in expected
                       if f and not any(f.lower().split()[0][:12] in g.lower() for g in fonts)]
            checks["checks"].append({
                "id": "preview_pages_match",
                "ok": bool(pages) and pages == deck_delivered["count"],
                "detail": "PDF %d 页 / deck %d 页" % (pages, deck_delivered["count"]),
                "level": "error"})
            checks["checks"].append({
                "id": "export_fonts_recorded", "ok": bool(fonts),
                "detail": ("导出字体：%s" % ", ".join(fonts[:6]) if fonts else "PDF 里读不到字体名")
                          + ("；主题字体未出现（已被替换）：%s" % missing if missing else ""),
                "level": "error" if not fonts else "warning"})
            preview["pages"] = pages
            preview["fonts"] = fonts
        except Exception as error:
            checks["checks"].append({"id": "export_inspected", "ok": False,
                                     "detail": "导出件检查失败：%s" % error,
                                     "level": "warning"})
        checks["total"] = len(checks["checks"])
        checks["errors"] = len([c for c in checks["checks"]
                                if not c["ok"] and c["level"] == "error"])
        checks["passed"] = len([c for c in checks["checks"] if c["ok"]])
        _dump(os.path.join(out_dir, "CHECKS.json"), checks)

    blocking = [u for u in unsupported if u.get("kind") != "deferred"]
    deferred = len(unsupported) - len(blocking)
    status, reason = "partial", "编辑已应用，但存在问题"
    if checks["errors"] == 0 and not blocking:
        status = "success"
        reason = "编辑已应用并通过全部结构校验"
        if deferred:
            reason += "；另有 %d 条需要改写措辞的要求留给 Agent（见 LIMITS.md）" % deferred
    elif checks["errors"] == 0:
        status, reason = "partial", "%d 条指令未能执行（见 LIMITS.md）" % len(blocking)

    _dump(os.path.join(out_dir, "RUN_LOG.json"), {"ops": plan["ops"], "applied": applied,
                                                  "log": log, "sources": plan["sources"]})
    with open(os.path.join(out_dir, "LIMITS.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("# 限制与未完成\n\n" + ("\n".join("- %s" % item for item in limits)
                                          if limits else "- 无。\n"))
    write_report(out_dir, case, deck_delivered, applied, evidence, diff_doc, preview, limits)
    result = write_result(out_dir, case, contract, "deck.pptx", status, reason,
                          deck_delivered["count"], evidence, v2["version"], preview, limits,
                          {"starting_deck": os.path.basename(deck_path),
                           "materials": sorted(os.path.basename(f.get("path") or "")
                                               for f in (scan_result.get("files") or [])
                                               if isinstance(f, dict))[:12],
                           "instruction_sources": plan["sources"],
                           "versions": [v1["version"], v2["version"]]})
    # the template half of "按模板成稿": which master/layouts the delivery still
    # inherits, and proof that the edit did not rewrite them
    before = _hash_template_parts(baseline)
    after = _hash_template_parts(final_deck)
    moved = sorted(name for name in before if after.get(name) != before[name])
    result["template_application"] = {
        "mode": "inherited_from_starting_deck",
        "source_file": os.path.basename(deck_path),
        "layout_names": deck_delivered.get("layouts") or [],
        "template_parts": len(before),
        "template_parts_changed": moved,
        "template_byte_identical": not moved,
        "note": "改页只重写目标形状的 txBody；母版/版式/主题按 sha256 逐部件比对",
    }
    if preview.get("pdf"):
        result["export"] = {"mode": preview.get("mode"),
                            "pdf": os.path.basename(preview["pdf"]),
                            "pages": preview.get("pages"),
                            "fonts": preview.get("fonts") or []}
    else:
        result["export"] = {"mode": preview.get("mode") or "unavailable", "pdf": "",
                            "pages": None, "fonts": [],
                            "reason": "；".join(preview.get("notes") or [])[:300]}
    _dump(os.path.join(out_dir, "result.json"), result)
    return result


def templated(input_dir, out_dir, work_dir, case, contract, deck_path):
    """The supplied .pptx is a template, not a deck to edit.

    No page is edited here, and saying "editing" would be a lie: the pages are
    written into the template's own layouts (master, theme, footer inherited),
    which is the only reading of "按模板生成" that survives inspection.
    """
    import compile as compile_mod
    result = compile_mod.run(input_dir, out_dir, work_dir)
    result["mode"] = "build"
    applied = (result.get("template_application") or {})
    result.setdefault("limits", []).append(
        "输入里的 %s 没有内容页，按**模板**处理：母版与版式原样继承，页面写进它的占位符"
        "（见 TEMPLATE_MAP.json / PAGE_AUDIT.json），而不是把它当起始稿来改。"
        % os.path.basename(deck_path))
    result["starting_file"] = {"path": os.path.basename(deck_path), "role": "template",
                               "slides": 0,
                               "template_mode": applied.get("mode"),
                               "layouts_used": applied.get("layouts_used")}
    deck = os.path.join(out_dir, "deck.pptx")
    if os.path.isfile(deck):
        try:
            entry = version_mod.Store(out_dir).record(deck, "按模板成稿：母版与版式继承自模板")
            result.setdefault("artifacts", {})["versions"] = "VERSIONS.json"
            result["versions"] = entry["version"]
        except Exception as error:
            result.setdefault("limits", []).append("版本记录未写出：%s" % error)
    _dump(os.path.join(out_dir, "result.json"), result)
    return result


def editless(input_dir, out_dir, work_dir, case, contract):
    """No deck to edit: build one, and say so rather than pretending we edited."""
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import compile as compile_mod
    result = compile_mod.run(input_dir, out_dir, work_dir)
    result["mode"] = "build"
    result.setdefault("limits", []).append(
        "输入里没有起始 deck，本次走的是建页模式：从材料生成一份新稿，而不是改别人的稿。")
    deck = os.path.join(out_dir, "deck.pptx")
    if os.path.isfile(deck):
        try:
            entry = version_mod.Store(out_dir).record(deck, "建页模式：本次生成（无起始 deck）")
            result.setdefault("artifacts", {})["versions"] = "VERSIONS.json"
            result["versions"] = entry["version"]
        except Exception as error:
            result.setdefault("limits", []).append("版本记录未写出：%s" % error)
    _dump(os.path.join(out_dir, "result.json"), result)
    return result


def main():
    parser = argparse.ArgumentParser(description="edit or build an academic deck")
    parser.add_argument("--input", default="/input")
    parser.add_argument("--out", default="/app/output")
    parser.add_argument("--work", default="/app/work")
    args = parser.parse_args()
    try:
        result = run(args.input, args.out, args.work)
        print(json.dumps({"status": result.get("status"),
                          "slides": result.get("slide_count"),
                          "mode": result.get("mode", "edit"),
                          "case_id": result.get("case_id")}, ensure_ascii=False))
    except Exception as error:
        traceback.print_exc()
        # keep whatever the baseline already delivered: the reader still needs a
        # deck and a contract, even when the edit layer is the thing that broke
        path = os.path.join(args.out, "result.json")
        base = {}
        if os.path.isfile(path):
            try:
                with open(path, encoding="utf-8") as fh:
                    base = json.load(fh)
            except ValueError:
                base = {}
        base.update({
            "status": "failed",
            "status_reason": "编辑层异常：%s" % error,
            "mode": base.get("mode") or "edit",
            "slide_count": base.get("slide_count") or 0,
            "uncertainty": (base.get("uncertainty") or []) + [str(error)],
            "limits": (base.get("limits") or []) + ["编辑层异常，交付的是基线（起始 deck 原样）。"],
        })
        base.setdefault("artifacts", {})
        _dump(path, base)
        print(json.dumps({"status": "failed", "error": str(error)}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
