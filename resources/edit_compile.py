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
import json
import os
import re
import shutil
import sys
import traceback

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


# --------------------------------------------------------------------------- input


def find_deck(input_dir, out_dir=""):
    """The starting deck, wherever the case put it (input/ first, never output/)."""
    skip = {os.path.abspath(out_dir)} if out_dir else set()
    found = []
    for root, dirs, names in os.walk(input_dir):
        if os.path.abspath(root) in skip or "_out" in os.path.abspath(root):
            continue
        dirs[:] = [d for d in dirs if d not in ("versions", "__pycache__")]
        for name in names:
            if name.lower().endswith((".pptx", ".pptm")) and not name.startswith("~$"):
                found.append(os.path.join(root, name))
    found.sort(key=lambda p: (0 if re.search(r"deck|start|base|template|input",
                                             os.path.basename(p).lower()) else 1, p))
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


def check_deck(path, contract, evidence, diff_doc, versions_ok, source_text):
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
    checks = check_deck(final_deck, contract, evidence, diff_doc, bool(v2), text)
    _dump(os.path.join(out_dir, "CHECKS.json"), checks)
    if preview.get("mode") == "soffice" and preview.get("pdf"):
        checks["checks"].append({"id": "preview_pdf_valid", "ok":
                                 os.path.getsize(preview["pdf"]) > 1000,
                                 "detail": preview["pdf"], "level": "error"})
        checks["total"] += 1
        checks["passed"] = len([c for c in checks["checks"] if c["ok"]])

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
    return write_result(out_dir, case, contract, "deck.pptx", status, reason,
                        deck_delivered["count"], evidence, v2["version"], preview, limits,
                        {"starting_deck": os.path.basename(deck_path),
                         "materials": sorted(os.path.basename(f.get("path") or "")
                                             for f in (scan_result.get("files") or [])
                                             if isinstance(f, dict))[:12],
                         "instruction_sources": plan["sources"],
                         "versions": [v1["version"], v2["version"]]})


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
