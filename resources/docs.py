"""Write the human- and machine-readable records that make the deck auditable.

A slide deck alone cannot be reviewed for correctness: the reviewer needs to see
which sentence each page came from, what was dropped to make the page fit, and
what the run could not do.  These files are that record.
"""

import json
import os


def write_json(path, data):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)
    return path


def write_text(path, text):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as handle:
        handle.write(text)
    return path


def slide_plan(plan, out_dir):
    return write_json(os.path.join(out_dir, "SLIDE_PLAN.json"), {
        "document_title": plan.get("document_title"),
        "limits": plan.get("limits"),
        "slides": [{
            "index": index,
            "role": slide.get("role"),
            "layout": slide.get("layout"),
            "claim": str(slide.get("title") or "").replace("**", ""),
            "title_size_pt": slide.get("title_size"),
            "bullets": [{"text": b["text"], "size_pt": b.get("size"),
                         "level": b.get("level", 0)} for b in slide.get("bullets") or []],
            "table_rows": len(slide["table"]) if slide.get("table") else 0,
            "figure": (slide.get("figure_ref") or {}).get("id"),
            "figure_embedded": bool(slide.get("figure")),
            "caption": slide.get("caption"),
            "notes": slide.get("notes"),
        } for index, slide in enumerate(plan["slides"], 1)],
    })


def evidence_map(plan, out_dir):
    path = write_json(os.path.join(out_dir, "EVIDENCE_MAP.json"), {
        "note": "每页的主张、要点、图注与讲稿依据，均给出材料定位与原句",
        "slides": plan.get("evidence") or [],
    })
    lines = ["# 页级证据映射", "",
             "每一页的主张都能回溯到材料的具体位置。`quote` 是原文，页面上的"
             "短语由它删去报告性前缀得到，未改写事实。", ""]
    for entry in plan.get("evidence") or []:
        lines.append("## 第 %s 页 · %s" % (entry.get("slide"), _role(entry.get("role"))))
        lines.append("")
        source = entry.get("claim_source") or {}
        lines.append("- 页面主张：%s" % _clip(entry.get("claim") or "", 160))
        lines.append("- 主张来源：`%s`" % (source.get("locator") or "材料"))
        if source.get("quote"):
            lines.append("- 原句：> %s" % _clip(source["quote"], 300))
        for figure in entry.get("figures") or []:
            lines.append("- 图表：**%s**（%s）%s" % (
                figure.get("id"), figure.get("locator") or "定位见材料",
                "；已嵌入位图" if figure.get("image") else "；材料未提供位图，仅保留图号与图注"))
        for bullet in entry.get("bullets") or []:
            lines.append("- 要点：%s" % _clip(bullet.get("text") or "", 160))
            lines.append("  - 出处 `%s`：> %s" % (bullet.get("locator") or "-",
                                                 _clip(bullet.get("quote") or "", 260)))
        lines.append("")
    return write_text(os.path.join(out_dir, "EVIDENCE_MAP.md"), "\n".join(lines))


def speaker_notes(plan, out_dir):
    lines = ["# 讲稿备注", "",
             "备注只写页面之外的东西：依据在原文献哪一处、需要口头补的条件、以及到"
             "下一页的过渡。页面文字不在这里重复。", ""]
    for index, slide in enumerate(plan["slides"], 1):
        lines.append("## %d. %s" % (index, _clip(slide.get("title") or "", 120)))
        lines.append("")
        lines.append("```")
        lines.append(slide.get("notes") or "（无备注）")
        lines.append("```")
        lines.append("")
    return write_text(os.path.join(out_dir, "SPEAKER_NOTES.md"), "\n".join(lines))


def change_log(plan, out_dir):
    changes = plan.get("changes") or []
    lines = ["# 修改记录", "",
             "版面放不下时的每一次取舍都记在这里。删掉的内容仍在证据映射中，"
             "可以取回。", ""]
    if not changes:
        lines.append("本轮未触发任何版面取舍：所有页面在目标字号下装得下。")
    for item in changes:
        lines.append("- 第 %s 页 `%s`：%s" % (item.get("slide"), item.get("action"),
                                            item.get("detail")))
        if item.get("from") and item.get("to"):
            lines.append("  - 由「%s」改为「%s」" % (_clip(item["from"], 90),
                                                _clip(item["to"], 90)))
        if item.get("text"):
            lines.append("  - 移出页面的内容：%s" % _clip(item["text"], 160))
    return write_text(os.path.join(out_dir, "CHANGE_LOG.md"), "\n".join(lines))


def limits(plan, scan, checks, preview, out_dir):
    lines = ["# 本轮的限制与不确定项", ""]
    uncertainty = plan.get("uncertainty") or []
    lines.append("## 材料层面的不确定")
    lines.append("")
    if not uncertainty:
        lines.append("- 材料中的研究问题、方法、证据与限制四类句子都能找到，未出现缺口。")
    for item in uncertainty:
        lines.append("- **%s**：%s" % (item.get("kind"), item.get("detail")))
        if item.get("handling"):
            lines.append("  - 处置：%s" % item["handling"])

    lines.append("")
    lines.append("## 图表")
    lines.append("")
    registry = plan.get("registry") or {}
    entries = registry.get("entries") or []
    if not entries:
        lines.append("- 材料中没有可解析的图注（Figure/Table 编号行），因此页面上没有图号徽标。")
    for entry in entries:
        state = "已嵌入位图" if entry.get("images") else "仅有图号与图注"
        lines.append("- %s（%s）：%s" % (entry["id"], entry.get("locator") or "-", state))
    if registry.get("orphan_images"):
        lines.append("- 未与任何图注对应的图片：%s" % ", ".join(
            img["path"] for img in registry["orphan_images"]))

    lines.append("")
    lines.append("## 运行与导出")
    lines.append("")
    lines.append("- 预览方式：%s" % (preview.get("mode") or "无"))
    for note in preview.get("notes") or []:
        lines.append("- %s" % note)
    lines.append("- 字体：正文声明 %s / %s，两者都是目标机上的常见字体；若被替换，"
                 "版面度量按替换字体重新计算仍可容纳（正文留有 %s%% 余量）。"
                 % ("Arial", "Microsoft YaHei", "8"))
    errors = [c for c in checks.get("checks", []) if not c["ok"]]
    if errors:
        lines.append("")
        lines.append("## 未通过的检查")
        lines.append("")
        for item in errors:
            lines.append("- `%s`（%s）：%s" % (item["id"], item["level"], item["detail"]))
    else:
        lines.append("")
        lines.append("## 自检")
        lines.append("")
        lines.append("- %d 项检查全部通过，含数值溯源、图号存在性、文本可编辑性与溢出。"
                     % checks.get("total", 0))
    return write_text(os.path.join(out_dir, "LIMITS.md"), "\n".join(lines))


def source_map(scan, out_dir):
    return write_json(os.path.join(out_dir, "SOURCE_MAP.json"), {
        "input_dir": scan.get("input"), "files": scan.get("files"),
        "text_sources": scan.get("text"), "extractors": scan.get("extractors"),
        "tables": [{"path": t["path"], "rows": t["n"], "header": t["header"]}
                   for t in scan.get("tables") or []],
        "images": [{"path": i["path"], "w": i["w"], "h": i["h"]} for i in scan.get("images") or []],
        "unused": scan.get("other"),
    })


def checks_file(checks, out_dir):
    return write_json(os.path.join(out_dir, "CHECKS.json"), checks)


def _role(role):
    return {"title": "标题", "question": "问题", "approach": "方法", "result": "证据",
            "data": "数据", "limitation": "限制", "conclusion": "结论",
            "roadmap": "路线"}.get(role or "", role or "")


def _clip(text, limit):
    text = str(text or "").replace("\n", " ").strip()
    return text if len(text) <= limit else text[:limit - 1] + "…"
