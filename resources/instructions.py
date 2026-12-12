#!/usr/bin/env python3
"""Turn whatever the case says into a list of edit operations.

Three shapes arrive in practice, and all three end up as the same op list:

1. machine instructions   {"slides": [{"slide": 3, "set_title": "..."}]}
2. a written brief        "把第 3 页压到 3 条，第 5 页删掉，图 2 放到图 1 后面"
3. nothing at all         adapt the deck to the stated audience/time limit

Case 3 is not "no work": a starting deck that does not fit the constraint is an
edit.  Anything the parser cannot turn into a mechanical operation is reported as
`unsupported` instead of being silently dropped -- an instruction that vanishes is
worse than one that says "I cannot do this".
"""
import json
import os
import re

INSTR_FILES = ("edit.json", "edits.json", "instructions.json", "edit_plan.json")
BRIEF_FILES = ("instructions.md", "request.md", "edit.md", "brief.md")

OPS = ("set_title", "set_bullets", "set_notes", "delete", "duplicate", "move",
       "replace_image", "compress", "expand", "add_slide")

CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8,
          "九": 9, "十": 10, "十一": 11, "十二": 12}


def _as_int(value, default=None):
    if isinstance(value, int):
        return value
    if isinstance(value, str):
        if value in CN_NUM:
            return CN_NUM[value]
        m = re.search(r"\d+", value)
        if m:
            return int(m.group(0))
    return default


def _norm_slide(value):
    idx = _as_int(value)
    return idx if idx and idx > 0 else None


def load_json_ops(path):
    """Shape 1: a JSON edit plan, keyed either per slide or per operation."""
    with open(path, encoding="utf-8") as fh:
        data = json.load(fh)
    ops, unsupported = [], []

    if isinstance(data, dict) and "slides" in data:
        for item in data["slides"]:
            slide = _norm_slide(item.get("slide") or item.get("index"))
            for key, value in item.items():
                if key in ("slide", "index"):
                    continue
                if key in OPS and slide:
                    ops.append(_op(key, slide, value))
                elif key in ("note", "why", "reason"):
                    continue
                else:
                    unsupported.append({"instruction": "%s（第 %s 页）" % (key, slide),
                                        "why": "未知操作"})
        return ops, unsupported

    if isinstance(data, dict) and "operations" in data:
        for item in data["operations"]:
            name = item.get("op") or item.get("action")
            slide = _norm_slide(item.get("slide") or item.get("page"))
            if name in OPS and slide:
                ops.append(_op(name, slide, item))
            elif name == "set_slide_count" or name == "max_slides":
                continue
            else:
                unsupported.append({"instruction": json.dumps(item, ensure_ascii=False)[:120],
                                    "why": "未知操作"})
        return ops, unsupported

    unsupported.append({"instruction": json.dumps(data, ensure_ascii=False)[:120],
                        "why": "无法识别的 edit.json 结构"})
    return ops, unsupported


def _op(name, slide, payload):
    op = {"op": name, "slide": slide}
    if isinstance(payload, dict):
        for key, value in payload.items():
            if key not in ("slide", "index", "op", "action"):
                op[key] = value
        if name == "set_bullets" and "lines" not in op and "bullets" in op:
            op["lines"] = op["bullets"]
    else:
        op["text"] = payload
        if name == "set_bullets" and isinstance(payload, list):
            op["lines"] = payload
    return op


def parse_brief(text):
    """Shape 2: pull the operations that are unambiguous out of written Chinese/English."""
    ops, unsupported = [], []
    if not text:
        return ops, unsupported
    for line in re.split(r"[\n。；;]+", text):
        low = line.lower()
        fired = False

        hit = re.search(r"第\s*([0-9一二三四五六七八九十]+)\s*页[^，。;]{0,12}"
                        r"(删除|删去|删掉|去掉|拿掉|drop|delete)", line, re.I)
        if hit is None:
            hit = re.search(r"(删除|删去|删掉|去掉|拿掉|drop|delete)\s*第\s*"
                            r"([0-9一二三四五六七八九十]+)\s*页", line, re.I)
            slide = _norm_slide(hit.group(2)) if hit else None
        else:
            slide = _norm_slide(hit.group(1))
        if slide:
            ops.append({"op": "delete", "slide": slide})
            fired = True

        hit = re.search(r"第\s*([0-9一二三四五六七八九十]+)\s*页[^，。;]{0,10}"
                        r"(?:的?标题)?(?:压|精简|缩短|压缩|控制在|不超过)[^0-9]{0,6}(\d+)?", line)
        if hit and _norm_slide(hit.group(1)):
            slide = _norm_slide(hit.group(1))
            count = int(hit.group(2)) if hit.group(2) else 3
            ops.append({"op": "compress", "slide": slide, "max_bullets": count})
            fired = True

        hit = re.search(r"第\s*([0-9一二三四五六七八九十]+)\s*页[^，。;]{0,10}"
                        r"(?:的?标题)?(?:改写|重写|改成|改为|标题改为|title)[^“\"「:：]*[：:]?\s*"
                        r"[“\"「]?(.+?)[”\"」]?$", line)
        if hit and _norm_slide(hit.group(1)):
            ops.append({"op": "set_title", "slide": _norm_slide(hit.group(1)),
                        "text": hit.group(2).strip()})
            fired = True

        if re.search(r"换(受众|听众)|面向(导师|评审|同行)|audience", line):
            audience = re.search(r"(导师|评审|同行|本科生|专家)", line)
            ops.append({"op": "retarget", "audience": audience.group(1) if audience else "评审"})
            fired = True
            continue

        if re.search(r"翻译|英文|中文|translate", line):
            unsupported.append({"instruction": line.strip()[:120], "kind": "deferred",
                                "why": "翻译需要语言模型；本 skill 只做机械改写，"
                                       "请在 Agent 侧完成措辞后再调用 set_bullets/set_title"})
            continue

        if not fired and re.search(r"第\s*([0-9一二三四五六七八九十]+)\s*页", line):
            unsupported.append({"instruction": line.strip()[:120],
                                "why": "未匹配到可执行操作（缺少明确动作或目标文本）"})
    return ops, unsupported


def from_case(case):
    """Instructions carried inside case.json."""
    ops, unsupported = [], []
    for key in ("edits", "edit_plan", "instructions", "slides"):
        value = case.get(key)
        if isinstance(value, list):
            for item in value:
                if not isinstance(item, dict):
                    continue
                name = item.get("op") or item.get("action")
                slide = _norm_slide(item.get("slide") or item.get("index"))
                if name in OPS and slide:
                    ops.append(_op(name, slide, item))
                elif slide and any(k in item for k in OPS):
                    for k in OPS:
                        if k in item:
                            ops.append(_op(k, slide, item[k]))
                else:
                    unsupported.append({"instruction": json.dumps(item, ensure_ascii=False)[:120],
                                        "why": "case.json 里无法识别的编辑项"})
        elif isinstance(value, str) and value.strip():
            got, bad = parse_brief(value)
            ops += got
            unsupported += bad
    return ops, unsupported


def collect(input_dir, case=None):
    """Everything the input directory says about what to change, in one list."""
    case = case or {}
    ops, unsupported, sources = [], [], []

    for name in INSTR_FILES:
        path = os.path.join(input_dir, name)
        if os.path.isfile(path):
            got, bad = load_json_ops(path)
            if got or bad:
                ops += got
                unsupported += bad
                sources.append(name)

    for name in BRIEF_FILES:
        path = os.path.join(input_dir, name)
        if os.path.isfile(path):
            with open(path, encoding="utf-8", errors="replace") as fh:
                got, bad = parse_brief(fh.read())
            ops += got
            unsupported += bad
            sources.append(name)

    got, bad = from_case(case)
    ops += got
    unsupported += bad
    if got or bad:
        sources.append("case.json")

    task_path = os.path.join(input_dir, "task.md")
    if os.path.isfile(task_path):
        with open(task_path, encoding="utf-8", errors="replace") as fh:
            got, bad = parse_brief(fh.read())
        if got:
            ops += got
            sources.append("task.md")
        unsupported += bad

    return {"ops": ops, "unsupported": unsupported, "sources": sorted(set(sources))}
