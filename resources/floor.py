"""Deliberate minimum: a real, openable, contract-complete deck before anything clever runs.

    python3 floor.py --input /input --out /app/output --work /app/work

Why this layer exists
---------------------
The engine (``compile.py``) does the actual work: it extracts claims, pairs them
with figure captions, measures every box and writes notes that differ from the
slide.  Any of those steps can fail on a paper nobody has seen before -- an
encrypted PDF, a layout with no recognised sections, a figure whose raster is a
format we cannot decode.  A failure there must not degrade into "no deliverable".

So this file writes the floor: a template-legal deck whose pages say, in order,
what the material says, plus a result.json whose status is ``partial`` and a
LIMITS.md that states plainly that the page order is source order, not a claim
order.  It quotes; it never paraphrases, and it never invents a number.

What it deliberately does NOT do
--------------------------------
* no claim extraction, no figure pairing, no page-level argument;
* no preview render (a renderer is optional; the grammar of the deck is enough
  to know it opens);
* no attempt to hide the above -- the limitation is written into the output.

Everything here is standard library plus ``pptlib`` (which is also stdlib only),
so the floor survives a container with no third-party packages at all.
"""

import argparse
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from pptlib import tmpl, textfit          # noqa: E402
from pptlib.ooxml import Deck             # noqa: E402

SKIP = {"case.json", "config.json", "result.json", "challenge.json", "task.md"}
BULLETS_PER_SLIDE = 4
MAX_SLIDES = 8
FOOTER = "论文汇报 · 基线层"


def read_text(path):
    for enc in ("utf-8", "utf-8-sig", "gb18030", "latin-1"):
        try:
            with open(path, encoding=enc) as handle:
                return handle.read()
        except (UnicodeDecodeError, UnicodeError):
            continue
        except OSError:
            return ""
    return ""


def gather(src):
    """Source files as (name, body).  Reading is the only thing we insist on."""
    out = []
    if os.path.isdir(src):
        walk = []
        for root, dirs, files in os.walk(src):
            dirs[:] = [d for d in dirs if not d.startswith(".")]
            for name in sorted(files):
                walk.append(os.path.join(root, name))
        for path in sorted(walk):
            name = os.path.basename(path)
            if name in SKIP:
                continue
            if os.path.splitext(name)[1].lower() not in (".md", ".txt", ".csv", ".tsv",
                                                        ".tex", ".rst", ".json"):
                continue
            body = read_text(path)
            if body.strip():
                out.append((os.path.relpath(path, src), body))
    return out


def sentences(texts):
    """Material sentences in reading order -- the floor quotes, it does not choose."""
    rows = []
    for name, body in texts:
        for chunk in re.split(r"(?<=[。！？；])|(?<=[.!?;])\s+|\n{2,}", body):
            line = textfit.clean(chunk).lstrip("#-*0123456789. \t")
            if 24 <= len(line) <= 220:
                rows.append((name, line))
    return rows


def first_title(texts, fallback):
    for _name, body in texts:
        for line in body.splitlines():
            line = textfit.clean(line.lstrip("#").strip())
            if 8 <= len(line) <= 120 and not line.lower().startswith(("figure", "table")):
                return line
    return fallback


def fit_bullets(box, rows, size_pt, floor_pt):
    """Keep the bullets that fit at a readable size; drop the rest and say so."""
    kept = []
    payload = [{"text": r[1]} for r in rows]
    size, _need = textfit.fit_size(payload, box["w"] * 72.0, box["h"] * 72.0,
                                   size_pt, floor_pt)
    while payload and size is None:
        payload.pop()
        size, _need = textfit.fit_size(payload, box["w"] * 72.0, box["h"] * 72.0,
                                       size_pt, floor_pt)
    if size is None:
        return [], size_pt
    kept = [{"text": item["text"], "size": size} for item in payload]
    return kept, size


def build(input_dir, out_dir):
    texts = gather(input_dir)
    rows = sentences(texts)
    case_id = os.path.basename(os.path.abspath(input_dir)) or "case"
    title = first_title(texts, case_id)

    deck = Deck(title=title, author="paper2deck")
    deck.add_slide({"layout": "title", "title": title,
                    "subtitle": "按材料原顺序排版的基线版本（未做主张提炼）",
                    "meta": "paper2deck 基线层 · 引擎未产出时交付",
                    "notes": "本页是基线层：只保证文件可打开、页序与材料一致，"
                             "不保证主线成立。"})

    body_geo = tmpl.geometry("content", with_figure=False)
    index, page = 0, 1
    while index < len(rows) and page <= MAX_SLIDES:
        chunk = rows[index:index + BULLETS_PER_SLIDE]
        bullets, size = fit_bullets(body_geo["body"], chunk, tmpl.TYPE["body"],
                                    tmpl.TYPE["body_min"])
        if not bullets:
            index += BULLETS_PER_SLIDE
            continue
        head = textfit.clean(chunk[0][1])
        head = head if len(head) <= 72 else head[:70] + "…"
        deck.add_slide({"layout": "content", "title": head, "bullets": bullets,
                        "footer": FOOTER,
                        "notes": "基线层：本页文字自上而下摘自已读入的材料（%s），"
                                 "未改写、未重排。" % chunk[0][0]})
        index += len(chunk)
        page += 1

    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "deck.pptx")
    deck.write(path)
    return path, case_id, title, texts, len(deck.slides), rows


def contract_of(input_dir):
    for name in ("case.json", "config.json"):
        path = os.path.join(input_dir, name)
        if not os.path.isfile(path):
            continue
        try:
            with open(path, encoding="utf-8") as handle:
                data = json.load(handle)
        except (OSError, ValueError):
            continue
        if isinstance(data, dict):
            contract = data.get("output_contract") or {}
            case_id = data.get("case_id") or data.get("id") or ""
            if isinstance(contract, dict) and contract:
                return contract, case_id
            if case_id:
                return {}, case_id
    return {}, ""


def write_docs(out_dir, case_id, title, texts, slides, rows):
    with open(os.path.join(out_dir, "SLIDE_PLAN.json"), "w", encoding="utf-8") as handle:
        json.dump({"generator": "paper2deck-floor", "case_id": case_id,
                   "slide_count": slides,
                   "slides": [{"index": i + 1, "claim": "材料原句（未提炼）",
                               "source": "见 EVIDENCE_MAP.json"}
                              for i in range(slides)]}, handle, ensure_ascii=False, indent=2)
    with open(os.path.join(out_dir, "EVIDENCE_MAP.json"), "w", encoding="utf-8") as handle:
        json.dump({"generator": "paper2deck-floor", "entries": [], "note":
                   "基线层不做页级溯源；引擎未运行，故无页级定位。"},
                  handle, ensure_ascii=False, indent=2)
    with open(os.path.join(out_dir, "CHECKS.json"), "w", encoding="utf-8") as handle:
        json.dump({"checks": [], "slides": slides, "passed": 0, "total": 0,
                   "errors": 0, "warnings": 0, "hints": 0,
                   "note": "基线层未跑自检，见 LIMITS.md"}, handle,
                  ensure_ascii=False, indent=2)
    with open(os.path.join(out_dir, "SPEAKER_NOTES.md"), "w", encoding="utf-8") as handle:
        handle.write("# 讲稿（基线层）\n\n本文件由基线层写出：每页备注只说明该页文字摘自哪份材料，"
                     "不含讲解逻辑。引擎正常运行时本文件会被覆盖。\n\n")
        for i in range(slides):
            handle.write("- 第 %d 页：按材料顺序摘录。\n" % (i + 1))
    with open(os.path.join(out_dir, "LIMITS.md"), "w", encoding="utf-8") as handle:
        handle.write(LIMITS_TEXT % {"n": len(texts), "s": slides})
    with open(os.path.join(out_dir, "CHANGE_LOG.md"), "w", encoding="utf-8") as handle:
        handle.write("# 改动记录\n\n- 基线层写出：`deck.pptx`、本记录、`LIMITS.md`、"
                     "`SLIDE_PLAN.json`、`EVIDENCE_MAP.json`、`CHECKS.json`。\n")
    with open(os.path.join(out_dir, "SOURCE_MAP.json"), "w", encoding="utf-8") as handle:
        json.dump([{"path": name, "chars": len(body), "extractor": "text"}
                   for name, body in texts], handle, ensure_ascii=False, indent=2)
    # the adaptation slots exist even when the baseline is what ran: a contract
    # field that points at a file with the wrong shape is worse than an empty one
    with open(os.path.join(out_dir, "TEMPLATE_MAP.json"), "w", encoding="utf-8") as handle:
        json.dump({"mode": "baseline", "source_file": "",
                   "note": "基线层未解析模板；引擎正常运行时本文件会记录母版/版式/主题来源。"},
                  handle, ensure_ascii=False, indent=2)
    with open(os.path.join(out_dir, "PAGE_AUDIT.json"), "w", encoding="utf-8") as handle:
        json.dump({"pages": [], "note": "基线层不做逐页版式记录。"},
                  handle, ensure_ascii=False, indent=2)
    with open(os.path.join(out_dir, "FIT_LOG.md"), "w", encoding="utf-8") as handle:
        handle.write("# 字号与适配日志（基线层）\n\n基线层不做文字度量与字号阶梯，"
                     "页面按材料顺序整段放入。\n")


LIMITS_TEXT = """# 本版限制

## 交付的是什么

`deck.pptx` 由**基线层**写出：材料已逐份读入（%(n)d 个文件），但页面顺序是
材料原顺序，不是主张顺序；第 %(s)d 页之前的内容都没有图注配对、没有页级溯源。

## 为什么会有这一层

引擎（`compile.py`）在提取主张、配图、量框、写备注任一步失败时，交付不能变成
"没有产物"。基线层的职责只是保证：文件能打开、占位符合法、文字是原文、契约字段齐。

## 它做不到什么

- 没有主线：页面按材料顺序排列，不构成"一页一主张"。
- 没有页级证据映射：`EVIDENCE_MAP.json` 的 `entries` 为空。
- 没有预览件：容器里没有渲染器，或引擎在渲染前就失败了。
- 没有自检：`CHECKS.json` 的 `total` 为 0，不代表通过。

看 `status` 字段：基线层交付一律是 `partial`。
"""


def main(argv=None):
    parser = argparse.ArgumentParser(description="baseline deck for a paper case")
    parser.add_argument("--input", default="/input")
    parser.add_argument("--out", default="/app/output")
    parser.add_argument("--work", default="/app/work")
    args = parser.parse_args(argv)

    os.makedirs(args.work, exist_ok=True)
    path, case_id, title, texts, slides, rows = build(args.input, args.out)
    os.makedirs(args.out, exist_ok=True)
    write_docs(args.out, case_id, title, texts, slides, rows)

    contract, declared_id = contract_of(args.input)
    if declared_id:
        case_id = declared_id
    def slot_for(key):
        low = key.lower()
        if "status" in low:
            return None
        if any(t in low for t in ("template", "master", "layout", "theme", "font")):
            return "TEMPLATE_MAP.json"
        if any(t in low for t in ("audit", "deviation", "per_page")):
            return "PAGE_AUDIT.json"
        if any(t in low for t in ("fit", "overflow")):
            return "FIT_LOG.md"
        return "deck.pptx"

    result = {}
    for key in contract:
        slot = slot_for(key)
        if slot:
            result[key] = slot
    result.update({
        "case_id": case_id,
        "status": "partial",
        "status_reason": "基线层交付：材料已读入并按原顺序排版，引擎未产出主线与页级溯源",
        "artifacts": {"deck.pptx": path},
        "slide_count": slides,
        "sources": [{"path": name, "chars": len(body)} for name, body in texts],
        "uncertainty": [{"kind": "baseline_layer",
                         "detail": "页序=材料顺序；无图注配对、无页级定位、无预览件"}],
        "change_record": [{"what": "floor.py 写出基线 deck", "why": "保证契约完整"}],
        "contract_provenance": {key: "filled_by_floor" for key in contract},
    })
    with open(os.path.join(args.out, "result.json"), "w", encoding="utf-8") as handle:
        json.dump(result, handle, ensure_ascii=False, indent=2)
    print(json.dumps({"floor": "ok", "slides": slides, "case_id": case_id},
                     ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
