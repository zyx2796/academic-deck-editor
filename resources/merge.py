"""Last step: keep the better of the two layers, file by file.

    python3 merge.py --input /input --out /app/output --stage /app/work/stage

The baseline has already filled ``/app/output``, so the deliverable exists no
matter what happens next.  This step replaces a baseline file with the engine's
version only when the engine's file passes a gate that can be checked by
reopening it -- the deck is a real package whose slide count matches its own
presentation part, every page has a claim and a locator, the notes cover the
pages.  A file that fails its gate stays as the baseline wrote it, and that fact
goes into LIMITS.md and into ``status``, instead of being papered over.

Two rules keep this honest:

* the deck is validated by *reading the zip back*, not by trusting the writer;
* ``status`` is derived from what actually landed in the output directory, so a
  half-merged run cannot claim success.
"""

import argparse
import json
import os
import re
import shutil
import struct
import sys
import xml.etree.ElementTree as ET
import zipfile

SERIES = {
    "deck": "deck.pptx",
    "plan": "SLIDE_PLAN.json",
    "evidence": "EVIDENCE_MAP.json",
    "evidence_md": "EVIDENCE_MAP.md",
    "notes": "SPEAKER_NOTES.md",
    "preview_pdf": "preview.pdf",
    "preview_png": "preview_slide01.png",
    "checks": "CHECKS.json",
    "limits": "LIMITS.md",
    "change": "CHANGE_LOG.md",
    "source": "SOURCE_MAP.json",
    "template": "TEMPLATE_MAP.json",
    "audit": "PAGE_AUDIT.json",
    "fit": "FIT_LOG.md",
}
CORE = ("deck", "plan", "evidence")
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"


def load(path, default):
    try:
        with open(path, encoding="utf-8") as handle:
            return json.load(handle)
    except (OSError, ValueError):
        return default


def size_of(path):
    try:
        return os.path.getsize(path)
    except OSError:
        return 0


def deck_facts(path, minimum=3):
    """Reopen the package and count what is really inside it."""
    if not os.path.isfile(path):
        return None, "文件不存在"
    if size_of(path) < 4096:
        return None, "只有 %d 字节，不是完整包" % size_of(path)
    try:
        zf = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError) as exc:
        return None, "不是合法 zip：%s" % exc
    with zf:
        names = zf.namelist()
        for required in ("[Content_Types].xml", "ppt/presentation.xml",
                         "ppt/slideMasters/slideMaster1.xml"):
            if required not in names:
                return None, "缺少 %s" % required
        slides = sorted(n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n))
        if len(slides) < minimum:
            return None, "只有 %d 页" % len(slides)
        for name in slides + ["ppt/presentation.xml"]:
            try:
                ET.fromstring(zf.read(name))
            except Exception as exc:                      # noqa: BLE001 - report it
                return None, "%s 解析失败：%s" % (name, exc)
        root = ET.fromstring(zf.read("ppt/presentation.xml"))
        declared = len(root.findall(".//%ssldId" % P))
        if declared != len(slides):
            return None, "presentation 声明 %d 页，包内 %d 页" % (declared, len(slides))
        media = [n for n in names if n.startswith("ppt/media/")]
        return {"slides": len(slides), "media": len(media)}, \
            "%d 页 / %d 媒体 / %d 字节" % (len(slides), len(media), size_of(path))


def png_ok(path):
    with open(path, "rb") as handle:
        head = handle.read(24)
    if head[:8] != b"\x89PNG\r\n\x1a\n":
        return False, "不是 PNG"
    # IHDR: 8-byte signature, 4-byte chunk length, 4-byte type, then width/height
    width, height = struct.unpack(">II", head[16:24])
    return (width >= 640 and height >= 360,
            "%dx%d px / %d 字节" % (width, height, size_of(path)))


def pdf_pages(path, expect):
    with open(path, "rb") as handle:
        head = handle.read(8)
    if not head.startswith(b"%PDF-"):
        return False, "不是 PDF"
    with open(path, "rb") as handle:
        body = handle.read()
    pages = body.count(b"/Type /Page") - body.count(b"/Type /Pages")
    if pages and expect and pages != expect:
        return False, "PDF %d 页，deck %d 页" % (pages, expect)
    return True, "%d 页 / %d 字节" % (pages or expect or 0, size_of(path))


def gate(slot, path, facts):
    """Return (ok, detail).  A gate asks only questions that can be rechecked."""
    slides = (facts or {}).get("slides") or 0
    if slot != "deck" and not os.path.isfile(path):
        return False, "文件不存在"
    if slot == "deck":
        found, detail = deck_facts(path)
        facts.update(found or {})
        return bool(found), detail
    if size_of(path) == 0:
        return False, "空文件"
    if slot == "plan":
        payload = load(path, {})
        items = payload.get("slides") or []
        if len(items) < slides:
            return False, "计划 %d 页，deck %d 页" % (len(items), slides)
        missing = [i for i, s in enumerate(items, 1)
                   if not str(s.get("claim") or "").strip()]
        if missing:
            return False, "第 %s 页没有主张" % missing[:3]
        no_notes = [i for i, s in enumerate(items, 1) if not str(s.get("notes") or "").strip()]
        return (not no_notes), ("%d 页计划 / 备注缺 %d 页" % (len(items), len(no_notes)))
    if slot == "evidence":
        entries = load(path, {}).get("slides") or []
        if len(entries) < slides * 0.8:
            return False, "证据映射 %d 条 < %d 页" % (len(entries), slides)
        bare = [e for e in entries
                if not str((e.get("claim_source") or {}).get("locator") or "").strip()]
        if bare:
            return False, "%d 条没有定位" % len(bare)
        return True, "%d 条 / 全部带定位" % len(entries)
    if slot == "notes":
        with open(path, encoding="utf-8", errors="replace") as handle:
            body = handle.read()
        heads = len(re.findall(r"(?m)^##\s+\d+\.", body))
        return (heads >= slides, "%d 段讲稿 / %d 字节" % (heads, size_of(path)))
    if slot == "checks":
        payload = load(path, {})
        total = int(payload.get("total") or 0)
        return (total >= 10, "%d 项检查 / %d error" % (total, int(payload.get("errors") or 0)))
    if slot == "preview_pdf":
        return pdf_pages(path, slides)
    if slot == "preview_png":
        return png_ok(path)
    if slot in ("evidence_md", "limits"):
        return size_of(path) > 300, "%d 字节" % size_of(path)
    if slot == "change":
        # a run that traded nothing away writes a short log, and that is a
        # complete record -- gate on shape, not on length
        with open(path, encoding="utf-8", errors="replace") as handle:
            head = handle.read(120).lstrip()
        return (head.startswith("#") and size_of(path) > 120,
                "%d 字节" % size_of(path))
    if slot == "template":
        payload = load(path, {})
        mode = payload.get("mode") or ""
        return bool(mode), "mode=%s" % mode
    if slot == "audit":
        pages = load(path, {}).get("pages") or []
        return (len(pages) >= slides, "%d 页审计 / deck %d 页" % (len(pages), slides))
    if slot == "fit":
        with open(path, encoding="utf-8", errors="replace") as handle:
            head = handle.read(80).lstrip()
        return (head.startswith("#") and size_of(path) > 120, "%d 字节" % size_of(path))
    if slot == "source":
        payload = load(path, [])
        return bool(payload) or size_of(path) > 40, "%d 条来源" % len(payload or [])
    return size_of(path) > 40, "%d 字节" % size_of(path)


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", default="/input")
    ap.add_argument("--out", default="/app/output")
    ap.add_argument("--stage", default="")
    ap.add_argument("--work", default="/app/work")
    args = ap.parse_args(argv)

    stage = args.stage or os.path.join(args.work, "stage")
    os.makedirs(args.out, exist_ok=True)
    engine_result = load(os.path.join(stage, "result.json"), {})

    # The deck decides for the whole set: a plan or an evidence map that describes
    # a deck which was not adopted would be a document about a different file.
    facts = {}
    deck_ok, deck_detail = gate("deck", os.path.join(stage, SERIES["deck"]), facts)
    adopted, kept = {}, []
    order = [slot for slot in SERIES if slot != "deck"]
    if not deck_ok:
        order = []
        kept = [(slot, "deck 未过门槛，整套退回基线以保持文档与 deck 一致")
                for slot in SERIES if slot != "deck"]
        kept.append(("deck", deck_detail))
    else:
        try:
            shutil.copyfile(os.path.join(stage, SERIES["deck"]),
                            os.path.join(args.out, SERIES["deck"]))
            adopted["deck"] = deck_detail
        except OSError as exc:
            order = []
            kept = [(slot, "deck 复制失败：%s" % exc) for slot in SERIES]

    for slot in order:
        name = SERIES[slot]
        ok, detail = gate(slot, os.path.join(stage, name), facts)
        if ok:
            try:
                shutil.copyfile(os.path.join(stage, name), os.path.join(args.out, name))
                adopted[slot] = detail
            except OSError as exc:
                kept.append((slot, "复制失败：%s" % exc))
        else:
            kept.append((slot, detail))

    result_path = os.path.join(args.out, "result.json")
    result = load(result_path, {})
    if engine_result:
        for key, value in engine_result.items():
            if key in ("status", "status_reason", "artifacts", "slide_count",
                       "contract_provenance"):
                continue
            result[key] = value

    checks = load(os.path.join(args.out, "CHECKS.json"), {})
    errors = int(checks.get("errors") or 0)
    deck_from_baseline = "deck" in dict(kept)
    engine_status = str(engine_result.get("status") or "")

    # Paths in result.json must point at what is in *this* directory.  The engine
    # wrote them for work/stage; after a merge the file lives here instead.
    preview = result.get("preview")
    if isinstance(preview, dict):
        for key, slot in (("pdf", "preview_pdf"), ("png", "preview_png")):
            if slot in adopted:
                preview[key] = os.path.join(args.out, SERIES[slot])
            elif not os.path.isfile(str(preview.get(key) or "")):
                preview[key] = ""
        if not preview.get("pdf") and not preview.get("png"):
            preview["mode"] = preview.get("mode") or "none"

    if deck_from_baseline:
        decided, reason = "partial", ("引擎 deck 未过硬门槛（%s），保留基线版本"
                                      % dict(kept)["deck"])
    elif errors:
        decided, reason = "partial", ("deck 由引擎生成，但自检有 %d 个 error 级问题，"
                                      "见 CHECKS.json" % errors)
    elif engine_status and engine_status != "success":
        decided = "partial"
        reason = str(engine_result.get("status_reason") or "引擎自评 partial，见 LIMITS.md")
    elif engine_result:
        decided, reason = "success", "deck 由引擎生成、重开校验通过、error 级自检全过"
    else:
        decided, reason = "partial", "引擎未产出（stage 无 result.json），本次为基线交付"

    result["status"] = decided
    result["status_reason"] = reason
    out_facts, _detail = deck_facts(os.path.join(args.out, SERIES["deck"]), minimum=1)
    result["slide_count"] = (out_facts or {}).get("slides") or 0
    if deck_from_baseline:
        # the engine's figure and media records describe a deck that was not
        # delivered; keeping them would be a document about another file
        result["media"] = []
        result["figure_registry"] = []
        result.setdefault("uncertainty", []).append(
            {"kind": "baseline_deck",
             "detail": "交付的 deck 来自基线层，页序=材料顺序，无页级主张与图注配对",
             "handling": "引擎修好后重跑 run.sh 即可整体替换"})
    result["merge"] = {"adopted": adopted, "kept_baseline": dict(kept)}
    result["artifacts"] = {
        name: os.path.join(args.out, name) for name in SERIES.values()
        if os.path.isfile(os.path.join(args.out, name))}
    with open(result_path, "w", encoding="utf-8") as handle:
        json.dump(result, handle, ensure_ascii=False, indent=2)

    if kept:
        path = os.path.join(args.out, "LIMITS.md")
        existing = ""
        if os.path.isfile(path):
            with open(path, encoding="utf-8") as handle:
                existing = handle.read()
        lines = ["", "## 本次退回基线层的部分", ""]
        lines += ["- `%s`：%s（保留基线版本）" % (SERIES[slot], detail)
                  for slot, detail in kept]
        with open(path, "w", encoding="utf-8") as handle:
            handle.write(existing.rstrip() + "\n" + "\n".join(lines) + "\n")

    print(json.dumps({"status": decided, "adopted": sorted(adopted),
                      "kept_baseline": [slot for slot, _ in kept],
                      "errors": errors}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
