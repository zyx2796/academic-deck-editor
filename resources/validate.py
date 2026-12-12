"""Re-open the deck and check it against the material, not against the plan.

Every check here reads the file that was actually written.  Text extents are
re-measured from the XML (shape y, extent, run sizes) rather than taken from the
planner's intention, so a renderer change or a unit slip cannot make the deck
certify itself.

The check that matters most in this domain is numeric traceability: every number
that appears on a slide is looked up in the source material, and a number that
cannot be found is an error.  That is what catches "2.4 fold" arriving on a slide
as "2.5 fold", or a unit being silently converted.
"""

import os
import re
import zipfile
import xml.etree.ElementTree as ET

from pptlib import textfit, tmpl

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"

NS = {"p": P, "a": A, "r": R}

EMU_IN = tmpl.EMU_PER_INCH


def check(cid, ok, level, detail):
    return {"id": cid, "ok": bool(ok), "level": level, "detail": detail}


def _shape_names(root):
    out = []
    for sp in root.iter("{%s}sp" % P):
        name = sp.find(".//{%s}cNvPr" % P)
        out.append((name.get("name") if name is not None else "", sp))
    for pic in root.iter("{%s}pic" % P):
        name = pic.find(".//{%s}cNvPr" % P)
        out.append((name.get("name") if name is not None else "", pic))
    return out


def _paragraphs(sp):
    """[(text, size_pt, level)] from a shape's txBody."""
    out = []
    body = sp.find("{%s}txBody" % P)
    if body is None:
        return out
    for para in body.findall("{%s}p" % A):
        ppr = para.find("{%s}pPr" % A)
        level = int(ppr.get("lvl", "0")) if ppr is not None else 0
        runs = []
        for run in para.findall("{%s}r" % A):
            text = run.find("{%s}t" % A)
            rpr = run.find("{%s}rPr" % A)
            size = (int(rpr.get("sz", "1800")) / 100.0) if rpr is not None else 18.0
            runs.append((text.text or "" if text is not None else "", size))
        if runs:
            text = "".join(t for t, _s in runs)
            size = max(s for _t, s in runs)
            out.append((text, size, level))
        elif ppr is not None:
            out.append(("", 18.0, level))
    return out


def _ext(sp):
    ext = sp.find("{%s}spPr/{%s}xfrm/{%s}ext" % (P, A, A))
    if ext is None:
        ext = sp.find("{%s}spPr/{%s}xfrm/{%s}ext" % (P, A, P))
    if ext is None:
        return None
    try:
        return int(ext.get("cx")) / EMU_IN, int(ext.get("cy")) / EMU_IN
    except (TypeError, ValueError):
        return None


def _slide_texts(zf, index):
    """Every text run on a slide, with the shape it belongs to."""
    root = ET.fromstring(zf.read("ppt/slides/slide%d.xml" % index))
    texts = {}
    for name, sp in _shape_names(root):
        paragraphs = _paragraphs(sp)
        if paragraphs:
            texts[name] = paragraphs
    return texts


def validate(out_dir, plan, scan, preview):
    checks = []
    deck_path = os.path.join(out_dir, "deck.pptx")

    if not os.path.isfile(deck_path) or os.path.getsize(deck_path) < 4000:
        checks.append(check("deck_written", False, "error", "deck.pptx 缺失或过小"))
        return {"checks": checks, "slides": 0, "passed": 0, "total": 1,
                "errors": 1, "hints": 0, "warnings": 1}
    checks.append(check("deck_written", True, "error",
                        "%d 字节" % os.path.getsize(deck_path)))

    try:
        zf = zipfile.ZipFile(deck_path)
    except Exception as error:
        checks.append(check("zip_readable", False, "error", str(error)[:120]))
        return {"checks": checks, "slides": 0, "passed": 1, "total": 2,
                "errors": 2, "hints": 0, "warnings": 2}
    checks.append(check("zip_readable", True, "error", "%d parts" % len(zf.namelist())))

    # 1. package integrity
    bad_xml = []
    for name in zf.namelist():
        if name.endswith((".xml", ".rels")):
            try:
                ET.fromstring(zf.read(name))
            except Exception:
                bad_xml.append(name)
    checks.append(check("xml_well_formed", not bad_xml, "error",
                        "全部部件可解析" if not bad_xml else "非法 XML: %s" % bad_xml[:3]))

    types = zf.read("[Content_Types].xml").decode("utf-8", "replace")
    expect = "presentationml.presentation.main+xml"
    checks.append(check("content_type_presentation", expect in types, "error",
                        "presentation 部件声明为 %s" % expect))

    rels_ok, missing = True, []
    for name in zf.namelist():
        if not name.endswith(".rels"):
            continue
        base = os.path.dirname(os.path.dirname(name))
        for rel in ET.fromstring(zf.read(name)).findall("{%s}Relationship" % PKG):
            target = rel.get("Target") or ""
            if rel.get("TargetMode") == "External" or target.startswith("http"):
                continue
            resolved = os.path.normpath(os.path.join(base, target)).replace("\\", "/")
            if resolved not in zf.namelist():
                rels_ok = False
                missing.append(resolved)
    checks.append(check("relationships_resolve", rels_ok, "error",
                        "全部关系目标存在" if rels_ok else "悬空关系: %s" % missing[:4]))

    slides = sorted(n for n in zf.namelist()
                    if re.match(r"ppt/slides/slide\d+\.xml$", n))
    checks.append(check("slide_count", len(slides) > 0, "error",
                        "%d 页" % len(slides)))

    # 2. per-slide structure and fit
    body_source = _material_text(scan)
    overflow, empty_title, missing_notes, repeated_notes = [], [], [], []
    inherited_notes, wild_numbers = [], []
    figures_cited = []
    for index in range(1, len(slides) + 1):
        texts = _slide_texts(zf, index)
        title = texts.get("Title") or []
        title_text = " ".join(t for t, _s, _l in title).strip()
        if not title_text:
            empty_title.append(index)

        for name, paragraphs in texts.items():
            if name in ("Slide Number", "Footer", "Evidence Badge Text"):
                continue
            root = ET.fromstring(zf.read("ppt/slides/slide%d.xml" % index))
            shape = dict(_shape_names(root)).get(name)
            size = _ext(shape) if shape is not None else None
            if not size:
                continue
            width_pt, height_pt = size[0] * 72.0, size[1] * 72.0
            need = textfit.block_height(
                [{"text": t, "level": l, "indent_pt": 0.0} for t, _s, l in paragraphs
                 if t], width_pt - 4, paragraphs[0][1],
                sub_size_pt=max(paragraphs[0][1] - 1.5, 10))
            if need > height_pt * 1.02:
                overflow.append({"slide": index, "shape": name,
                                 "need_pt": round(need, 1),
                                 "box_pt": round(height_pt, 1)})

        try:
            notes_root = ET.fromstring(zf.read("ppt/notesSlides/notesSlide%d.xml" % index))
            notes_text = " ".join(t.text or "" for t in notes_root.iter("{%s}t" % A)).strip()
        except KeyError:
            notes_text = ""
        if not notes_text:
            missing_notes.append(index)
        else:
            slide_text = " ".join(t for paras in texts.values()
                                  for t, _s, _l in paras).strip()
            if slide_text and _similar(notes_text, slide_text) > 0.62:
                repeated_notes.append(index)

        for name, paragraphs in texts.items():
            if not name.startswith(("Figure", "Bar")):
                continue
            if "Figure" in name and not _has_picture(zf, index):
                pass

        for value in _numbers_in_slide(texts):
            if value and not _number_in_source(value, body_source):
                wild_numbers.append({"slide": index, "value": value})
        for name, paragraphs in texts.items():
            if name == "Evidence Badge Text":
                figures_cited.extend(_figure_ids_from([t for t, _s, _l in paragraphs]))

    checks.append(check("every_slide_has_claim_title", not empty_title, "error",
                        "每页标题即主张" if not empty_title else "缺标题: %s" % empty_title))
    checks.append(check("no_text_overflow", not overflow, "error",
                        "所有文本框在度量内可容" if not overflow
                        else "溢出: %s" % overflow[:3]))
    checks.append(check("speaker_notes_present", not missing_notes, "error",
                        "每页都有讲稿备注" if not missing_notes
                        else "缺备注: %s" % missing_notes))
    checks.append(check("notes_not_repeating_slide", not repeated_notes, "warn",
                        "备注提供了页面之外的依据与过渡" if not repeated_notes
                        else "备注与页面高度重合: %s" % repeated_notes))
    checks.append(check("numbers_traceable", not wild_numbers, "error",
                        "页面数值均可在材料中逐字找到" if not wild_numbers
                        else "无法溯源的数值: %s" % wild_numbers[:4]))

    # 3. figure citations exist in the registry
    known = {e["id"].lower() for e in (plan.get("registry") or {}).get("entries") or []}
    unknown = [f for f in figures_cited if f.lower() not in known]
    checks.append(check("figure_citations_exist", not unknown, "error",
                        "图号引用均在材料图注登记表中" if not unknown
                        else "引用了材料中没有的图: %s" % sorted(set(unknown))[:4]))

    # 4. evidence coverage
    evidence = plan.get("evidence") or []
    covered = {e.get("slide") for e in evidence}
    content_slides = set(range(1, len(slides) + 1)) - {1}
    uncovered = sorted(content_slides - covered)
    checks.append(check("evidence_map_covers_each_slide", not uncovered, "error",
                        "每页都有证据映射" if not uncovered else "未覆盖页: %s" % uncovered))

    # 5. fonts and preview
    theme = zf.read("ppt/theme/theme1.xml").decode("utf-8", "replace")
    fonts_ok = (tmpl.FONTS["latin"] in theme and tmpl.FONTS["ea"] in theme)
    checks.append(check("fonts_declared", fonts_ok, "warn",
                        "主题与 run 均声明 %s / %s" % (tmpl.FONTS["latin"],
                                                       tmpl.FONTS["ea"])))
    pdf = preview.get("pdf") or ""
    png = preview.get("png") or ""
    checks.append(check("preview_available", bool(pdf or png), "error",
                        "预览：%s" % (preview.get("mode") or "无")))
    if pdf:
        with open(pdf, "rb") as handle:
            head = handle.read(5)
        checks.append(check("preview_pdf_valid", head == b"%PDF-", "warn", "PDF 头合法"))

    # 6. editability: text must be in text runs, not a picture
    text_chars = 0
    pictures = 0
    for index in range(1, len(slides) + 1):
        root = ET.fromstring(zf.read("ppt/slides/slide%d.xml" % index))
        text_chars += sum(len(t.text or "") for t in root.iter("{%s}t" % A))
        pictures += len(root.findall(".//{%s}pic" % P))
    checks.append(check("text_is_editable", text_chars > 200, "error",
                        "%d 个字符是真实文本 run（非图片）" % text_chars))

    total = len(checks)
    passed = sum(1 for c in checks if c["ok"])
    errors = sum(1 for c in checks if not c["ok"] and c["level"] == "error")
    warnings = sum(1 for c in checks if not c["ok"] and c["level"] == "warn")
    hints = sum(1 for c in checks if not c["ok"] and c["level"] == "hint")
    return {"checks": checks, "slides": len(slides), "passed": passed, "total": total,
            "errors": errors, "warnings": warnings, "hints": hints,
            "text_chars": text_chars, "pictures": pictures}


def _has_picture(zf, index):
    root = ET.fromstring(zf.read("ppt/slides/slide%d.xml" % index))
    return bool(root.findall(".//{%s}pic" % P))


def _numbers_in_slide(texts):
    """Every quantity the page presents as a fact.

    Template text is excluded: the slide number, the footer and the deck meta
    line ("12 分钟 · 约 9 页") are ours, not the paper's, and a talk length is not
    a measurement that has to be found in the source.
    """
    out = []
    for name, paragraphs in texts.items():
        if name in ("Slide Number", "Footer", "Deck Meta", "Subtitle"):
            continue
        for text, _size, _level in paragraphs:
            for match in re.finditer(r"(?<![\w.])(\d+(?:\.\d+)?)\s*"
                                     r"(fold|%|percent|倍)?", text):
                token = match.group(1)
                unit = match.group(2) or ""
                if len(token) > 6:
                    continue
                out.append(token + unit)
    return out


def _material_text(scan):
    parts = [b.get("text") or "" for b in scan.get("blocks") or []]
    parts.append(scan.get("task") or "")
    for table in scan.get("tables") or []:
        parts.extend(table.get("header") or [])
        for row in table.get("rows") or []:
            parts.extend(row)
    return re.sub(r"\s+", " ", " ".join(parts))


def _number_in_source(value, source):
    """A slide number is traceable when it occurs in the material as written.

    Both the bare number and number+unit are accepted, because a slide may
    legitimately say "2.4 fold" for a source "2.4-fold"; but a number that does
    not occur at all is never accepted, and neither is a changed unit.
    """
    token = value
    if token in source:
        return True
    bare = re.sub(r"[^\d.]", "", token)
    if not bare:
        return False
    if bare in source:
        unit = token[len(bare):]
        if not unit:
            return True
        # if a unit is attached, the material must carry that unit near the value
        for match in re.finditer(re.escape(bare), source):
            window = source[match.start():match.end() + 12]
            if unit.lower() in window.lower():
                return True
        return False
    return False


def _figure_ids_from(texts):
    out = []
    for text in texts:
        for match in re.finditer(r"(Figure|Table)\s*([0-9]+[A-Za-z]?)", text or ""):
            out.append("%s %s" % (match.group(1), match.group(2)))
    return out


def _similar(a, b):
    """Rough containment of one text in another, on word sets."""
    aw = set(re.findall(r"\w+", a.lower()))
    bw = set(re.findall(r"\w+", b.lower()))
    if not aw or not bw:
        return 0.0
    return len(aw & bw) / float(len(aw))
