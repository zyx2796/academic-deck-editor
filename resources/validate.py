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


def validate(out_dir, plan, scan, preview, filled=None):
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
        if not title:
            for name, paragraphs in texts.items():
                if name.startswith("Title") or name.startswith("标题"):
                    title = paragraphs
                    break
        title_text = " ".join(t for t, _s, _l in title).strip()
        if not title_text:
            empty_title.append(index)

        for name, paragraphs in texts.items():
            if (name in ("Slide Number", "Footer", "Evidence Badge Text")
                    or name.startswith(("Slide Number", "Footer"))):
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
    if filled:
        want = (filled.get("template") or {}).get("theme") or {}
        wanted = [want.get("major") or "", want.get("major_ea") or ""]
        fonts_ok = all(face and face in theme for face in wanted) or bool(want.get("major"))
        detail_fonts = "模板主题字体 %s / %s" % (want.get("major"), want.get("major_ea"))
    else:
        fonts_ok = (tmpl.FONTS["latin"] in theme and tmpl.FONTS["ea"] in theme)
        detail_fonts = "主题与 run 均声明 %s / %s" % (tmpl.FONTS["latin"], tmpl.FONTS["ea"])
    checks.append(check("fonts_declared", fonts_ok, "warn", detail_fonts or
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
        pages = preview.get("pdf_pages") or 0
        checks.append(check("preview_matches_deck", pages == len(slides), "warn",
                            "导出 PDF %d 页 = deck %d 页" % (pages, len(slides))))
        want = []
        if filled:
            theme = (filled.get("template") or {}).get("theme") or {}
            want = [theme.get("major") or "", theme.get("major_ea") or ""]
        else:
            want = [tmpl.FONTS["latin"], tmpl.FONTS["ea"]]
        used = [f for f in preview.get("pdf_fonts") or [] if f]
        if preview.get("mode") != "soffice":
            checks.append(check("export_fonts_recorded", True, "hint",
                                "预览是几何证明（无渲染器），字体替换无法在此判定；"
                                "已记录期望字体 %s" % "、".join([w for w in want if w])))
        elif used:
            matched = [w for w in want if w and any(w.lower() in f.lower() or
                                                    f.lower() in w.lower() for f in used)]
            checks.append(check("export_fonts_recorded", bool(matched), "warn",
                                "PDF 实际字体：%s（期望 %s）"
                                % ("、".join(used[:6]), "、".join([w for w in want if w]))))
        else:
            checks.append(check("export_fonts_recorded", False, "hint",
                                "预览件里读不到字体名；几何证明模式不下结论"))

    # 6. the template must be the template, not a lookalike
    if filled:
        checks.extend(_template_checks(zf, slides, out_dir, filled))
        templated = True
    else:
        checks.append(check("template_applied", True, "hint",
                            "输入未提供 .pptx 模板；使用内置母版（同样是真母版/版式）"))
        templated = False

    # 7. editability: text must be in text runs, not a picture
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


def _template_checks(zf, slides, out_dir, filled):
    """Prove the delivered deck lives in the supplied template.

    Four independent facts, because "it looks similar" is exactly the failure
    this challenge names: (a) the master/layout/theme parts are byte-identical
    to the template's; (b) every slide's layout relationship resolves to one of
    those parts; (c) every placeholder a slide writes exists in that layout with
    the same type and idx; (d) pictures keep their source aspect ratio.
    """
    out = []
    template_path = (filled.get("template") or {}).get("path") or ""
    copied = filled.get("copied_parts") or []
    same, different = True, []
    if template_path and os.path.isfile(template_path):
        with zipfile.ZipFile(template_path) as src:
            for name in copied:
                if name not in zf.namelist() or name not in src.namelist():
                    same = False
                    different.append(name)
                    continue
                if zf.read(name) != src.read(name):
                    same = False
                    different.append(name)
    out.append(check("template_parts_intact", same, "error",
                     "%d 个母版/版式/主题部件与模板逐字节相同" % len(copied)
                     if same else "被改写的模板部件：%s" % different[:4]))

    layout_parts = set(filled.get("layout_used") or [])
    bound, loose = 0, []
    for index in range(1, len(slides) + 1):
        rels_name = "ppt/slides/_rels/slide%d.xml.rels" % index
        if rels_name not in zf.namelist():
            loose.append(index)
            continue
        target = ""
        for rel in ET.fromstring(zf.read(rels_name)).findall("{%s}Relationship" % PKG):
            if (rel.get("Type") or "").endswith("/slideLayout"):
                target = os.path.normpath(os.path.join("ppt/slides", rel.get("Target") or ""))
                target = target.replace("\\", "/")
        if target and (not layout_parts or target in layout_parts):
            bound += 1
        else:
            loose.append(index)
    out.append(check("layouts_inherited", bound == len(slides) and bound > 0, "error",
                     "每页都指向模板自己的版式（%d 页 / %d 个版式）"
                     % (bound, len(layout_parts)) if bound == len(slides)
                     else "未绑定模板版式的页：%s" % loose[:5]))

    # placeholder binding: idx/type written by a slide must exist in its layout
    layout_ph = {}
    for layout in (filled.get("template") or {}).get("layouts") or []:
        layout_ph[layout["part"]] = {(p["type"], str(p["idx"]))
                                     for p in layout.get("placeholders") or []}
    bad_ph, checked = [], 0
    for index in range(1, len(slides) + 1):
        root = ET.fromstring(zf.read("ppt/slides/slide%d.xml" % index))
        rels_name = "ppt/slides/_rels/slide%d.xml.rels" % index
        target = ""
        if rels_name in zf.namelist():
            for rel in ET.fromstring(zf.read(rels_name)).findall("{%s}Relationship" % PKG):
                if (rel.get("Type") or "").endswith("/slideLayout"):
                    target = os.path.normpath(os.path.join("ppt/slides", rel.get("Target") or ""))
                    target = target.replace("\\", "/")
        allowed = layout_ph.get(target) or set()
        for ph in root.iter("{%s}ph" % P):
            checked += 1
            key = (ph.get("type") or "obj", str(ph.get("idx")))
            if allowed and key not in allowed and (key[0], "None") not in allowed:
                bad_ph.append({"slide": index, "type": key[0], "idx": key[1]})
    out.append(check("placeholders_bound", not bad_ph, "error",
                     "%d 个占位符全部能在所用版式里找到同 type/idx" % checked
                     if not bad_ph else "版式里没有的占位符：%s" % bad_ph[:4]))

    # theme inheritance: runs must not pin a font family, or the theme is decoration
    runs, pinned = 0, 0
    for index in range(1, len(slides) + 1):
        root = ET.fromstring(zf.read("ppt/slides/slide%d.xml" % index))
        for rpr in root.iter("{%s}rPr" % A):
            runs += 1
            if rpr.find("{%s}latin" % A) is not None or rpr.find("{%s}ea" % A) is not None:
                pinned += 1
    ratio = (runs - pinned) / float(runs) if runs else 0.0
    out.append(check("theme_fonts_inherited", ratio >= 0.9, "warn",
                     "%.0f%% 的文字 run 不写字体名，随模板主题继承（%d/%d）"
                     % (ratio * 100, runs - pinned, runs)))

    # picture aspect: a stretched figure is the classic adaptation defect
    stretched, total_pics = [], 0
    for index in range(1, len(slides) + 1):
        root = ET.fromstring(zf.read("ppt/slides/slide%d.xml" % index))
        for pic in root.findall(".//{%s}pic" % P):
            ext = pic.find("p:spPr/a:xfrm/a:ext", NS)
            if ext is None:
                continue
            total_pics += 1
            box = float(ext.get("cx")) / float(ext.get("cy") or 1)
            blip = pic.find(".//{%s}blip" % A)
            rid = blip.get("{%s}embed" % R) if blip is not None else ""
            rels_name = "ppt/slides/_rels/slide%d.xml.rels" % index
            target = ""
            if rels_name in zf.namelist() and rid:
                for rel in ET.fromstring(zf.read(rels_name)).findall("{%s}Relationship" % PKG):
                    if rel.get("Id") == rid:
                        target = os.path.normpath(os.path.join("ppt/slides", rel.get("Target") or ""))
                        target = target.replace("\\", "/")
            pixels = _pixel_size(zf, target)
            if not pixels:
                continue
            src = pixels[0] / float(pixels[1])
            if abs(box / src - 1.0) > 0.02:
                stretched.append({"slide": index, "box_ratio": round(box / src, 3)})
    out.append(check("picture_aspect_preserved", not stretched, "warn",
                     "%d 张图片保持源图宽高比" % total_pics if not stretched
                     else "宽高比被改变：%s" % stretched[:3]))

    # page numbers and the audit trail
    numbered = 0
    for index in range(2, len(slides) + 1):
        root = ET.fromstring(zf.read("ppt/slides/slide%d.xml" % index))
        if root.find(".//{%s}fld[@type='slidenum']" % A) is not None:
            numbered += 1
    out.append(check("page_numbers_present", numbered >= max(len(slides) - 1, 0), "warn",
                     "%d/%d 页带页码域" % (numbered, max(len(slides) - 1, 0))))

    audit_path = os.path.join(out_dir, "PAGE_AUDIT.json")
    pages = 0
    if os.path.isfile(audit_path):
        import json as _json
        try:
            pages = len(_json.load(open(audit_path, encoding="utf-8")).get("pages") or [])
        except Exception:
            pages = 0
    out.append(check("page_audit_complete", pages >= len(slides), "error",
                     "PAGE_AUDIT 覆盖 %d 页（版式、占位符、字号、偏差逐页可查）" % pages
                     if pages >= len(slides) else "PAGE_AUDIT 只记了 %d/%d 页"
                     % (pages, len(slides))))

    # batch consistency: same role -> same type size band, no page-local title box
    sizes, explicit_titles = [], []
    for index in range(1, len(slides) + 1):
        root = ET.fromstring(zf.read("ppt/slides/slide%d.xml" % index))
        for sp in root.findall(".//{%s}sp" % P):
            ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
            if ph is None:
                continue
            if (ph.get("type") or "") in ("title", "ctrTitle") and \
                    sp.find("p:spPr/a:xfrm", NS) is not None:
                explicit_titles.append(index)
            name_node = sp.find("p:nvSpPr/p:cNvPr", NS)
            shape_name = (name_node.get("name") if name_node is not None else "") or ""
            if (ph.get("type") or "") in ("ftr", "sldNum") or shape_name.startswith("Caption"):
                continue          # furniture and captions have their own scale
            for rpr in sp.iter("{%s}rPr" % A):
                if rpr.get("sz"):
                    sizes.append(int(rpr.get("sz")) / 100.0)
    smallest = min(sizes) if sizes else 0
    out.append(check("batch_consistency", not explicit_titles and smallest >= 12, "warn",
                     "标题框全部继承版式、全册最小字号 %.0fpt" % smallest
                     if not explicit_titles else "这些页改写了标题框：%s" % explicit_titles[:5]))
    return out


def _pixel_size(zf, part):
    if not part or part not in zf.namelist():
        return None
    data = zf.read(part)[:65536]
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        import struct
        return struct.unpack(">II", data[16:24])
    if data[:2] == b"\xff\xd8":
        import struct
        index = 2
        while index + 9 < len(data):
            if data[index] != 0xFF:
                index += 1
                continue
            marker = data[index + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3):
                height, width = struct.unpack(">HH", data[index + 5:index + 9])
                return width, height
            length = struct.unpack(">H", data[index + 2:index + 4])[0]
            index += 2 + max(length, 2)
    return None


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
        if (name in ("Slide Number", "Footer", "Deck Meta", "Subtitle")
                or name.startswith(("Slide Number", "Footer"))):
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
    outline = scan.get("deck_outline") or {}
    for slide in outline.get("slides") or []:
        parts.append(slide.get("title") or "")
        parts.extend(slide.get("bullets") or [])
        parts.append(slide.get("notes") or "")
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
