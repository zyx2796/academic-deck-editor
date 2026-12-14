"""Deliver the planned deck *inside the supplied template*.

The task's first failure mode is "the template was not actually applied": the
deck looks vaguely similar, but its slides do not reference the template's
layouts, do not inherit the theme fonts, and quietly keep their own geometry.
This module exists to make that impossible.

What it does, in order:

1. open the template package and keep every part that is not a slide;
2. pick, per page, the template layout whose placeholder signature fits the page
   (title page -> title layout, section -> section header, content -> one- or
   two-content layout);
3. write each slide as a *reference* to that layout, with text in placeholders
   matched by (type, idx) and **no explicit font family and no explicit colour**,
   so the runs inherit the theme's major/minor fonts and scheme colours;
4. measure the real placeholder geometry read from the template before placing
   text, shrinking only inside `[body_min, plan size]` and dropping bullets (with
   a record) rather than going below the readable floor;
5. place pictures with a contain-fit inside the picture placeholder, so the
   aspect ratio the paper drew is the aspect ratio the slide shows;
6. keep the template's notes master (or add one) and write real speaker notes.

Everything that was copied rather than written is reported in `audit`, so the
validator can prove the master/layouts/theme in the output are byte-identical to
the template's.
"""

import hashlib
import os
import re
import zipfile

import xml.etree.ElementTree as ET

from . import ooxml, textfit, tmpl, tplread

NS = tplread.NS
P, A, R = tplread.P, tplread.A, tplread.R
for _prefix, _uri in NS.items():
    if _prefix != "rel":
        ET.register_namespace(_prefix, _uri)

HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NS_MAP = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
          'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
          'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
REL_HEAD = ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
            'relationships">')
IMAGE_CT = {"png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg",
            "gif": "image/gif", "bmp": "image/bmp"}
BODY_MIN = 14.0
TITLE_MIN = 22.0


def esc(text):
    return ooxml.esc(text)


# ------------------------------------------------------------------ layout
def _has(layout, kind):
    return [p for p in layout["placeholders"] if p["type"] == kind]


def _content_ph(layout):
    out = [p for p in layout["placeholders"]
           if p["type"] in ("body", "obj", "subTitle", "tx", "pic")]
    return out


def choose_layout(pkg, role, wants_figure=False):
    """Pick the template's own layout for this page, by placeholder signature.

    The choice is made from what the layout *contains* (a centred title, a body,
    a picture frame, two content frames), not from its file name: real templates
    name their layouts in Chinese, in English, or not at all.
    """
    desired = {"title": ("title", "cover"),
               "section": ("secHead", "section"),
               "statement": ("titleOnly", "tx", "obj"),
               "question": ("obj", "tx", "twoObj"),
               "approach": ("obj", "twoObj", "tx"),
               "evidence": ("obj", "twoObj", "picTx", "txAndObj"),
               "data": ("obj", "titleOnly", "tx"),
               "limitation": ("obj", "twoObj", "tx"),
               "conclusion": ("tx", "titleOnly", "obj")}.get(role, ("obj", "tx", "titleOnly"))

    best, best_score = None, -99.0
    for layout in pkg.layouts:
        kind = (layout["type"] or "").lower()
        name = (layout["name"] or "").lower()
        if any(bad in name for bad in ("handout", "备注", "notes")):
            continue
        titles = _has(layout, "ctrTitle") + _has(layout, "title")
        bodies = _content_ph(layout)
        pics = _has(layout, "pic")
        score = 0.0
        if kind in desired:
            score += 6.0 - 1.5 * desired.index(kind)
        elif "title" in name and role == "title":
            score += 4.0
        elif "section" in name and role == "section":
            score += 4.0
        score += 2.0 * bool(titles)
        score += 1.4 if bodies else -3.0
        score += 1.2 * min(len(bodies), 2)
        if wants_figure:
            score += 3.0 if pics else 0.0
            score += 0.8 if len(bodies) >= 2 else 0.0
        if role == "title":
            score += 3.0 if _has(layout, "ctrTitle") else 0.0
            score -= 2.5 if bodies else 0.0
        if role == "statement":
            score += 1.0 if not bodies else 0.0
        if kind == "blank":
            score -= 2.0
        if score > best_score:
            best, best_score = layout, score
    return best or (pkg.layouts[0] if pkg.layouts else None)


# ------------------------------------------------------------------ writers
def _run(text, size_pt, scheme=None, bold=False):
    bits = ['<a:rPr lang="zh-CN" altLang="en-US" sz="%d"' % int(round(size_pt * 100))]
    if bold:
        bits.append(' b="1"')
    bits.append(' dirty="0">')
    if scheme:
        bits.append('<a:solidFill><a:schemeClr val="%s"/></a:solidFill>' % scheme)
    bits.append("</a:rPr>")
    return "<a:r>%s<a:t>%s</a:t></a:r>" % ("".join(bits), esc(text))


def _para(text, size_pt, level=0, bullet=None, space_before=None, scheme=None,
          bold=False):
    ppr = ['<a:pPr lvl="%d"' % level]
    if space_before:
        ppr.append(' spcBef="%d"' % int(space_before * 100))
    ppr.append(">")
    if bullet == "•":
        ppr.append('<a:buFont typeface="Arial"/><a:buChar char="•"/>')
    elif bullet == "–":
        ppr.append('<a:buFont typeface="Arial"/><a:buChar char="–"/>')
    elif bullet is None:
        ppr.append("<a:buNone/>")
    ppr.append("</a:pPr>")
    return "<a:p>%s%s</a:p>" % ("".join(ppr), _run(text, size_pt, scheme, bold))


def _fld(text, size_pt, field_type="slidenum", scheme=None):
    bits = ['<a:rPr lang="zh-CN" altLang="en-US" sz="%d" dirty="0">'
            % int(round(size_pt * 100))]
    if scheme:
        bits.append('<a:solidFill><a:schemeClr val="%s"/></a:solidFill>' % scheme)
    bits.append("</a:rPr>")
    return ('<a:fld id="{5C7A1F3E-9B2D-4E11-A0C4-3E7C1D2B9F11}" type="%s">%s'
            '<a:t>%s</a:t></a:fld>' % (field_type, "".join(bits), esc(text)))


def _text_shape(sid, name, ph_type, idx, paragraphs, xfrm=None):
    nv = ('<p:nvSpPr><p:cNvPr id="%d" name="%s"/><p:cNvSpPr><a:spLocks noGrp="1"/>'
          "</p:cNvSpPr><p:nvPr>" % (sid, esc(name)))
    if ph_type:
        nv += '<p:ph type="%s"' % ph_type
        if idx is not None:
            nv += ' idx="%s"' % idx
        nv += "/>"
    nv += "</p:nvPr></p:nvSpPr>"
    sppr = "<p:spPr/>"
    if xfrm:
        sppr = ('<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>'
                "</a:xfrm></p:spPr>" % (tmpl.emu(xfrm["x"]),
                                        tmpl.emu(xfrm["y"]),
                                        tmpl.emu(xfrm["w"]),
                                        tmpl.emu(xfrm["h"])))
    body = ('<p:txBody><a:bodyPr wrap="square"><a:normAutofit/></a:bodyPr>'
            "<a:lstStyle/>%s</p:txBody>" % "".join(paragraphs))
    return "<p:sp>%s%s%s</p:sp>" % (nv, sppr, body)


def _pic_shape(sid, name, rel_id, box):
    return ('<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s"/><p:cNvPicPr>'
            '<a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch>'
            "</p:blipFill><p:spPr><a:xfrm><a:off x=\"%d\" y=\"%d\"/>"
            '<a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
            "</a:prstGeom></p:spPr></p:pic>"
            % (sid, esc(name), rel_id, tmpl.emu(box["x"]), tmpl.emu(box["y"]),
               tmpl.emu(box["w"]), tmpl.emu(box["h"])))


def _slide_xml(shapes):
    tree = ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/>'
            "<p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>"
            '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/>'
            "</a:xfrm></p:grpSpPr>%s</p:spTree>" % "".join(shapes))
    return (HEAD + "<p:sld %s><p:cSld>%s</p:cSld><p:clrMapOvr><a:masterClrMapping/>"
            "</p:clrMapOvr></p:sld>" % (NS_MAP, tree))


def _notes_xml(text, totals):
    lines = [line.strip() for line in str(text or "").splitlines() if line.strip()]
    paras = "".join(_para(line, 12, bullet=None, space_before=3 if i else 0,
                          scheme="tx1") if not line.startswith(("•", "-"))
                    else _para(line.lstrip("•- "), 12, bullet="•",
                               space_before=3 if i else 0, scheme="tx1")
                    for i, line in enumerate(lines)) or _para("", 12, scheme="tx1")
    shapes = [
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>',
        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/>'
        '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/>'
        '</p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>%s</p:txBody></p:sp>'
        % paras,
    ]
    tree = ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/>'
            '</p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
            '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>%s'
            "</p:spTree>" % "".join(shapes))
    return (HEAD + "<p:notes %s><p:cSld>%s</p:cSld><p:clrMapOvr><a:masterClrMapping/>"
            "</p:clrMapOvr></p:notes>" % (NS_MAP, tree))


# ------------------------------------------------------------------ fitting
def _fit_title(title, box, start_pt, floor_pt):
    width_pt = box["w"] * 72.0 - 8.0
    height_pt = box["h"] * 72.0
    size = float(start_pt)
    while size > floor_pt:
        lines = textfit.wrap(title, width_pt, size)
        if len(lines) * size * textfit.LINE_FACTOR <= height_pt * 0.95:
            return size, lines
        size -= 1.0
    return floor_pt, textfit.wrap(title, width_pt, floor_pt)


def _fit_bullets(bullets, box, start_pt, floor_pt):
    """Largest size that fits, then bullets dropped from the end if needed."""
    width_pt = box["w"] * 72.0 - 16.0
    height_pt = box["h"] * 72.0
    paras = [{"text": b["text"], "level": b.get("level", 0)} for b in bullets]
    size, need = textfit.fit_size(paras, width_pt, height_pt, start_pt, floor_pt)
    kept, dropped = list(bullets), []
    if size is None:
        size = floor_pt
        while kept:
            paras = [{"text": b["text"], "level": b.get("level", 0)} for b in kept]
            ok, _need = textfit.fits(paras, width_pt, height_pt, floor_pt,
                                     sub_size_pt=floor_pt - 1.0)
            if ok:
                break
            dropped.insert(0, kept.pop())
    return size, kept, dropped


def _contain(box, width_px, height_px):
    """Largest centred box inside `box` with the source aspect ratio."""
    if not width_px or not height_px:
        return dict(box), 1.0
    src = float(width_px) / float(height_px)
    scale = min(box["w"] / width_px, box["h"] / height_px)
    w, h = width_px * scale, height_px * scale
    return ({"x": box["x"] + (box["w"] - w) / 2.0,
             "y": box["y"] + (box["h"] - h) / 2.0, "w": w, "h": h},
            round((w / h) / src, 4))


def _split_body(box, text_share=0.55, gutter=0.28):
    width = box["w"] - gutter
    left = {"x": box["x"], "y": box["y"], "w": width * text_share, "h": box["h"]}
    right = {"x": box["x"] + width * text_share + gutter, "y": box["y"],
             "w": width * (1.0 - text_share), "h": box["h"]}
    return left, right


# ------------------------------------------------------------------ build
def build(template_path, plan, out_dir, media=None, footer="", when=None):
    pkg = tplread.Package(template_path)
    parts = {name: data for name, data in pkg.parts.items()
             if not name.startswith(("ppt/slides/", "ppt/notesSlides/"))}
    media = media or {}
    used_media = set()
    slides = plan.get("slides") or []
    audit = []
    deviations = []
    slide_parts, rels_parts, notes_parts, notes_rels = {}, {}, {}, {}

    # notes master: reuse the template's, or add our own so notes always open
    notes_master_part = ""
    for rid, (kind, target) in pkg.pres_rels.items():
        if kind.endswith("/notesMaster"):
            notes_master_part = tplread._norm("ppt/" + target)
            break
    added_notes_master = False
    if not notes_master_part:
        notes_master_part = "ppt/notesMasters/notesMaster1.xml"
        parts[notes_master_part] = ooxml._notes_master()
        theme_part = pkg.theme.get("part") or "ppt/theme/theme1.xml"
        rel_target = os.path.relpath(theme_part, "ppt/notesMasters").replace("\\", "/")
        parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = (
            REL_HEAD + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships/theme" Target="%s"/></Relationships>'
            % rel_target)
        added_notes_master = True

    media_serial = len([n for n in parts if n.startswith("ppt/media/")]) + 1

    for index, slide in enumerate(slides, 1):
        has_figure = bool(slide.get("figure"))
        layout = choose_layout(pkg, slide.get("role") or "evidence", has_figure)
        if layout is None:
            raise RuntimeError("template has no slide layout to fill")
        ph = {p["type"]: p for p in layout["placeholders"] if p["box"]}
        title_ph = ph.get("ctrTitle") or ph.get("title")
        # a content layout often carries a second body frame for the caption.
        # Taking "the last body placeholder" shrank the text box to 0.86 in and
        # then reported that no bullet fitted -- the geometry was picked, not
        # measured, so pick the largest frame and keep the rest as caption slots.
        bodies = [p for p in layout["placeholders"]
                  if p["type"] in ("body", "obj", "subTitle", "tx") and p["box"]]
        bodies.sort(key=lambda p: -(p["box"]["w"] * p["box"]["h"]))
        body_ph = bodies[0] if bodies else None
        caption_ph = bodies[1] if len(bodies) > 1 else None
        pic_ph = ph.get("pic")
        shapes, sid = [], 10
        used = []
        shape_notes = []

        title = str(slide.get("title") or "").replace("**", "").strip()
        if title and title_ph:
            size, lines = _fit_title(title, title_ph["box"],
                                     slide.get("title_size") or 30, TITLE_MIN)
            paras = [_para(" ".join(lines) if len(lines) > 1 else lines[0], size,
                           bullet=None)]
            shapes.append(_text_shape(sid, "Title", title_ph["type"], title_ph["idx"],
                                      paras))
            sid += 1
            used.append({"type": title_ph["type"], "idx": title_ph["idx"], "role": "title",
                         "box_in": _box_list(title_ph["box"]), "size_pt": size,
                         "lines": len(lines)})
        elif title:
            shape_notes.append("模板该版式没有标题占位符，标题写在正文首行")

        body_box = body_ph["box"] if body_ph else None
        pic_box = pic_ph["box"] if pic_ph else None
        if has_figure and body_box and not pic_box:
            body_box, pic_box = _split_body(body_box)
            deviations.append({"slide": index, "kind": "no_picture_placeholder",
                               "detail": "版式无图片占位符，正文占位符按 55/45 分栏，"
                                         "图片框由正文框推算（几何见本页 box_in）"})
        bullets = slide.get("bullets") or []
        if body_box and bullets:
            # readability floor: the task names "shrunk until nobody can read it"
            # as a failure, so we stop at 16 pt and drop a bullet instead
            floor = max(BODY_MIN, min(16.0, (body_ph.get("size_pt") or 18.0)))
            size, kept, dropped = _fit_bullets(bullets, body_box,
                                              slide.get("body_size") or 18.0, floor)
            paras = []
            if shape_notes:
                paras.append(_para(shape_notes.pop(), size, bullet=None, scheme="tx1"))
                title = ""
            for no, bullet in enumerate(kept):
                level = bullet.get("level", 0)
                paras.append(_para(bullet["text"], size - (1.5 if level else 0.0),
                                   level=level, bullet="•" if not level else "–",
                                   space_before=6 if no else 0))
            xfrm = None
            if pic_box:
                xfrm = body_box
            shapes.append(_text_shape(sid, "Content Placeholder 2", body_ph["type"],
                                      body_ph["idx"], paras, xfrm=xfrm))
            sid += 1
            used.append({"type": body_ph["type"], "idx": body_ph["idx"], "role": "body",
                         "box_in": _box_list(body_box), "size_pt": size,
                         "bullets_in": len(bullets), "bullets_out": len(kept)})
            if dropped:
                slide.setdefault("_dropped", []).extend(dropped)
                detail = ("正文框在 %.0fpt 下只能放下 %d 条要点，%d 条移出页面"
                          "并保留在证据映射" % (size, len(kept), len(dropped)))
                deviations.append({"slide": index, "kind": "bullets_dropped",
                                   "detail": detail})
                plan.setdefault("changes", []).append(
                    {"slide": index, "action": "bullet_moved_out", "detail": detail,
                     "text": (dropped[0].get("text") or "")[:80]})

        table = slide.get("table")
        if table and body_box:
            shapes.append(ooxml._table(sid, "Table 1", body_box, table))
            sid += 1
            used.append({"type": "table", "idx": None, "role": "table",
                         "box_in": _box_list(body_box), "rows": len(table)})

        figure_rel = ""
        if has_figure and pic_box:
            figure = slide["figure"]
            name = figure.get("media") or ""
            blob = media.get(name)
            if blob:
                if name not in used_media:
                    media_serial += 1
                    used_media.add(name)
                target = "ppt/media/" + name
                parts[target] = blob
                figure_rel = "rId2"
                fitted, ratio = _contain(pic_box, *(figure.get("pixels") or [0, 0]))
                figure["box"] = fitted
                shapes.append(_pic_shape(sid, "Figure %s" % (figure.get("id") or ""),
                                         "rId2", fitted))
                sid += 1
                used.append({"type": "picture", "idx": None, "role": "figure",
                             "box_in": _box_list(fitted), "aspect_ratio": ratio,
                             "pixels": figure.get("pixels")})
                if ratio and abs(ratio - 1.0) > 0.01:
                    deviations.append({"slide": index, "kind": "aspect_changed",
                                       "detail": "图片框宽高比与源图相差 %.1f%%"
                                                 % (abs(ratio - 1.0) * 100)})
            else:
                slide.pop("figure", None)

        caption = str(slide.get("caption") or "").strip()
        if caption and caption_ph is not None and caption_ph is not body_ph:
            size = min(11.0, caption_ph.get("size_pt") or 11.0)
            shapes.append(_text_shape(sid, "Caption", caption_ph["type"],
                                      caption_ph["idx"],
                                      [_para(caption, size, bullet=None, scheme="tx1")]))
            sid += 1
            used.append({"type": caption_ph["type"], "idx": caption_ph["idx"],
                         "role": "caption", "box_in": _box_list(caption_ph["box"]),
                         "size_pt": size})

        for kind, label in (("ftr", footer), ("sldNum", "%d / %d" % (index, len(slides)))):
            node = ph.get(kind)
            if not node:
                continue
            if kind == "ftr" and not label:
                continue
            paras = ([_para(label, node.get("size_pt") or 10, bullet=None, scheme="tx1")]
                     if kind == "ftr" else [_fld(label, node.get("size_pt") or 10)])
            name = "Slide Number" if kind == "sldNum" else "Footer"
            shapes.append(_text_shape(sid, name, kind, node["idx"], paras))
            sid += 1

        slide_parts[index] = _slide_xml(shapes)
        rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
                'officeDocument/2006/relationships/slideLayout" Target="%s"/>'
                % os.path.relpath(layout["part"], "ppt/slides").replace("\\", "/")]
        if figure_rel:
            rels.append('<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/'
                        'officeDocument/2006/relationships/image" Target="../media/%s"/>'
                        % (slide["figure"]["media"]))
        rels.append('<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/'
                    'officeDocument/2006/relationships/notesSlide" '
                    'Target="../notesSlides/notesSlide%d.xml"/>' % index)
        rels_parts[index] = REL_HEAD + "".join(rels) + "</Relationships>"
        notes_parts[index] = _notes_xml(slide.get("notes") or "", len(slides))
        notes_rels[index] = (REL_HEAD + '<Relationship Id="rId1" '
                             'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                             'relationships/notesMaster" Target="../notesMasters/%s"/>'
                             '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/'
                             'officeDocument/2006/relationships/slide" '
                             'Target="../slides/slide%d.xml"/></Relationships>'
                             % (os.path.basename(notes_master_part), index))

        audit.append({
            "slide": index,
            "role": slide.get("role"),
            "title": title[:80],
            "layout": layout["name"],
            "layout_part": layout["part"],
            "layout_type": layout["type"],
            "placeholders": used,
            "notes_chars": len(slide.get("notes") or ""),
            "deviations": [d["detail"] for d in deviations if d["slide"] == index],
        })

    # presentation.xml: string surgery, not re-serialisation.  Real templates
    # carry namespace declarations (mc:Ignorable="p14" and friends) that a
    # tree rewrite silently drops, which turns a valid deck into one PowerPoint
    # refuses to open.
    pres_xml = _text(parts["ppt/presentation.xml"])
    ids = "".join('<p:sldId id="%d" r:id="rIdS%d"/>' % (255 + i, i)
                  for i in range(1, len(slides) + 1))
    if re.search(r"<p:sldIdLst\s*/>", pres_xml):
        pres_xml = re.sub(r"<p:sldIdLst\s*/>", "<p:sldIdLst>%s</p:sldIdLst>" % ids, pres_xml)
    elif re.search(r"<p:sldIdLst>.*?</p:sldIdLst>", pres_xml, re.S):
        pres_xml = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>",
                          "<p:sldIdLst>%s</p:sldIdLst>" % ids, pres_xml, count=1, flags=re.S)
    else:
        pres_xml = pres_xml.replace(
            "<p:sldSz",
            '<p:sldIdLst>%s</p:sldIdLst><p:sldSz' % ids, 1)
    if added_notes_master and "<p:notesMasterIdLst" not in pres_xml:
        pres_xml = pres_xml.replace(
            "<p:sldIdLst>",
            '<p:notesMasterIdLst><p:notesMasterId r:id="rIdNotesMaster"/>'
            "</p:notesMasterIdLst><p:sldIdLst>", 1)
    parts["ppt/presentation.xml"] = pres_xml

    pres_rels = pkg.pres_rels
    rel_xml = []
    for rid, (kind, target) in pres_rels.items():
        if kind.endswith("/slide"):
            continue
        rel_xml.append('<Relationship Id="%s" Type="%s" Target="%s"/>'
                       % (rid, kind, target))
    if added_notes_master:
        rel_xml.append('<Relationship Id="rIdNotesMaster" '
                       'Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                       'relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>')
    for index in range(1, len(slides) + 1):
        rel_xml.append('<Relationship Id="rIdS%d" Type="http://schemas.openxmlformats.org/'
                       'officeDocument/2006/relationships/slide" '
                       'Target="slides/slide%d.xml"/>' % (index, index))
    parts["ppt/_rels/presentation.xml.rels"] = REL_HEAD + "".join(rel_xml) + "</Relationships>"

    # content types
    parts["[Content_Types].xml"] = _content_types(pkg, parts, len(slides),
                                                 notes_master_part, added_notes_master)
    for index in range(1, len(slides) + 1):
        parts["ppt/slides/slide%d.xml" % index] = slide_parts[index]
        parts["ppt/slides/_rels/slide%d.xml.rels" % index] = rels_parts[index]
        parts["ppt/notesSlides/notesSlide%d.xml" % index] = notes_parts[index]
        parts["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % index] = notes_rels[index]

    os.makedirs(out_dir, exist_ok=True)
    path = os.path.join(out_dir, "deck.pptx")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in ["[Content_Types].xml"] + [n for n in parts if n != "[Content_Types].xml"]:
            data = parts[name]
            if not isinstance(data, (bytes, bytearray)):
                data = data.encode("utf-8")
            zf.writestr(name, data)

    copied = sorted(n for n in parts if n.startswith(("ppt/slideMasters/",
                                                      "ppt/slideLayouts/", "ppt/theme/")))
    return {
        "path": path,
        "template": pkg.facts(),
        "template_sha256": pkg.sha256,
        "layout_used": sorted({a["layout_part"] for a in audit}),
        "audit": audit,
        "deviations": deviations,
        "copied_parts": copied,
        "copied_digest": _digest(parts, copied),
        "slides": len(slides),
    }


def _text(data):
    if isinstance(data, (bytes, bytearray)):
        return data.decode("utf-8-sig" if data[:3] == b"\xef\xbb\xbf" else "utf-8")
    return data


def _box_list(box):
    return [round(box["x"], 3), round(box["y"], 3), round(box["w"], 3), round(box["h"], 3)]


def _digest(parts, names):
    h = hashlib.sha256()
    for name in sorted(names):
        data = parts[name]
        if not isinstance(data, (bytes, bytearray)):
            data = data.encode("utf-8")
        h.update(name.encode("utf-8"))
        h.update(data)
    return h.hexdigest()


def _content_types(pkg, parts, count, notes_master_part, added_notes_master):
    root = ET.fromstring(pkg.parts["[Content_Types].xml"])
    ct_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    ET.register_namespace("", ct_ns)
    for node in list(root):
        part_name = node.get("PartName") or ""
        if node.tag.endswith("Override") and re.match(
                r"/ppt/(slides/slide\d+|notesSlides/notesSlide\d+)\.xml$", part_name):
            root.remove(node)
    have_default = {(n.get("Extension") or "").lower() for n in root
                    if n.tag.endswith("Default")}
    for ext, ctype in IMAGE_CT.items():
        if ext in have_default:
            continue
        node = ET.SubElement(root, "{%s}Default" % ct_ns)
        node.set("Extension", ext)
        node.set("ContentType", ctype)
    slides_ct = ("application/vnd.openxmlformats-officedocument.presentationml."
                 "slide+xml")
    notes_ct = ("application/vnd.openxmlformats-officedocument.presentationml."
                "notesSlide+xml")
    for index in range(1, count + 1):
        for name, ctype in (("/ppt/slides/slide%d.xml" % index, slides_ct),
                            ("/ppt/notesSlides/notesSlide%d.xml" % index, notes_ct)):
            node = ET.SubElement(root, "{%s}Override" % ct_ns)
            node.set("PartName", name)
            node.set("ContentType", ctype)
    if added_notes_master:
        node = ET.SubElement(root, "{%s}Override" % ct_ns)
        node.set("PartName", "/" + notes_master_part)
        node.set("ContentType", "application/vnd.openxmlformats-officedocument."
                                "presentationml.notesMaster+xml")
    return HEAD + ET.tostring(root, encoding="unicode")
