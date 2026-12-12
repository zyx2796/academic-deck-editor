#!/usr/bin/env python3
"""Read a .pptx package the way an editor needs to read it.

Not "extract text": an editor has to know *which shape on which slide* holds the
text, what its placeholder is, where it sits, and what the speaker notes say --
because every edit goes back into that exact paragraph.  Pure standard library:
zipfile for the package, ElementTree for the parts, no python-pptx.

The vocabulary here is deliberately the same as `pptlib.tmpl.CANON`, so a slide
read from someone else's deck and a slide built by this skill can be compared.
"""
import os
import re
import zipfile

import xml.etree.ElementTree as ET

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
for _prefix, _uri in NS.items():
    ET.register_namespace(_prefix, _uri)

P = "{%s}" % NS["p"]
A = "{%s}" % NS["a"]
R = "{%s}" % NS["r"]
EMU = 914400.0


def _attr(el, name):
    return el.get(name) if el is not None else None


def _emu(v):
    try:
        return float(v) / EMU
    except (TypeError, ValueError):
        return None


# --------------------------------------------------------------------------- package


class Package(object):
    """A .pptx opened in memory: parts by name, order by presentation.xml."""

    def __init__(self, path=None, parts=None):
        self.path = path or ""
        self.parts = {}
        self.order = []
        if parts is not None:
            # an editor's in-memory package: same view, no round trip to disk
            self.parts = dict(parts)
        else:
            with zipfile.ZipFile(path) as zf:
                for name in zf.namelist():
                    self.parts[name] = zf.read(name)
        self._read_presentation()

    def _read_presentation(self):
        root = ET.fromstring(self.parts["ppt/presentation.xml"])
        rels = self._rels("ppt/_rels/presentation.xml.rels")
        size = root.find("p:sldSz", NS)
        self.slide_size = (_emu(_attr(size, "cx")), _emu(_attr(size, "cy")))
        for sld in root.findall("p:sldIdLst/p:sldId", NS):
            rid = sld.get(R + "id")
            target = rels.get(rid, "")
            name = _norm("ppt/" + target) if target else ""
            if name in self.parts:
                self.order.append(name)

    def _rels(self, rels_name):
        out = {}
        if rels_name not in self.parts:
            return out
        root = ET.fromstring(self.parts[rels_name])
        for rel in root:
            if rel.get("TargetMode") == "External":
                continue
            out[rel.get("Id")] = rel.get("Target")
        return out

    def slides(self):
        return list(self.order)

    def slide_root(self, part):
        return ET.fromstring(self.parts[part])

    def rels_for(self, part):
        folder, base = os.path.split(part)
        return self._rels("%s/_rels/%s.rels" % (folder, base))

    def notes_text(self, part):
        folder, base = os.path.split(part)
        rels = self.rels_for(part)
        target = ""
        for rid, tgt in rels.items():
            if "notesSlide" in (tgt or ""):
                target = _norm(folder + "/" + tgt)
                break
        if not target or target not in self.parts:
            return "", ""
        root = ET.fromstring(self.parts[target])
        lines = []
        for sp in root.findall("p:cSld/p:spTree/p:sp", NS):
            body = sp.find("p:txBody", NS)
            if body is None:
                continue
            text = _body_text(body)
            if text.strip():
                lines.append(text)
        return target, "\n".join(lines)


def _norm(path):
    bits = []
    for piece in path.replace("\\", "/").split("/"):
        if piece in ("", "."):
            continue
        if piece == "..":
            if bits:
                bits.pop()
            continue
        bits.append(piece)
    return "/".join(bits)


# --------------------------------------------------------------------------- shapes


def _body_text(txBody):
    paras = []
    for para in txBody.findall("a:p", NS):
        runs = []
        for node in para:
            if node.tag == A + "r":
                t = node.find("a:t", NS)
                runs.append(t.text or "" if t is not None else "")
            elif node.tag == A + "br":
                runs.append("\n")
            elif node.tag == A + "fld":
                t = node.find("a:t", NS)
                runs.append(t.text or "" if t is not None else "")
        paras.append("".join(runs))
    return "\n".join(paras)


def read_shapes(slide_root):
    """Every shape that carries text or a picture, in document order."""
    tree = slide_root.find("p:cSld/p:spTree", NS)
    if tree is None:
        return []
    out = []
    for child in tree:
        if child.tag == P + "sp":
            out.append(_read_sp(child))
        elif child.tag == P + "pic":
            out.append(_read_pic(child))
        elif child.tag == P + "graphicFrame":
            out.append(_read_frame(child))
        elif child.tag == P + "grpSp":
            for inner in read_shapes_of(child):
                out.append(inner)
    return [s for s in out if s]


def read_shapes_of(group):
    out = []
    for child in group:
        if child.tag == P + "sp":
            out.append(_read_sp(child))
        elif child.tag == P + "pic":
            out.append(_read_pic(child))
        elif child.tag == P + "graphicFrame":
            out.append(_read_frame(child))
        elif child.tag == P + "grpSp":
            out.extend(read_shapes_of(child))
    return [s for s in out if s]


def _read_sp(sp):
    nv = sp.find("p:nvSpPr/p:nvPr", NS)
    ph = nv.find("p:ph", NS) if nv is not None else None
    xfrm = sp.find("p:spPr/a:xfrm", NS)
    body = sp.find("p:txBody", NS)
    text = _body_text(body) if body is not None else ""
    if not text.strip() and ph is None:
        return None
    off, ext = (xfrm.find("a:off", NS), xfrm.find("a:ext", NS)) if xfrm is not None else (None, None)
    return {
        "kind": "sp", "name": _attr(sp.find("p:nvSpPr/p:cNvPr", NS), "name"),
        "id": _attr(sp.find("p:nvSpPr/p:cNvPr", NS), "id"),
        "ph_type": _attr(ph, "type"), "ph_idx": _attr(ph, "idx"),
        "x": _emu(_attr(off, "x")), "y": _emu(_attr(off, "y")),
        "w": _emu(_attr(ext, "cx")), "h": _emu(_attr(ext, "cy")),
        "paragraphs": _paragraphs(body), "text": text,
        "has_body": body is not None,
    }


def _paragraphs(body):
    out = []
    if body is None:
        return out
    for para in body.findall("a:p", NS):
        runs = []
        for node in para:
            if node.tag == A + "r":
                t = node.find("a:t", NS)
                runs.append({"text": (t.text or "") if t is not None else "",
                             "sz": _attr(node.find("a:rPr", NS), "sz"),
                             "b": _attr(node.find("a:rPr", NS), "b"),
                             "i": _attr(node.find("a:rPr", NS), "i")})
        out.append({"runs": runs, "text": "".join(r["text"] for r in runs)})
    return out


def _read_pic(pic):
    nv = pic.find("p:nvPicPr/p:cNvPr", NS)
    blip = pic.find("p:blipFill/a:blip", NS)
    xfrm = pic.find("p:spPr/a:xfrm", NS)
    off, ext = (xfrm.find("a:off", NS), xfrm.find("a:ext", NS)) if xfrm is not None else (None, None)
    return {
        "kind": "pic", "name": _attr(nv, "name"), "id": _attr(nv, "id"),
        "embed": _attr(blip, R + "embed"),
        "x": _emu(_attr(off, "x")), "y": _emu(_attr(off, "y")),
        "w": _emu(_attr(ext, "cx")), "h": _emu(_attr(ext, "cy")),
        "text": "", "paragraphs": [],
    }


def _read_frame(frame):
    nv = frame.find("p:nvGraphicFramePr/p:cNvPr", NS)
    xfrm = frame.find("p:xfrm", NS)
    off, ext = (xfrm.find("a:off", NS), xfrm.find("a:ext", NS)) if xfrm is not None else (None, None)
    tbl = frame.find("a:graphic/a:graphicData/a:tbl", NS)
    rows = []
    if tbl is not None:
        for tr in tbl.findall("a:tr", NS):
            cells = []
            for tc in tr.findall("a:tc", NS):
                body = tc.find("a:txBody", NS)
                cells.append(_body_text(body).strip() if body is not None else "")
            rows.append(cells)
    return {
        "kind": "table", "name": _attr(nv, "name"), "id": _attr(nv, "id"),
        "x": _emu(_attr(off, "x")), "y": _emu(_attr(off, "y")),
        "w": _emu(_attr(ext, "cx")), "h": _emu(_attr(ext, "cy")),
        "rows": rows, "text": "\n".join(" | ".join(r) for r in rows), "paragraphs": [],
    }


# --------------------------------------------------------------------------- slides


ROLE_HINT = (
    ("limitation", ("limitation", "caveat", "did not test", "not tested", "we did not",
                    "remains untested", "局限", "不足", "未检验")),
    ("conclusion", ("conclusion", "summary", "takeaway", "together", "结论", "小结")),
    ("question", ("question", "gap", "whether", "remains unclear", "whether", "问题",
                  "假设", "是否")),
    ("method", ("method", "approach", "design", "we used", "we performed", "protocol",
                "方法", "实验设计", "我们使用")),
    ("data", ("data", "table", "数据", "表")),
    ("result", ("result", "finding", "increased", "decreased", "showed", "结果", "发现",
                "升高", "降低")),
    ("section", ("section", "agenda", "outline", "目录", "议程")),
    ("title", ("title", "标题", "题目")),
)


def guess_role(title, index, total):
    low = (title or "").lower()
    for role, cues in ROLE_HINT:
        if any(cue in low for cue in cues):
            return role
    if index == 0:
        return "title"
    if index == total - 1:
        return "conclusion"
    return "content"


def read_deck(path):
    """A structural description of every slide, plus the template facts."""
    return read_package(Package(path))


def read_deck_parts(parts, order=None):
    """Same description from an in-memory package (used while editing)."""
    pkg = Package(parts=parts)
    if order:
        pkg.order = [p for p in order if p in pkg.parts]
    return read_package(pkg)


def read_package(pkg):
    total = len(pkg.slides())
    slides = []
    for index, part in enumerate(pkg.slides()):
        root = pkg.slide_root(part)
        shapes = read_shapes(root)
        texts = [s for s in shapes if s.get("text", "").strip()]
        title_shape = _pick_title(shapes)
        title = title_shape["text"].strip() if title_shape else (texts[0]["text"].strip() if texts else "")
        notes_part, notes = pkg.notes_text(part)
        slides.append({
            "index": index + 1, "part": part, "notes_part": notes_part,
            "title": _one_line(title), "role": guess_role(title, index, total),
            "layout": _layout_name(pkg, part), "shapes": shapes,
            "notes": notes, "title_shape_id": title_shape.get("id") if title_shape else None,
        })
    return {
        "path": pkg.path, "slide_size": pkg.slide_size, "count": total,
        "layouts": sorted({s["layout"] for s in slides}),
        "slides": slides, "package": pkg,
    }


def _one_line(text):
    return re.sub(r"\s+", " ", str(text or "")).strip()


def _pick_title(shapes):
    for s in shapes:
        if s.get("kind") == "sp" and s.get("ph_type") in ("title", "ctrTitle"):
            return s
    best = None
    for s in shapes:
        if s.get("kind") == "sp" and s.get("text", "").strip():
            if best is None:
                best = s
            elif (s.get("h") or 0) > (best.get("h") or 0):
                best = s
    return best


def _layout_name(pkg, part):
    folder, base = os.path.split(part)
    rels = pkg.rels_for(part)
    for rid, tgt in rels.items():
        if "slideLayout" in (tgt or ""):
            name = _norm(folder + "/" + tgt)
            if name not in pkg.parts:
                continue
            root = ET.fromstring(pkg.parts[name])
            return _attr(root.find("p:cSld", NS), "name") or os.path.basename(name)
    return ""


def template_facts(path):
    """Fonts, colours and the slide size a re-styled deck would have to honour."""
    pkg = Package(path)
    fonts, colours, sizes = [], [], []
    for name, data in pkg.parts.items():
        if not name.startswith("ppt/theme/") or not name.endswith(".xml"):
            continue
        root = ET.fromstring(data)
        for tag in ("a:majorFont", "a:minorFont"):
            node = root.find(".//%s" % tag, NS)
            if node is None:
                continue
            latin = node.find("a:latin", NS)
            if latin is not None and latin.get("typeface"):
                fonts.append(latin.get("typeface"))
        for node in root.findall(".//a:srgbClr", NS):
            val = node.get("val")
            if val and val not in colours:
                colours.append(val)
    root = pkg.slide_root(pkg.slides()[0]) if pkg.slides() else None
    if root is not None:
        for rpr in root.findall(".//a:rPr", NS):
            if rpr.get("sz"):
                sizes.append(int(rpr.get("sz")))
    return {"fonts": sorted(set(fonts)), "colours": colours[:12],
            "slide_size": pkg.slide_size,
            "body_sizes": sorted(set(sizes))[:8]}


def summary(deck):
    """One line per slide: the thing an editor shows before touching anything."""
    out = []
    for slide in deck["slides"]:
        bullets = [s for s in slide["shapes"]
                   if s.get("kind") == "sp" and s.get("text", "").strip()
                   and s.get("id") != slide.get("title_shape_id")]
        out.append({
            "slide": slide["index"], "role": slide["role"], "title": slide["title"],
            "layout": slide["layout"], "bullets": len(bullets),
            "pictures": len([s for s in slide["shapes"] if s["kind"] == "pic"]),
            "tables": len([s for s in slide["shapes"] if s["kind"] == "table"]),
            "notes_chars": len(slide["notes"]),
            "chars": sum(len(s.get("text") or "") for s in slide["shapes"]),
        })
    return out
