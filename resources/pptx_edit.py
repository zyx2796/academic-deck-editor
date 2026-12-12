#!/usr/bin/env python3
"""Edit a .pptx in place at the part level.

The rule that shapes every function here: an editor must not rebuild the deck.
Fonts, colours, footers, the master and the untouched slides have to survive a
one-paragraph edit -- the failure this task names explicitly ("改一页时顺手改坏
母版和后面所有页").  So every operation rewrites the smallest XML subtree it can
and copies every other part byte for byte.

All of it is zipfile + ElementTree; nothing here needs python-pptx or Office.
"""
import copy
import os
import re
import shutil
import zipfile

import xml.etree.ElementTree as ET

import pptx_read as pr

NS = pr.NS
P, A, R = pr.P, pr.A, pr.R
REL_NS = NS["rel"]

SLIDE_CT = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
NOTES_CT = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"


# --------------------------------------------------------------------------- text


def _clone_para(para, text):
    """A copy of `para` carrying `text` in a single run."""
    node = copy.deepcopy(para)
    runs = [child for child in list(node) if child.tag in (A + "r", A + "fld", A + "br")]
    keep = None
    for run in runs:
        if run.tag == A + "r" and keep is None:
            keep = run
        else:
            node.remove(run)
    if keep is None:
        keep = ET.SubElement(node, A + "r")
        rpr = ET.SubElement(keep, A + "rPr")
        rpr.set("lang", "en-US")
    t = keep.find("a:t", NS)
    if t is None:
        t = ET.SubElement(keep, A + "t")
    t.text = text
    return node


def set_paragraphs(body, lines):
    """Rewrite a text body to `lines`, reusing the first paragraph as the style."""
    if body is None:
        return False
    paras = body.findall("a:p", NS)
    if not paras:
        para = ET.SubElement(body, A + "p")
        paras = [para]
    style = paras[0]
    for para in paras:
        body.remove(para)
    for line in lines:
        body.append(_clone_para(style, "" if line is None else str(line)))
    return True


def set_shape_text(root, shape_id, lines):
    """Replace the text of shape `shape_id` (as read by pptx_read)."""
    for sp in root.iter(P + "sp"):
        cnv = sp.find("p:nvSpPr/p:cNvPr", NS)
        if cnv is None or str(cnv.get("id")) != str(shape_id):
            continue
        body = sp.find("p:txBody", NS)
        return set_paragraphs(body, lines)
    return False


def shape_lines(root, shape_id):
    for sp in root.iter(P + "sp"):
        cnv = sp.find("p:nvSpPr/p:cNvPr", NS)
        if cnv is None or str(cnv.get("id")) != str(shape_id):
            continue
        body = sp.find("p:txBody", NS)
        if body is None:
            return []
        return [p["text"] for p in pr._paragraphs(body)]
    return []


# --------------------------------------------------------------------------- slides


def _next_part_name(parts, prefix):
    best = 0
    for name in parts:
        m = re.match(re.escape(prefix) + r"(\d+)\.xml$", name)
        if m:
            best = max(best, int(m.group(1)))
    return "%s%d.xml" % (prefix, best + 1)


def _next_id(xml_text, tag):
    best = 0
    for value in re.findall(r'<%s[^>]*\bid="(\d+)"' % re.escape(tag), xml_text):
        best = max(best, int(value))
    return best + 1


class Editor(object):
    """A deck open for edits.  `save()` writes a new package, original untouched."""

    def __init__(self, path):
        self.path = path
        self.pkg = pr.Package(path)
        self.parts = dict(self.pkg.parts)
        self.roots = {}
        self.dirty = set()
        self.touched = []          # what changed, for CHANGE_LOG / diff
        self.removed = []          # slide parts dropped
        self.added = []            # slide parts created
        self.notes_added = []      # notes parts created
        self.order = list(self.pkg.order)

    # -- helpers ------------------------------------------------------------
    def deck(self):
        """The deck as it stands right now, edits included."""
        for part in list(self.roots):
            self._flush(part)
        return pr.read_deck_parts(self.parts, self.order)

    def root(self, part):
        if part not in self.roots:
            self.roots[part] = ET.fromstring(self.parts[part])
        return self.roots[part]

    def _flush(self, part):
        self.parts[part] = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                            + ET.tostring(self.roots[part], encoding="utf-8"))
        self.dirty.add(part)

    def slide_parts(self):
        return list(self.order)

    # -- text ---------------------------------------------------------------
    def set_slide_title(self, index, text):

        deck = self.deck()
        slide = deck["slides"][index]
        part = slide["part"]
        root = self.root(part)
        shape_id = slide.get("title_shape_id")
        if not shape_id:
            return False
        ok = set_shape_text(root, shape_id, [text])
        self._flush(part)
        self.touched.append({"slide": index + 1, "field": "title", "to": text})
        return ok

    def set_bullets(self, index, lines, shape_id=None):
        deck = self.deck()
        slide = deck["slides"][index]
        part = slide["part"]
        root = self.root(part)
        if shape_id is None:
            candidates = [s for s in slide["shapes"]
                          if s["kind"] == "sp" and s.get("text", "").strip()
                          and s.get("id") != slide.get("title_shape_id")
                          and s.get("ph_type") not in ("ftr", "sldNum", "dt")]
            if not candidates:
                return False
            shape_id = candidates[0].get("id")
        ok = set_shape_text(root, shape_id, lines)
        self._flush(part)
        self.touched.append({"slide": index + 1, "field": "body", "to": lines})
        return ok

    def set_notes(self, index, text):
        deck = self.deck()
        slide = deck["slides"][index]
        part = slide.get("notes_part")
        if not part:
            return False
        root = self.root(part)
        for sp in root.iter(P + "sp"):
            body = sp.find("p:txBody", NS)
            if body is None:
                continue
            ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
            if ph is None or ph.get("type") not in ("body", None):
                continue
            paras = body.findall("a:p", NS)
            if paras:
                set_paragraphs(body, text.split("\n"))
                self._flush(part)
                self.touched.append({"slide": index + 1, "field": "notes", "to": text})
                return True
        return False

    # -- structure ----------------------------------------------------------
    def delete_slide(self, index):
        deck = self.deck()
        part = deck["slides"][index]["part"]
        if len(self.order) <= 1:
            return False
        self.order.remove(part)
        self.removed.append(part)
        self.touched.append({"slide": index + 1, "field": "removed", "to": part})
        return True

    def duplicate_slide(self, index, after=True):
        """Copy a slide, its notes and (by reference) its media."""
        deck = self.deck()
        src = deck["slides"][index]["part"]
        new_part = _next_part_name(self.parts, "ppt/slides/slide")
        self.parts[new_part] = self.parts[src]
        self.roots.pop(new_part, None)
        self.added.append(new_part)
        pos = self.order.index(src)
        self.order.insert(pos + 1 if after else pos, new_part)

        # the cloned part needs its own rels file
        folder, base = os.path.split(src)
        src_rels = "%s/_rels/%s.rels" % (folder, base)
        new_folder, new_base = os.path.split(new_part)
        new_rels = "%s/_rels/%s.rels" % (new_folder, new_base)
        if src_rels in self.parts:
            rels_root = ET.fromstring(self.parts[src_rels])
            seen = {rel.get("Id"): rel.get("Target") for rel in rels_root}
            for old, target in seen.items():
                if "notesSlide" in (target or ""):
                    rels_root.remove([r for r in rels_root if r.get("Id") == old][0])
            self.parts[new_rels] = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                                    + ET.tostring(rels_root, encoding="utf-8"))
        self._copy_notes(src, new_part, new_rels)
        self.touched.append({"slide": index + 1, "field": "duplicated", "to": new_part})
        return new_part

    def _copy_notes(self, src_part, new_part, new_rels):
        """A duplicated slide without its notes is a page with its script cut off."""
        rels = self.pkg.rels_for(src_part)
        target = ""
        for tgt in rels.values():
            if "notesSlide" in (tgt or ""):
                target = pr._norm(os.path.split(src_part)[0] + "/" + tgt)
                break
        if not target or target not in self.parts:
            return False
        new_notes = _next_part_name(self.parts, "ppt/notesSlides/notesSlide")
        self.parts[new_notes] = self.parts[target]
        notes_rels = "%s/_rels/%s.rels" % (os.path.split(new_notes)[0],
                                           os.path.basename(new_notes))
        self.parts[notes_rels] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            + ET.tostring(ET.fromstring(
                (b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                 b'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
                 b'relationships/slide" Target="../slides/%s"/></Relationships>'
                 % os.path.basename(new_part).encode()), ), encoding="utf-8"))
        rels_root = ET.fromstring(self.parts[new_rels])
        rel_id = "rId%d" % (_next_id(ET.tostring(rels_root, encoding="unicode"),
                                     "Relationship") + 1)
        ET.SubElement(rels_root, "{%s}Relationship" % REL_NS,
                      {"Id": rel_id,
                       "Type": "http://schemas.openxmlformats.org/officeDocument/2006/"
                               "relationships/notesSlide",
                       "Target": "../notesSlides/%s" % os.path.basename(new_notes)})
        self.parts[new_rels] = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                                + ET.tostring(rels_root, encoding="utf-8"))
        self.notes_added.append(new_notes)
        return True

    def move_slide(self, index, new_index):
        part = self.order.pop(index)
        self.order.insert(max(0, min(new_index, len(self.order))), part)
        self.touched.append({"slide": index + 1, "field": "moved", "to": new_index + 1})
        return True

    def replace_image(self, index, media_part, data):
        """Swap the bytes of an existing image part, keeping its rel id and frame."""
        if media_part not in self.parts:
            return False
        self.parts[media_part] = data
        self.dirty.add(media_part)
        self.touched.append({"slide": index + 1, "field": "figure", "to": media_part})
        return True

    def fit_picture(self, slide_index, shape_id, width_px, height_px):
        """Fit a replaced image inside the frame it already had, without zooming.

        Swapping the bytes alone would stretch the new picture into the old one's
        box -- a 4:3 photo dropped into a 16:9 frame comes out as a different
        object.  Keep the box's centre, shrink to the limiting dimension.
        """
        if not width_px or not height_px:
            return False
        deck = self.deck()
        slide = deck["slides"][slide_index]
        root = self.root(slide["part"])
        for pic in root.iter(P + "pic"):
            cnv = pic.find("p:nvPicPr/p:cNvPr", NS)
            if cnv is None or str(cnv.get("id")) != str(shape_id):
                continue
            xfrm = pic.find("p:spPr/a:xfrm", NS)
            if xfrm is None:
                return False
            off, ext = xfrm.find("a:off", NS), xfrm.find("a:ext", NS)
            if off is None or ext is None:
                return False
            cx_old = float(ext.get("cx") or 0)
            cy_old = float(ext.get("cy") or 0)
            if not cx_old or not cy_old:
                return False
            scale = min(cx_old / float(width_px), cy_old / float(height_px))
            new_cx = int(round(width_px * scale))
            new_cy = int(round(height_px * scale))
            x = int(off.get("x") or 0) + (cx_old - new_cx) // 2
            y = int(off.get("y") or 0) + (cy_old - new_cy) // 2
            off.set("x", str(x))
            off.set("y", str(y))
            ext.set("cx", str(new_cx))
            ext.set("cy", str(new_cy))
            self._flush(slide["part"])
            self.touched.append({"slide": slide_index + 1, "field": "figure_fit",
                                 "to": "%dx%d px → %.2f×%.2f in"
                                       % (width_px, height_px, new_cx / 914400.0,
                                          new_cy / 914400.0)})
            return True
        return False

    # -- save ---------------------------------------------------------------
    def renumber(self):
        """Slide numbers and "N / total" footers have to follow the new order."""
        total = len(self.order)
        for index, part in enumerate(self.order):
            root = self.root(part)
            changed = False
            for sp in root.iter(P + "sp"):
                ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
                if ph is None or ph.get("type") != "sldNum":
                    continue
                body = sp.find("p:txBody", NS)
                if body is None:
                    continue
                old = [p["text"] for p in pr._paragraphs(body)]
                new = ["%d / %d" % (index + 1, total)]
                if old != new:
                    set_paragraphs(body, new)
                    changed = True
            if changed:
                self._flush(part)

    def save(self, out_path):
        self.renumber()
        for part in list(self.roots):
            self._flush(part)
        self._rebuild_presentation()
        self._rebuild_content_types()
        folder = os.path.dirname(os.path.abspath(out_path))
        if folder:
            os.makedirs(folder, exist_ok=True)
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
            for name, data in self.parts.items():
                if name.startswith("ppt/slides/") and name.endswith(".xml") and name not in self.order:
                    continue          # deleted slide keeps its bytes out of the package
                zf.writestr(name, data)
        return out_path

    def _rebuild_presentation(self):
        name = "ppt/presentation.xml"
        root = ET.fromstring(self.parts[name])
        rels_root = ET.fromstring(self.parts["ppt/_rels/presentation.xml.rels"])
        sld_list = root.find("p:sldIdLst", NS)
        if sld_list is None:
            sld_list = ET.SubElement(root, "p:sldIdLst")

        rid_by_part = {}
        for rel in rels_root:
            target = pr._norm("ppt/" + (rel.get("Target") or ""))
            rid_by_part[target] = rel.get("Id")

        existing = {}
        for sld in list(sld_list):
            rid = sld.get(R + "id")
            for rel in rels_root:
                if rel.get("Id") == rid:
                    existing[pr._norm("ppt/" + (rel.get("Target") or ""))] = sld.get("id")
            sld_list.remove(sld)

        next_rid = _next_id(rels_root.xml if hasattr(rels_root, "xml") else
                            ET.tostring(rels_root, encoding="unicode"), "Relationship")
        next_sld_id = _next_id(ET.tostring(sld_list, encoding="unicode") or "<x/>", "sldId")
        if existing:
            next_sld_id = max(int(v) for v in existing.values()) + 1

        for part in self.order:
            rid = rid_by_part.get(part)
            if not rid:
                rid = "rId%d" % next_rid
                next_rid += 1
                ET.SubElement(rels_root, "{%s}Relationship" % REL_NS,
                              {"Id": rid,
                               "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
                               "Target": part.replace("ppt/", "", 1)})
                rid_by_part[part] = rid
            sld_id = existing.get(part)
            if sld_id is None:
                sld_id = str(next_sld_id)
                next_sld_id += 1
            sld = ET.SubElement(sld_list, P + "sldId")
            sld.set("id", str(sld_id))
            sld.set(R + "id", rid)

        for rel in list(rels_root):
            target = pr._norm("ppt/" + (rel.get("Target") or ""))
            if target in self.removed and rel.get("Type", "").endswith("/slide"):
                rels_root.remove(rel)

        self.parts[name] = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                            + ET.tostring(root, encoding="utf-8"))
        self.parts["ppt/_rels/presentation.xml.rels"] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            + ET.tostring(rels_root, encoding="utf-8"))

    def _rebuild_content_types(self):
        name = "[Content_Types].xml"
        root = ET.fromstring(self.parts[name])
        ns = "{http://schemas.openxmlformats.org/package/2006/content-types}"
        have = {o.get("PartName") for o in root.findall(ns + "Override")}
        wanted = [(p, SLIDE_CT) for p in self.added]
        wanted += [(p, NOTES_CT) for p in getattr(self, "notes_added", [])
                   if p not in self.parts or True]
        for part, ctype in wanted:
            pn = "/" + part
            if pn in have:
                continue
            ET.SubElement(root, ns + "Override", {"PartName": pn, "ContentType": ctype})
        for part in self.removed:
            for o in root.findall(ns + "Override"):
                if o.get("PartName") == "/" + part:
                    root.remove(o)
        self.parts[name] = (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                            + ET.tostring(root, encoding="utf-8"))
