"""Read a real .pptx / .potx template the way an adaptation has to read it.

A template is not "a colour scheme".  To put content into it *for real* you need
the package: which slide master exists, which layouts hang off it, which
placeholder (type + idx) sits where, what geometry each placeholder inherits
from the master when the layout does not override it, and what the theme says
about fonts and colours.

Everything here is zipfile + ElementTree on the bytes that will later be copied
back byte-for-byte, so a validator can prove that the master, the layouts and the
theme of the delivered deck are the ones the template shipped -- not a lookalike
written by this skill.

Pure standard library: the container is not guaranteed to have python-pptx.
"""

import hashlib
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
P = "{%s}" % NS["p"]
A = "{%s}" % NS["a"]
R = "{%s}" % NS["r"]
EMU = 914400.0


def _emu(value):
    try:
        return float(value) / EMU
    except (TypeError, ValueError):
        return None


def _num(value, default=0.0):
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def _norm(path):
    """Resolve a relationship target against the part that declared it."""
    if not path:
        return ""
    if path.startswith("/"):
        return path.lstrip("/")
    return os.path.normpath(path).replace("\\", "/")


class Package(object):
    """The template as parts, plus the indexes an adapter needs."""

    def __init__(self, path):
        self.path = os.path.abspath(path)
        self.parts = {}
        self.order = []
        with zipfile.ZipFile(self.path) as zf:
            for name in zf.namelist():
                self.parts[name] = zf.read(name)
        self.sha256 = hashlib.sha256(open(self.path, "rb").read()).hexdigest()
        self.presentation = ET.fromstring(self.parts["ppt/presentation.xml"])
        self.size = self._slide_size()
        self.pres_rels = self._rels("ppt/_rels/presentation.xml.rels")
        self.masters = self._masters()
        self.layouts = self._layouts()
        self.theme = self._theme()
        self.existing = self._existing_slides()

    # ---------------------------------------------------------- indexes
    def _slide_size(self):
        node = self.presentation.find("p:sldSz", NS)
        if node is None:
            return (13.333, 7.5)
        return (_emu(node.get("cx")) or 13.333, _emu(node.get("cy")) or 7.5)

    def _rels(self, name):
        out = {}
        data = self.parts.get(name)
        if not data:
            return out
        root = ET.fromstring(data)
        for rel in root:
            if rel.tag != "{%s}Relationship" % NS["rel"]:
                continue
            out[rel.get("Id")] = (rel.get("Type") or "", rel.get("Target") or "")
        return out

    def part_rels(self, part):
        folder, base = os.path.split(part)
        return self._rels("%s/_rels/%s.rels" % (folder, base))

    def _masters(self):
        out = []
        for rid, (kind, target) in self.pres_rels.items():
            if not kind.endswith("/slideMaster"):
                continue
            part = _norm("ppt/" + target)
            if part in self.parts:
                root = ET.fromstring(self.parts[part])
                out.append({"part": part, "id": rid, "root": root,
                            "name": (root.find("p:cSld", NS).get("name")
                                     if root.find("p:cSld", NS) is not None else "")})
        return out

    def _layouts(self):
        out = []
        for master in self.masters:
            rels = self.part_rels(master["part"])
            for rid, (kind, target) in rels.items():
                if not kind.endswith("/slideLayout"):
                    continue
                part = _norm(os.path.join(os.path.dirname(master["part"]), target))
                if part not in self.parts:
                    continue
                root = ET.fromstring(self.parts[part])
                c_sld = root.find("p:cSld", NS)
                out.append({
                    "part": part,
                    "rel_id": rid,
                    "master": master["part"],
                    "name": (c_sld.get("name") if c_sld is not None else "") or
                            os.path.basename(part),
                    "type": root.get("type") or "",
                    "root": root,
                    "placeholders": self._placeholders(root, master),
                })
        return out

    def _placeholders(self, layout_root, master):
        """The placeholders a slide can fill, with geometry resolved.

        A layout usually omits `<a:xfrm>` for its title and body and inherits the
        master's box.  Reading only the layout would then report "no geometry"
        for exactly the two placeholders that matter most.
        """
        master_ph = self._master_placeholders(master["root"])
        out = []
        tree = layout_root.find("p:cSld/p:spTree", NS)
        if tree is None:
            return out
        for sp in tree.findall("p:sp", NS):
            ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
            if ph is None:
                continue
            kind = ph.get("type") or "obj"
            idx = ph.get("idx")
            box = self._box(sp)
            if box is None:
                box = master_ph.get((kind, idx)) or master_ph.get((kind, None))
            name_node = sp.find("p:nvSpPr/p:cNvPr", NS)
            out.append({
                "type": kind,
                "idx": idx,
                "name": name_node.get("name") if name_node is not None else "",
                "box": box,
                "size_pt": _placeholder_size(sp),
            })
        return out

    def _master_placeholders(self, master_root):
        out = {}
        tree = master_root.find("p:cSld/p:spTree", NS)
        if tree is None:
            return out
        for sp in tree.findall("p:sp", NS):
            ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
            if ph is None:
                continue
            kind = ph.get("type") or "obj"
            idx = ph.get("idx")
            box = self._box(sp)
            if box:
                out[(kind, idx)] = box
                out.setdefault((kind, None), box)
        return out

    def _box(self, sp):
        xfrm = sp.find("p:spPr/a:xfrm", NS)
        if xfrm is None:
            return None
        off = xfrm.find("a:off", NS)
        ext = xfrm.find("a:ext", NS)
        if off is None or ext is None:
            return None
        x, y = _emu(off.get("x")), _emu(off.get("y"))
        w, h = _emu(ext.get("cx")), _emu(ext.get("cy"))
        if None in (x, y, w, h) or w <= 0 or h <= 0:
            return None
        return {"x": x, "y": y, "w": w, "h": h}

    def _theme(self):
        out = {"major": "", "minor": "", "major_ea": "", "minor_ea": "",
               "colours": {}, "part": "", "name": ""}
        for master in self.masters:
            for rid, (kind, target) in self.part_rels(master["part"]).items():
                if not kind.endswith("/theme"):
                    continue
                part = _norm(os.path.join("ppt/slideMasters", target))
                if part not in self.parts:
                    continue
                root = ET.fromstring(self.parts[part])
                out["part"] = part
                out["name"] = root.get("name") or ""
                scheme = root.find("a:themeElements/a:fontScheme", NS)
                if scheme is not None:
                    for tag, key in (("a:majorFont", "major"), ("a:minorFont", "minor")):
                        font = scheme.find(tag, NS)
                        if font is None:
                            continue
                        latin = font.find("a:latin", NS)
                        if latin is not None and latin.get("typeface"):
                            out[key] = latin.get("typeface")
                        for ea in font.findall("a:ea", NS):
                            face = ea.get("typeface") or ""
                            if face:
                                out[key + "_ea"] = face
                                break
                        for script in font.findall("a:font", NS):
                            if (script.get("script") or "").lower() in ("hans", "hant"):
                                out[key + "_ea"] = script.get("typeface") or out[key + "_ea"]
                                break
                colours = root.find("a:themeElements/a:clrScheme", NS)
                if colours is not None:
                    for slot in colours:
                        slot_name = slot.tag.split("}")[-1]
                        srgb = slot.find("a:srgbClr", NS)
                        sys_clr = slot.find("a:sysClr", NS)
                        value = (srgb.get("val") if srgb is not None else
                                 (sys_clr.get("lastClr") if sys_clr is not None else ""))
                        if value:
                            out["colours"][slot_name] = value.upper()
                break
            if out["part"]:
                break
        return out

    def _existing_slides(self):
        out = []
        root = self.presentation
        for sld in root.findall("p:sldIdLst/p:sldId", NS):
            rid = sld.get(R + "id")
            target = self.pres_rels.get(rid, ("", ""))[1]
            part = _norm("ppt/" + target)
            if part not in self.parts:
                continue
            out.append({"part": part, "rid": rid})
        return out

    # ---------------------------------------------------------- helpers
    def layout_for(self, part):
        for layout in self.layouts:
            if layout["part"] == part:
                return layout
        return None

    def layout_of_slide(self, part):
        for rid, (kind, target) in self.part_rels(part).items():
            if kind.endswith("/slideLayout"):
                return _norm(os.path.join(os.path.dirname(part), target))
        return ""

    def layout_names(self):
        return [l["name"] for l in self.layouts]

    def shape_count(self, part):
        root = ET.fromstring(self.parts[part])
        tree = root.find("p:cSld/p:spTree", NS)
        if tree is None:
            return 0
        return len([c for c in list(tree) if c.tag in (P + "sp", P + "pic", P + "graphicFrame",
                                                       P + "grpSp")])

    def facts(self):
        """What the delivered deck promises to honour, in one dict."""
        return {
            "path": self.path,
            "sha256": self.sha256,
            "slide_size_in": [round(self.size[0], 3), round(self.size[1], 3)],
            "masters": [{"part": m["part"], "name": m["name"],
                         "shapes": self.shape_count(m["part"])} for m in self.masters],
            "layouts": [{"part": l["part"], "name": l["name"], "type": l["type"],
                         "placeholders": [{"type": p["type"], "idx": p["idx"],
                                           "box_in": [round(p["box"]["x"], 2),
                                                      round(p["box"]["y"], 2),
                                                      round(p["box"]["w"], 2),
                                                      round(p["box"]["h"], 2)]
                                           if p["box"] else None,
                                           "size_pt": p["size_pt"]}
                                          for p in l["placeholders"]]}
                        for l in self.layouts],
            "theme": {"part": self.theme["part"], "name": self.theme["name"],
                      "major": self.theme["major"], "minor": self.theme["minor"],
                      "major_ea": self.theme["major_ea"],
                      "minor_ea": self.theme["minor_ea"],
                      "colours": self.theme["colours"]},
            "existing_slides": len(self.existing),
        }

    def digest(self, parts=None):
        """sha256 of the template parts that must survive adaptation unchanged."""
        names = parts or sorted(n for n in self.parts
                                if n.startswith(("ppt/slideMasters/", "ppt/slideLayouts/",
                                                 "ppt/theme/", "ppt/media/")))
        h = hashlib.sha256()
        for name in sorted(names):
            h.update(name.encode("utf-8"))
            h.update(self.parts[name])
        return h.hexdigest()


def _placeholder_size(sp):
    """Default run size for a placeholder, from its own list style."""
    for path in ("p:txBody/a:lstStyle/a:lvl1pPr/a:defRPr", "p:txBody/a:lstStyle/a:lvl1pPr"):
        node = sp.find(path, NS)
        if node is not None and node.get("sz"):
            try:
                return int(node.get("sz")) / 100.0
            except ValueError:
                pass
    rpr = sp.find(".//a:rPr", NS)
    if rpr is not None and rpr.get("sz"):
        try:
            return int(rpr.get("sz")) / 100.0
        except ValueError:
            pass
    return 0.0


def _text_of(shape):
    out = []
    for para in shape.findall(".//a:p", NS):
        text = "".join(t.text or "" for t in para.findall(".//a:t", NS))
        text = re.sub(r"\s+", " ", text).strip()
        if text:
            out.append(text)
    return out


def deck_outline(path):
    """Title, bullets and notes per slide of an existing deck.

    An adaptation case may hand over a starting deck instead of a paper.  Then
    the deck *is* the material, and this is how its content is read back --
    without pretending the paper was consulted.
    """
    pkg = Package(path)
    slides = []
    for index, entry in enumerate(pkg.existing, 1):
        root = ET.fromstring(pkg.parts[entry["part"]])
        layout_part = pkg.layout_of_slide(entry["part"])
        layout = pkg.layout_for(layout_part)
        title, bullets = "", []
        for sp in root.findall(".//p:sp", NS):
            lines = _text_of(sp)
            if not lines:
                continue
            ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
            kind = (ph.get("type") if ph is not None else "") or ""
            if kind in ("title", "ctrTitle") or (not title and not bullets):
                title = title or lines[0]
                bullets.extend(lines[1:])
            else:
                bullets.extend(lines)
        notes = ""
        for rid, (kind, target) in pkg.part_rels(entry["part"]).items():
            if not kind.endswith("/notesSlide"):
                continue
            part = _norm(os.path.join("ppt/slides", target))
            if part in pkg.parts:
                notes = " ".join(_text_of(ET.fromstring(pkg.parts[part])))
        slides.append({"index": index, "title": title, "bullets": bullets,
                       "notes": notes,
                       "layout": layout["name"] if layout else "",
                       "layout_part": layout_part,
                       "pictures": len(root.findall(".//p:pic", NS))})
    return {"path": pkg.path, "sha256": pkg.sha256, "size_in": pkg.size,
            "theme": pkg.theme, "slides": slides,
            "layouts": pkg.layout_names()}


def deck_media(path, out_dir):
    """Pictures of a starting deck, extracted so they can be carried over.

    An adaptation must not leave the figures behind: if the deck already has the
    paper's Figure 2 on slide 5, the new deck shows the same picture on the new
    slide 5 rather than an empty frame.
    """
    import os as _os
    pkg = Package(path)
    out = []
    _os.makedirs(out_dir, exist_ok=True)
    for index, entry in enumerate(pkg.existing, 1):
        for rid, (kind, target) in pkg.part_rels(entry["part"]).items():
            if not kind.endswith("/image"):
                continue
            part = _norm(_os.path.join("ppt/slides", target))
            if part not in pkg.parts:
                continue
            ext = _os.path.splitext(part)[1].lstrip(".").lower() or "png"
            name = "deck_s%02d_%s.%s" % (index, rid, ext)
            dest = _os.path.join(out_dir, name)
            with open(dest, "wb") as handle:
                handle.write(pkg.parts[part])
            out.append({"slide": index, "part": part, "abs": dest, "ext": ext})
    return out


def looks_like_template(path):
    """A template has layouts but no content slides of its own."""
    try:
        pkg = Package(path)
    except Exception:
        return False
    if not pkg.layouts:
        return False
    words = os.path.basename(path).lower()
    if any(w in words for w in ("template", "template", "模板", "master", "theme", "layout")):
        return True
    return len(pkg.existing) == 0


def main(argv):
    import json
    import sys
    for path in argv[1:]:
        print(json.dumps(deck_outline(path) if not looks_like_template(path)
                         else Package(path).facts(), ensure_ascii=False, indent=2)[:4000])
    return 0


if __name__ == "__main__":
    import sys
    sys.exit(main(sys.argv))
