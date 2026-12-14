"""Assemble the deck, the previews and the recorded evidence.

Build order matters: the deck is written first, then *re-read from disk* to
validate, then previewed, then the JSON is written from what the validator
actually found.  Writing result.json from in-memory hopes would let a deck that
never got written report itself as complete -- the same self-contradiction, in
this domain, as claiming Figure 3 exists.
"""

import json
import os
import re
import shutil
import subprocess
import tempfile

from pptlib import ooxml, raster, tmpl, textfit
import scan as scan_mod


SLIDE_MEDIA_SVG_NOTE = "SVG 图形未嵌入幻灯片（PowerPoint 需位图）；已在证据表保留其引用位置。"


def _slug(text, limit=32):
    text = re.sub(r"[^A-Za-z0-9\u4e00-\u9fff]+", "_", str(text or "")).strip("_")
    return (text[:limit] or "item")


def _fit_image(box, width_px, height_px):
    """Aspect-preserving box inside `box`, centred."""
    if not width_px or not height_px:
        return dict(box)
    scale = min(box["w"] / width_px, box["h"] / height_px)
    w, h = width_px * scale, height_px * scale
    return {"x": box["x"] + (box["w"] - w) / 2.0,
            "y": box["y"] + (box["h"] - h) / 2.0, "w": w, "h": h}


def build_deck(plan, scan, out_dir, work_dir, template=None, footer=""):
    """Write deck.pptx from the plan.

    Two writers, one contract.  With a template the deck is filled into that
    template's own master/layouts (see `pptlib/adapt.py`) so inheritance is real;
    without one the built-in master in `pptlib/ooxml.py` is used.  Both return the
    same tuple, so the validator never has to care which path ran.
    """
    changes = plan.get("changes") or []
    deck = ooxml.Deck(title=plan.get("document_title") or "", author="slide-plan-compiler")
    media_report = []
    used_images = {}
    images_by_path = {img["path"]: img for img in scan.get("images") or []}

    for order, slide in enumerate(plan["slides"], 1):
        figure = slide.get("figure_ref")
        if figure:
            path = (figure.get("images") or [None])[0]
            image = images_by_path.get(path)
            if image and not path.lower().endswith(".svg"):
                with open(image["abs"], "rb") as handle:
                    blob = handle.read()
                name = "%02d_%s.%s" % (order, _slug(figure.get("id")), image["ext"])
                if name not in used_images:
                    deck.add_media(name, blob)
                    used_images[name] = True
                box = _fit_image(tmpl.geometry(slide["layout"], True)["pic"],
                                 image["w"], image["h"])
                slide["figure"] = {"media": name, "box": box,
                                   "source": image["abs"],
                                   "pixels": [image["w"], image["h"]],
                                   "ext": image["ext"]}
                media_report.append({"slide": order, "figure": figure.get("id"),
                                     "file": path, "mode": "embedded",
                                     "pixels": [image["w"], image["h"]]})
            elif path and path.lower().endswith(".svg"):
                slide.pop("figure", None)
                media_report.append({"slide": order, "figure": figure.get("id"),
                                     "file": path, "mode": "not_embedded",
                                     "reason": SLIDE_MEDIA_SVG_NOTE})
            else:
                slide.pop("figure", None)
                media_report.append({"slide": order, "figure": figure.get("id"),
                                     "mode": "reference_only",
                                     "reason": "材料只给出图号与图注，未提供可提取的位图"})
            # the citation chip stays even when the bitmap could not be
            # extracted: the page still says which figure its claim rests on
            slide["badge"] = _badge(figure)
            if slide.get("figure"):
                slide["caption"] = _caption(figure)
        deck.add_slide(slide)

    path = os.path.join(out_dir, "deck.pptx")
    if template:
        from pptlib import adapt
        blobs = {name: blob for name, blob in deck.media}
        filled = adapt.build(template, plan, out_dir, blobs, footer=footer)
        return filled["path"], media_report, changes, filled
    deck.write(path)
    return path, media_report, changes, None


def _template_summary(filled):
    facts = filled.get("template") or {}
    return {"mode": "supplied",
            "template_path": facts.get("path"),
            "template_sha256": filled.get("template_sha256"),
            "slide_size_in": facts.get("slide_size_in"),
            "masters": [m["name"] for m in facts.get("masters") or []],
            "layouts": [l["name"] for l in facts.get("layouts") or []],
            "layouts_used": filled.get("layout_used"),
            "copied_parts": len(filled.get("copied_parts") or []),
            "copied_digest": filled.get("copied_digest"),
            "theme": facts.get("theme"),
            "deviations": filled.get("deviations") or [],
            "note": "母版/版式/主题按字节复制；每页 <p:sldLayout> 指向模板自己的版式 part"}


def _caption(figure):
    caption = re.sub(r"\s+", " ", figure.get("caption") or "").strip()
    head = figure.get("id") or ""
    text = ("%s：%s" % (head, caption)).strip("： ") if caption else head
    return text if len(text) <= 260 else text[:257] + "…"


def _badge(figure):
    bits = [figure.get("id") or ""]
    locator = figure.get("locator") or ""
    if locator:
        bits.append(locator)
    panels = figure.get("panels") or []
    if panels:
        bits.append("面板 " + ",".join(panels))
    return " · ".join(b for b in bits if b)


# ------------------------------------------------------------- previews ----
def find_renderer():
    for name in ("soffice", "libreoffice", "soffice.exe", "libreoffice.exe"):
        path = shutil.which(name)
        if path:
            return path
    for guess in ("/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice",
                  "/opt/libreoffice/program/soffice",
                  r"C:\Program Files\LibreOffice\program\soffice.exe",
                  r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if os.path.isfile(guess):
            return guess
    return ""


def _file_url(path):
    path = os.path.abspath(path).replace("\\", "/")
    for char, code in (("%", "%25"), (" ", "%20"), ("#", "%23"), ("?", "%3F")):
        path = path.replace(char, code)
    if not path.startswith("/"):
        path = "/" + path
    return "file://" + path


def _soffice_convert(renderer, pptx_path, out_dir, profile):
    """Convert with a private user profile.

    A container often has a read-only or missing HOME, and LibreOffice then dies
    with "User installation could not be completed" before it ever looks at the
    file.  Handing it a profile directory we own, plus a writable HOME, is the
    difference between a real render and a fallback.
    """
    env = dict(os.environ)
    home = os.path.join(profile, "home")
    os.makedirs(home, exist_ok=True)
    env["HOME"] = home
    env["TMPDIR"] = profile
    env["TMP"] = profile
    env["TEMP"] = profile
    args = [renderer, "--headless", "--norestore", "--nologo", "--nolockcheck",
            "--nodefault", "-env:UserInstallation=" + _file_url(profile),
            "--convert-to", "pdf", "--outdir", out_dir, pptx_path]
    return subprocess.run(args, capture_output=True, timeout=240, env=env)


def render_preview(pptx_path, out_dir, plan, filled=None):
    """Real render when possible; otherwise the deck's own geometry as a proof."""
    report = {"mode": "", "pdf": "", "png": "", "renderer": "", "notes": []}
    renderer = find_renderer()
    if renderer:
        try:
            os.makedirs(out_dir, exist_ok=True)
            profile = tempfile.mkdtemp(prefix="lo-profile-")
            try:
                _soffice_convert(renderer, pptx_path, out_dir, profile)
            finally:
                shutil.rmtree(profile, ignore_errors=True)
            target = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx_path))[0]
                                  + ".pdf")
            if os.path.isfile(target) and os.path.getsize(target) > 1000:
                report.update({"mode": "soffice", "renderer": renderer, "pdf": target,
                               "pdf_fonts": _pdf_fonts(target),
                               "pdf_pages": _pdf_pages(target)})
                png = _pdf_to_png(target, out_dir)
                if png:
                    report["png"] = png
        except Exception as error:
            report["notes"].append("LibreOffice 调用失败：%s" % error)
    if not report["pdf"]:
        report["mode"] = "geometry_proof"
        report["notes"].append("容器内没有可用的幻灯片渲染器，预览由同一套版面度量绘制；"
                               "看的是位置与溢出，不是字体渲染。")
        proof = _geometry_proof(pptx_path, out_dir, plan, filled)
        report.update(proof)
        if report.get("pdf"):
            report["pdf_pages"] = _pdf_pages(report["pdf"])
            report["pdf_fonts"] = _pdf_fonts(report["pdf"])
    return report


def _pdf_pages(path):
    """Page count, read from the PDF the exporter actually produced."""
    try:
        with open(path, "rb") as handle:
            body = handle.read()
    except OSError:
        return 0
    return body.count(b"/Type /Page") - body.count(b"/Type /Pages")


def _pdf_fonts(path):
    """Font names actually used in the exported PDF.

    A PDF that quietly substituted a font is the failure this records: the names
    here are compared with the theme's, so "exported fine" is a claim with
    evidence rather than a hope.
    """
    try:
        with open(path, "rb") as handle:
            body = handle.read()
    except OSError:
        return []
    out = []
    for match in re.finditer(rb"/BaseFont\s*/([#\w+.,-]+)", body):
        name = match.group(1).decode("latin-1")
        name = re.sub(r"^[A-Z]{6}\+", "", name)
        name = re.sub(r"[-,].*$", "", name)
        if name and name not in out:
            out.append(name)
    return out


def _pdf_to_png(pdf_path, out_dir):
    for tool, args in (("pdftoppm", ["-r", "150", "-png", "-f", "1", "-l", "1"]),):
        binary = shutil.which(tool)
        if not binary:
            continue
        try:
            base = os.path.join(out_dir, "preview")
            subprocess.run([binary] + args + [pdf_path, base], capture_output=True,
                           timeout=180)
            for candidate in sorted(os.listdir(out_dir)):
                if candidate.startswith("preview") and candidate.endswith(".png"):
                    return os.path.join(out_dir, candidate)
        except Exception:
            continue
    return ""


def _geometry_proof(pptx_path, out_dir, plan, filled=None):
    """Draw the boxes the slides actually reference, and the measured text.

    In template mode the boxes come from the template's own placeholder
    geometry (read back from the audit), not from this skill's defaults --
    otherwise the "proof" would be a picture of a template nobody used.
    """
    result = {"pdf": "", "png": ""}
    cw, ch = (tuple((filled or {}).get("template", {}).get("slide_size_in") or [])
              or tmpl.CANVAS_IN)
    boxes = {a["slide"]: {p["role"]: {"x": p["box_in"][0], "y": p["box_in"][1],
                                      "w": p["box_in"][2], "h": p["box_in"][3]}
                          for p in a.get("placeholders") or [] if p.get("box_in")}
             for a in (filled or {}).get("audit") or []}
    dpi = 110
    pages = []
    for index, slide in enumerate(plan["slides"], 1):
        page = raster.PdfPage(cw * 72, ch * 72)
        canvas = raster.Canvas(cw * dpi, ch * dpi, dpi=dpi)
        with_figure = bool(slide.get("figure") or slide.get("table"))
        geo = boxes.get(index) or tmpl.geometry(slide["layout"], with_figure=with_figure)
        _paint(page, canvas, geo, slide, dpi, index, len(plan["slides"]))
        pages.append(page)
        if index == 1:
            pass
        canvas.save_png(os.path.join(out_dir, "preview_slide%02d.png" % index))
        if index == 1:
            result["png"] = os.path.join(out_dir, "preview_slide01.png")
    result["pdf"] = raster.write_pdf(os.path.join(out_dir, "preview.pdf"), pages)
    return result


def _paint(page, canvas, geo, slide, dpi, index, total):
    ink = (26, 26, 26)
    accent = (31, 78, 121)
    muted = (90, 90, 90)

    def box(b, stroke=muted, width=0.6):
        page.rect(b["x"] * 72, b["y"] * 72, b["w"] * 72, b["h"] * 72, stroke=stroke,
                  line_w=width)
        canvas.rect(b["x"] * dpi, b["y"] * dpi, b["w"] * dpi, b["h"] * dpi, None,
                    border=stroke, border_w=1)

    title = (slide.get("title") or "").replace("**", "")
    if geo.get("title"):
        box(geo["title"], stroke=(200, 200, 200), width=0.4)
        size = slide.get("title_size", tmpl.TYPE["title"])
        for line_no, line in enumerate(textfit.wrap(title, geo["title"]["w"] * 72 - 2,
                                                    size)):
            page.text(geo["title"]["x"] * 72,
                      geo["title"]["y"] * 72 + size * 1.1 + line_no * size * 1.2,
                      size, line, accent, bold=True)
            canvas.text_bar(geo["title"]["x"] * dpi,
                            (geo["title"]["y"] * 72 + size * 0.45 +
                             line_no * size * 1.2) / 72 * dpi,
                            textfit.text_width(line, size) / 72 * dpi, size * 0.55 / 72 * dpi,
                            (31, 78, 121))
    body = geo.get("body")
    if body and slide.get("bullets"):
        box(body, stroke=(215, 215, 215), width=0.4)
        cursor = body["y"] * 72 + 4
        for bullet in slide["bullets"]:
            size = bullet.get("size", tmpl.TYPE["body"])
            lines = textfit.wrap("• " + bullet["text"].replace("**", ""),
                                 body["w"] * 72 - 10, size)
            for line_no, line in enumerate(lines):
                offset = size * 1.2
                page.text(body["x"] * 72 + 6,
                          cursor + size * 0.95 + line_no * offset, size, line, ink)
                canvas.text_bar((body["x"] * 72 + 8) / 72 * dpi,
                                (cursor + line_no * offset) / 72 * dpi,
                                textfit.text_width(line, size) / 72 * dpi,
                                size * 0.5 / 72 * dpi, (60, 60, 60))
            cursor += len(lines) * size * 1.2 + 6
    if slide.get("table") and body:
        rows = slide["table"]
        box(body, stroke=(215, 215, 215), width=0.4)
        row_h = min((body["h"] - 0.2) / max(len(rows), 1), 0.34)
        for r_index, row in enumerate(rows):
            y = body["y"] + r_index * row_h
            canvas.rect(body["x"] * dpi, y * dpi, body["w"] * dpi, row_h * dpi,
                        (222, 232, 244) if r_index == 0 else None,
                        border=(200, 200, 200), border_w=1)
            for c_index, cell in enumerate(row):
                x = body["x"] + c_index * body["w"] / max(len(row), 1)
                page.text(x * 72 + 4, y * 72 + row_h * 72 * 0.68, 9, str(cell)[:24], ink)
    if geo.get("figure") and not geo.get("pic"):
        geo = dict(geo)
        geo["pic"] = geo["figure"]
    if geo.get("table") and slide.get("table") and not geo.get("body"):
        geo = dict(geo)
        geo["body"] = geo["table"]
    pic = geo.get("pic")
    if pic and slide.get("figure"):
        figure = slide["figure"]
        target = figure.get("box") or pic
        rgb = None
        try:
            with open(figure.get("source") or "", "rb") as handle:
                decoded = raster.decode_png(handle.read())
            if decoded:
                rgb, src_w, src_h = decoded[2], decoded[0], decoded[1]
        except Exception:
            rgb = None
        if rgb:
            page.image(target["x"] * 72, target["y"] * 72, target["w"] * 72,
                       target["h"] * 72, rgb, src_w, src_h)
            canvas.blit(rgb, src_w, src_h, target["x"] * dpi, target["y"] * dpi,
                        target["w"] * dpi, target["h"] * dpi)
        else:
            box(pic, stroke=(180, 196, 214), width=0.8)
            canvas.rect(pic["x"] * dpi, pic["y"] * dpi, pic["w"] * dpi, pic["h"] * dpi,
                        (238, 242, 247))
            page.text(pic["x"] * 72 + 8, pic["y"] * 72 + 16, 9,
                      "figure: " + (figure.get("media") or ""), muted)
        if slide.get("caption"):
            cap = geo.get("caption")
            box(cap, stroke=(230, 230, 230), width=0.4)
            size = tmpl.TYPE["caption"]
            for line_no, line in enumerate(textfit.wrap(slide["caption"],
                                                        cap["w"] * 72 - 4, size)):
                page.text(cap["x"] * 72, cap["y"] * 72 + size + line_no * size * 1.2,
                          size, line, muted)
                canvas.text_bar(cap["x"] * dpi, (cap["y"] * 72 + line_no * size * 1.2)
                                / 72 * dpi, textfit.text_width(line, size) / 72 * dpi,
                                size * 0.5 / 72 * dpi, (120, 120, 120))
    if geo.get("ftr"):
        page.text(geo["ftr"]["x"] * 72, geo["ftr"]["y"] * 72 + 10, tmpl.TYPE["footer"],
                  (slide.get("footer") or "")[:90], muted)
    if geo.get("sldNum"):
        page.text(geo["sldNum"]["x"] * 72, geo["sldNum"]["y"] * 72 + 10,
                  tmpl.TYPE["footer"], "%d / %d" % (index, total), muted)


# ---------------------------------------------------------------- result ----
def write_result(plan, scan, out_dir, deck_path, media_report, checks, preview,
                 render_report, filled=None):
    contract = (scan.get("contract") or {}).get("output_contract") or {}
    artifacts = {}
    for name in ("deck.pptx", "preview.pdf", "preview_slide01.png"):
        path = os.path.join(out_dir, name)
        if os.path.isfile(path):
            artifacts[name] = path
    paths = {
        "deck": deck_path,
        "slides": "SLIDE_PLAN.json",
        "evidence": "EVIDENCE_MAP.json",
        "notes": "SPEAKER_NOTES.md",
        "render": (preview.get("pdf") or preview.get("png") or ""),
        "check": "CHECKS.json",
        "limits": "LIMITS.md",
        "change": "CHANGE_LOG.md",
        "source": "SOURCE_MAP.json",
        "template": "TEMPLATE_MAP.json",
        "audit": "PAGE_AUDIT.json",
        "fit": "FIT_LOG.md",
    }
    resolved = {}
    for key in contract:
        low = key.lower()
        if "status" in low:
            resolved[key] = None      # filled below
        elif any(token in low for token in ("slide", "deck", "present", "ppt")):
            resolved[key] = "deck.pptx"
        elif "note" in low:
            resolved[key] = paths["notes"]
        elif any(token in low for token in ("evidence", "citation", "source", "map")):
            resolved[key] = paths["evidence"]
        elif any(token in low for token in ("render", "export", "preview", "pdf", "png")):
            resolved[key] = paths["render"]
        elif any(token in low for token in ("uncertain", "limit", "caveat")):
            resolved[key] = "uncertainty"
        elif any(token in low for token in ("change", "edit")):
            resolved[key] = paths["change"]
        elif any(token in low for token in ("template", "master", "layout", "theme", "font")):
            resolved[key] = paths["template"]
        elif any(token in low for token in ("audit", "page", "deviation", "per_page")):
            resolved[key] = paths["audit"]
        elif any(token in low for token in ("fit", "overflow")):
            resolved[key] = paths["fit"]
        elif any(token in low for token in ("qa", "check", "report", "valid")):
            resolved[key] = paths["check"]
        elif any(token in low for token in ("outline", "plan", "structure", "page")):
            resolved[key] = paths["slides"]
        else:
            resolved[key] = {"pointer": paths["deck"], "note": "见 artifacts"}

    errors = [c for c in checks.get("checks", []) if not c["ok"] and c["level"] == "error"]
    slides_ok = checks.get("slides", 0)
    status = "success" if (not errors and slides_ok and artifacts) else (
        "partial" if artifacts else "failed")
    reason = ("核心产物齐备、error 级自检全过" if status == "success"
              else "产物已写出但存在未满足的检查项，见 LIMITS.md 与 CHECKS.json")

    result = {}
    for key in contract:
        value = resolved.get(key)
        if isinstance(value, dict) and value.get("pointer"):
            result[key] = value
        elif value is not None:
            result[key] = value
    result.update({
        "case_id": scan.get("case_id") or plan.get("document_title") or "case",
        "status": status,
        "status_reason": reason,
        "artifacts": artifacts,
        "slide_count": slides_ok,
        "constraints": plan.get("limits") or {},
        "sources": [{"path": s["path"], "chars": s["chars"]} for s in scan.get("text") or []],
        "source_extractors": scan.get("extractors") or {},
        "figure_registry": [{"id": e["id"], "kind": e["kind"], "locator": e["locator"],
                             "has_image": bool(e.get("images"))}
                            for e in (plan.get("registry") or {}).get("entries") or []],
        "uncertainty": plan.get("uncertainty") or [],
        "change_record": plan.get("changes") or [],
        "contract_provenance": {key: "filled" for key in contract},
        "preview": {"mode": preview.get("mode"), "pdf": preview.get("pdf"),
                    "png": preview.get("png"), "notes": preview.get("notes", [])},
        "media": media_report,
        "font_plan": ({"latin": (filled or {}).get("template", {}).get("theme", {}).get("major", ""),
                       "ea": (filled or {}).get("template", {}).get("theme", {}).get("major_ea", ""),
                       "declared_in": "模板主题（major/minor），文本 run 不写字体名，随主题继承"}
                      if filled else
                      {"latin": tmpl.FONTS["latin"], "ea": tmpl.FONTS["ea"],
                       "declared_in": "内部模板主题 + 每个 run，字体被替换时度量不变"}),
        "template_application": (_template_summary(filled) if filled else
                                 {"mode": "builtin", "layouts_used": [],
                                  "copied_parts": 0, "deviations": [],
                                  "note": "输入未提供 .pptx 模板，使用内置母版（同样是真母版/版式，"
                                          "不是截图）"}),
    })
    path = os.path.join(out_dir, "result.json")
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(result, handle, ensure_ascii=False, indent=2)
    return result, path
