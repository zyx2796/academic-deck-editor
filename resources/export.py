#!/usr/bin/env python3
"""Export the delivered deck to PDF (+ first-page PNG) on demand.

Kept separate because it is the one step that depends on the machine: LibreOffice
may not exist, and a missing renderer must not look like a broken deck.  The exit
code says which of the two happened.
"""
import argparse
import json
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import build as build_mod


def export(deck_path, out_dir):
    renderer = build_mod.find_renderer()
    if not renderer:
        return {"mode": "unavailable", "pdf": "", "png": "",
                "reason": "容器内没有 soffice / libreoffice；换一台有渲染器的机器再导出，"
                          "或用 PowerPoint 另存为 PDF"}
    profile = tempfile.mkdtemp(prefix="lo-export-")
    try:
        build_mod._soffice_convert(renderer, deck_path, out_dir, profile)
    except Exception as error:
        return {"mode": "failed", "pdf": "", "png": "", "reason": str(error)}
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(deck_path))[0] + ".pdf")
    if not os.path.isfile(pdf) or os.path.getsize(pdf) < 1000:
        return {"mode": "failed", "pdf": "", "png": "", "reason": "转换后的 PDF 缺失或过小"}
    png = build_mod._pdf_to_png(pdf, out_dir)
    return {"mode": "soffice", "pdf": pdf, "png": png, "renderer": renderer}


def main():
    parser = argparse.ArgumentParser(description="导出交付稿的 PDF/PNG 预览")
    parser.add_argument("--out", default="/app/output")
    parser.add_argument("--deck", default="")
    args = parser.parse_args()
    deck = args.deck or os.path.join(args.out, "deck.pptx")
    if not os.path.isfile(deck):
        print(json.dumps({"mode": "failed", "reason": "找不到 %s" % deck}, ensure_ascii=False))
        return 3
    report = export(deck, args.out)
    print(json.dumps(report, ensure_ascii=False))
    return 0 if report["mode"] == "soffice" else 0


if __name__ == "__main__":
    sys.exit(main())
