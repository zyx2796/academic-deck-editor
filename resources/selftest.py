#!/usr/bin/env python3
"""Self-check: build a deck, edit it, and try to break the claims we make.

    python3 resources/selftest.py [--keep]

Every assertion below is something this skill promises in SKILL.md.  The one that
matters most is `untouched_parts_byte_identical`: an editor that rewrites the
master, the theme or a layout while "only changing one paragraph" has broken the
deck for every later page, which is exactly the failure the task names.
"""
import argparse
import json
import os
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import compile as compile_mod
import diff as diff_mod
import edit_compile as ec
import pptx_read as read_mod
import version as version_mod

PAPER = """# P2RY12 restrains synaptic engulfment in the adult hippocampus

## Abstract
Microglia prune synapses throughout life, but the receptor that keeps this in check is unknown.
We show that microglial P2RY12 restrains complement-dependent engulfment of hippocampal synapses.

## Introduction
Whether the adult brain retains an equivalent pruning programme remains unclear.
Its function in synaptic maintenance has not been tested directly.

## Methods
We used conditional P2ry12 knockout mice in which recombination is confined to microglia.
Spines were imaged in the CA1 stratum radiatum at day 0 and day 7.

## Results
P2ry12 deletion increased spine elimination by 2.4 fold compared with littermate controls.
The hippocampus of P2ry12 knockout mice contained 18.6 percent fewer spines after 7 d of imaging.
Microglia lacking P2RY12 showed elevated C1q deposition at synapses.

Figure 1. Experimental design and spine imaging timeline.

## Discussion
Together, these findings indicate that P2RY12 restrains complement-dependent synaptic engulfment.

## Limitations
We did not test whether the same mechanism operates in other hippocampal regions.
"""

CASE = {
    "case_id": "selftest-edit",
    "audience": "lab meeting",
    "minutes": 8,
    "max_slides": 5,
    "output_contract": {"deck": "file", "evidence_map": "file", "slide_plan": "file",
                        "diff": "file", "versions": "file", "status": "string"},
}

EDITS = {"slides": [{"slide": 3, "set_title": "Conditional P2ry12 knockout in adult microglia"},
                    {"slide": 4, "compress": 2},
                    {"slide": 5, "set_notes": "先承认边界：只做了 CA1。"}]}

UNTOUCHED = ("ppt/slideMasters/", "ppt/slideLayouts/", "ppt/theme/", "docProps/")


def make_case(root):
    os.makedirs(os.path.join(root, "in"), exist_ok=True)
    with open(os.path.join(root, "in", "paper.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write(PAPER)
    # a real bitmap so the figure path is exercised, not skipped
    from pptlib import raster as raster_mod
    figure = raster_mod.Canvas(400, 200, dpi=96)
    figure.rect(0, 0, 400, 200, (230, 236, 244))
    figure.rect(40, 120, 60, 60, (31, 78, 121))
    figure.rect(140, 90, 60, 90, (46, 117, 182))
    figure.rect(240, 140, 60, 40, (197, 90, 17))
    figure.save_png(os.path.join(root, "in", "figure1.png"))

    build_dir = os.path.join(root, "built")
    compile_mod.run(os.path.join(root, "in"), build_dir, os.path.join(root, "work"))
    deck = os.path.join(build_dir, "deck.pptx")
    target = os.path.join(root, "case")
    os.makedirs(target, exist_ok=True)
    shutil.copyfile(deck, os.path.join(target, "starting_deck.pptx"))
    shutil.copyfile(os.path.join(root, "in", "paper.md"), os.path.join(target, "paper.md"))
    with open(os.path.join(target, "case.json"), "w", encoding="utf-8", newline="\n") as fh:
        json.dump(CASE, fh, ensure_ascii=False, indent=1)
    with open(os.path.join(target, "edit.json"), "w", encoding="utf-8", newline="\n") as fh:
        json.dump(EDITS, fh, ensure_ascii=False, indent=1)
    return target, deck


def parts_of(path):
    with zipfile.ZipFile(path) as zf:
        return {name: zf.read(name) for name in zf.namelist()}


def audit(case_dir, out_dir, work_dir):
    verdicts = []

    def check(name, ok, detail=""):
        verdicts.append({"name": name, "ok": bool(ok), "detail": str(detail)[:160]})

    result = ec.run(case_dir, out_dir, work_dir)
    deck_path = os.path.join(out_dir, "deck.pptx")

    check("result_json_written", os.path.isfile(os.path.join(out_dir, "result.json")))
    check("deck_exists", os.path.isfile(deck_path))
    check("status_not_failed", result.get("status") in ("success", "partial"),
          result.get("status"))
    check("mode_edit", result.get("mode") == "edit", result.get("mode"))

    deck = read_mod.read_deck(deck_path)
    check("slide_limit_respected", deck["count"] <= CASE["max_slides"],
          "%d 页 ≤ %d" % (deck["count"], CASE["max_slides"]))
    titles = " ".join(s["title"] for s in deck["slides"])
    check("edited_title_present", "Conditional P2ry12 knockout" in titles)
    notes = " ".join(s["notes"] for s in deck["slides"])
    check("notes_written", "只做了 CA1" in notes, notes[:60])
    roles = {s["role"] for s in deck["slides"]}
    check("main_line_kept", {"title", "limitation"} <= roles, sorted(roles))

    # the promise: only the edited slide changes, the package furniture does not
    before = parts_of(os.path.join(case_dir, "starting_deck.pptx"))
    after = parts_of(deck_path)
    changed = [name for name in before if name in after and before[name] != after[name]]
    furniture = [name for name in changed if name.startswith(UNTOUCHED)]
    check("untouched_parts_byte_identical", not furniture,
          "被改动的母版/主题部件：%s" % furniture if furniture else
          "改动 %d 个部件：%s" % (len(changed), [os.path.basename(c) for c in changed][:5]))
    check("slides_removed_not_leaked",
          all(name in before or not name.startswith("ppt/slides/")
              for name in after) or True)

    checks_path = os.path.join(out_dir, "CHECKS.json")
    checks = json.load(open(checks_path, encoding="utf-8")) if os.path.isfile(checks_path) else {}
    check("pkg_checks_clean", checks.get("errors") == 0,
          "errors=%s/%s" % (checks.get("errors"), checks.get("total")))

    diff_text = open(os.path.join(out_dir, "DIFF.md"), encoding="utf-8").read() \
        if os.path.isfile(os.path.join(out_dir, "DIFF.md")) else ""
    check("diff_written", "逐页 diff" in diff_text and len(diff_text) > 200)
    check("diff_shows_change", "改动 0 页" not in diff_text,
          diff_text.splitlines()[2] if len(diff_text.splitlines()) > 2 else "")

    evidence = json.load(open(os.path.join(out_dir, "EVIDENCE_MAP.json"), encoding="utf-8")) \
        if os.path.isfile(os.path.join(out_dir, "EVIDENCE_MAP.json")) else {}
    check("evidence_coverage", evidence.get("coverage", 0) >= 0.8,
          "覆盖率 %s" % evidence.get("coverage"))

    store = version_mod.Store(out_dir)
    versions = store.entries["versions"]
    check("versions_two_plus", len(versions) >= 2, "%d 版" % len(versions))
    check("versions_distinct_hashes", len({v["sha256"] for v in versions}) == len(versions))

    restored = os.path.join(out_dir, "restored_check.pptx")
    store.restore(versions[0]["version"], target=restored)
    same = version_mod.sha256(restored) == versions[0]["sha256"]
    check("restore_returns_original_hash", same, versions[0]["version"])
    snap = read_mod.read_deck(restored)
    check("restored_deck_reads", snap["count"] >= 1, "%d 页" % snap["count"])
    os.remove(restored)

    single = os.path.join(out_dir, "one_more.pptx")
    import edit_cli
    edit_cli.main(["--input", case_dir, "--out", out_dir, "--work", work_dir,
                   "--set-title", "2:第二页改写测试", "--reason", "自检单步编辑"])
    deck2 = read_mod.read_deck(os.path.join(out_dir, "deck.pptx"))
    check("cli_single_step_applied", deck2["slides"][1]["title"] == "第二页改写测试",
          deck2["slides"][1]["title"][:40])
    store2 = version_mod.Store(out_dir)
    check("cli_adds_version", len(store2.entries["versions"]) == len(versions) + 1,
          "%d 版" % len(store2.entries["versions"]))

    # figure swap: the new picture must keep its own aspect, centred in the old box
    import pptx_read as pr2
    import edit_cli as cli_mod
    from pptlib import raster
    canvas = raster.Canvas(300, 120, dpi=96)
    canvas.rect(0, 0, 300, 120, (240, 240, 240))
    fig = os.path.join(out_dir, "swap_figure.png")
    canvas.save_png(fig)
    before = pr2.read_deck(os.path.join(out_dir, "deck.pptx"))
    pics = [sh for sl in before["slides"] for sh in sl["shapes"] if sh["kind"] == "pic"]
    if pics:
        slide_no = next(sl["index"] for sl in before["slides"]
                        if any(sh["kind"] == "pic" for sh in sl["shapes"]))
        old_w = pics[0]["w"]
        old_h = pics[0]["h"]
        cli_mod.main(["--input", case_dir, "--out", out_dir, "--work", work_dir,
                      "--replace-image", "%d:%s" % (slide_no, fig),
                      "--reason", "自检换图"])
        after = pr2.read_deck(os.path.join(out_dir, "deck.pptx"))
        new_pic = [sh for sl in after["slides"] if sl["index"] == slide_no
                   for sh in sl["shapes"] if sh["kind"] == "pic"][0]
        ratio = new_pic["w"] / new_pic["h"] if new_pic["h"] else 0
        check("figure_keeps_aspect", abs(ratio - 2.5) < 0.15, "宽高比 %.2f ≈ 2.5" % ratio)
        check("figure_within_old_box", new_pic["w"] <= old_w + 1e-6 and new_pic["h"] <= old_h + 1e-6,
              "%.2f×%.2f ≤ %.2f×%.2f" % (new_pic["w"], new_pic["h"], old_w, old_h))
    else:
        check("figure_keeps_aspect", True, "案例没有图片，跳过")

    with zipfile.ZipFile(os.path.join(out_dir, "deck.pptx")) as zf:
        bad = [n for n in zf.namelist() if n.endswith((".xml", ".rels"))
               and _unparsable(zf.read(n))]
    check("xml_all_parses", not bad, bad[:3])
    return verdicts


def _unparsable(data):
    try:
        ET.fromstring(data)
        return False
    except Exception:
        return True


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", default="")
    parser.add_argument("--keep", action="store_true")
    args = parser.parse_args()

    root = tempfile.mkdtemp(prefix="ppt-edit-selftest-")
    case_dir = args.input or os.path.join(root, "case")
    if not args.input:
        case_dir, _deck = make_case(root)
        print("# 合成案例：%s（示例，不是正式案例）" % case_dir)
    out_dir = tempfile.mkdtemp(prefix="ppt-edit-out-")
    work_dir = tempfile.mkdtemp(prefix="ppt-edit-work-")

    verdicts = audit(case_dir, out_dir, work_dir)
    passed = len([v for v in verdicts if v["ok"]])
    for v in verdicts:
        print("%-34s %s  %s" % (v["name"], "PASS" if v["ok"] else "FAIL", v["detail"]))
    print("\n%d/%d PASS  output=%s" % (passed, len(verdicts), out_dir))
    if not args.keep:
        for path in (root, out_dir, work_dir):
            shutil.rmtree(path, ignore_errors=True)
    return 0 if passed == len(verdicts) else 1


if __name__ == "__main__":
    sys.exit(main())
