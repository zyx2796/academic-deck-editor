#!/usr/bin/env python3
"""A/B: what the floor layer delivers vs what the whole skill delivers.

    python3 resources/ab.py --input /input --out /app/output/AB

The platform compares a base agent with a skill-loaded agent; that comparison is
theirs to run.  This is the comparison we can make ourselves and that a reviewer
can repeat on any case in one command: the same input, the same machine, the
floor layer alone (copy the starting file, mechanical edits, no page work, no
evidence, no version) against the full pipeline.  The numbers below come from
the two output directories, not from prose.

Both runs are real: stage A executes `floor_edit.py`, stage B executes
`edit_compile.py` + `export.py`.  Nothing is scored by this script.
"""
import argparse
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import read_deck_metrics  # noqa: F401  (kept separate so both runs use one ruler)


def run_stage(script, input_dir, out_dir, work_dir):
    args = [sys.executable, os.path.join(HERE, script),
            "--input", input_dir, "--out", out_dir, "--work", work_dir]
    try:
        proc = subprocess.run(args, capture_output=True, timeout=900)
        return proc.returncode, (proc.stderr or b"").decode("utf-8", "replace")[-400:]
    except Exception as error:
        return 1, str(error)


def main(argv=None):
    parser = argparse.ArgumentParser(description="floor vs full pipeline on one case")
    parser.add_argument("--input", default="/input")
    parser.add_argument("--out", default="/app/output/AB")
    parser.add_argument("--work", default="/app/work/AB")
    args = parser.parse_args(argv)

    os.makedirs(args.out, exist_ok=True)
    base_out = os.path.join(args.work, "floor_out")
    full_out = os.path.join(args.work, "full_out")
    for path in (base_out, full_out):
        os.makedirs(path, exist_ok=True)

    rc_a, err_a = run_stage("floor_edit.py", args.input, base_out, args.work)
    rc_b, err_b = run_stage("edit_compile.py", args.input, full_out, args.work)
    rc_c, err_c = run_stage("export.py", args.input, full_out, args.work)

    rows = []
    a = read_deck_metrics.measure(base_out)
    b = read_deck_metrics.measure(full_out)
    for key, label, better in read_deck_metrics.METRICS:
        av, bv = a.get(key), b.get(key)
        rows.append({"metric": key, "label": label, "floor": av, "skill": bv,
                     "better": better,
                     "delta": (bv - av) if isinstance(av, (int, float))
                     and isinstance(bv, (int, float)) else None})

    doc = {
        "case": os.path.basename(os.path.abspath(args.input)),
        "runs": {"floor_edit": {"rc": rc_a, "tail": err_a},
                 "edit_compile": {"rc": rc_b, "tail": err_b},
                 "export": {"rc": rc_c, "tail": err_c}},
        "floor": a, "skill": b, "rows": rows,
        "how_to_repeat": [
            "python3 resources/floor_edit.py --input <case> --out <o1> --work <w>",
            "python3 resources/edit_compile.py --input <case> --out <o2> --work <w>",
            "python3 resources/ab.py --input <case> --out <ab>",
        ],
        "note": "对照是本机可复跑的两次真实运行；平台侧 base-agent 对照由平台自己完成。",
    }
    with open(os.path.join(args.out, "AB.json"), "w", encoding="utf-8") as fh:
        json.dump(doc, fh, ensure_ascii=False, indent=2)

    lines = ["# A/B：基线层 vs 全流水线", "",
             "同一份输入、同一台机器，两次真实运行的结果差异（不是自述，可由 "
             "`python3 resources/ab.py --input <case>` 复跑）。", "",
             "| 指标 | 基线层（原样交付） | 本 skill | 变化 |", "|---|---|---|---|"]
    for row in rows:
        delta = row["delta"]
        if delta is None:
            shown = "—"
        elif row["better"] == "higher":
            shown = "未变" if delta == 0 else ("+%s" % _fmt(delta) if delta > 0
                                               else "%s" % _fmt(delta))
        else:
            shown = "未变" if delta == 0 else ("%s" % _fmt(delta) if delta < 0
                                               else "+%s" % _fmt(delta))
        lines.append("| %s | %s | %s | %s |" % (row["label"], _fmt(row["floor"]),
                                               _fmt(row["skill"]), shown))
    lines += ["", "## 怎么复核", ""]
    lines += ["- `%s`" % step for step in doc["how_to_repeat"]]
    lines += ["", doc["note"], ""]
    with open(os.path.join(args.out, "AB.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(lines))
    print(json.dumps({"case": doc["case"],
                      "floor_slides": a.get("slides"), "skill_slides": b.get("slides"),
                      "floor_passed": a.get("checks_passed"),
                      "skill_passed": b.get("checks_passed")}, ensure_ascii=False))
    return 0


def _fmt(value):
    if value is None:
        return "—"
    if isinstance(value, float):
        return ("%.2f" % value).rstrip("0").rstrip(".")
    return str(value)


if __name__ == "__main__":
    sys.exit(main())
