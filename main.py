#!/usr/bin/env python3
"""One entry point, no shell needed.

    python3 main.py [input_dir] [output_dir] [work_dir]
    defaults: /input  /app/output  /app/work

Three stages, in this order:
  1. floor_edit  -- put an openable delivery in output/ before trying anything
                    clever: the starting deck copied as-is, with a result.json
                    that says so.
  2. edit_compile-- read the case, apply the edits it asks for, rebuild the
                    evidence map, the per-page diff and the version history, then
                    validate the package by reopening it.  With no deck in the
                    input it falls through to the build pipeline instead.
  3. export      -- LibreOffice PDF/PNG when a renderer exists; the missing-renderer
                    case is recorded, not hidden.

Exit code 0 whenever output/result.json exists: a deck plus a stated limitation is
a delivery, a crash is not.
"""
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
RES = os.path.join(HERE, "resources")


def stage(label, script, args, timeout=600):
    print(label, flush=True)
    try:
        proc = subprocess.run([sys.executable, os.path.join(RES, script)] + args,
                              cwd=HERE, capture_output=True, timeout=timeout)
        out = (proc.stdout or b"").decode("utf-8", "replace").strip().splitlines()
        err = (proc.stderr or b"").decode("utf-8", "replace").strip().splitlines()
        for line in out[-3:]:
            print("   " + line, flush=True)
        if proc.returncode not in (0,) and err:
            print("   ! " + err[-1], flush=True)
        return proc.returncode
    except Exception as error:
        print("   ! %s 未完成：%s" % (script, error), flush=True)
        return 1


def main(argv):
    input_dir = os.path.abspath(argv[1] if len(argv) > 1 else "/input")
    out_dir = os.path.abspath(argv[2] if len(argv) > 2 else "/app/output")
    work_dir = os.path.abspath(argv[3] if len(argv) > 3 else "/app/work")
    for path in (out_dir, work_dir):
        try:
            os.makedirs(path, exist_ok=True)
        except OSError as error:
            sys.stderr.write("main.py: 无法创建 %s：%s\n" % (path, error))
            return 3
    stage_dir = os.path.join(work_dir, "stage")
    if os.path.isdir(stage_dir):
        for name in sorted(os.listdir(stage_dir)):
            try:
                os.remove(os.path.join(stage_dir, name))
            except OSError:
                pass

    common = ["--input", input_dir, "--out", out_dir, "--work", work_dir]
    stage("[1/3] 基线：起始 deck 原样交付", "floor_edit.py", common)
    stage("[2/3] 编辑/建页：按指令改并重算证据", "edit_compile.py", common)
    stage("[3/3] 导出：有渲染器就出 PDF", "export.py", ["--out", out_dir])

    result = os.path.join(out_dir, "result.json")
    if not os.path.isfile(result):
        sys.stderr.write("main.py: 没有产出 result.json\n")
        return 3
    try:
        with open(result, encoding="utf-8") as fh:
            data = json.load(fh)
        print(json.dumps({"status": data.get("status"), "slides": data.get("slide_count"),
                          "mode": data.get("mode")}, ensure_ascii=False))
    except Exception:
        pass
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
