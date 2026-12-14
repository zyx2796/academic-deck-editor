"""Orchestrator: input directory in, one audited deck out.

    python3 compile.py --input /input --out /app/output --work /app/work

Order is deliberate.  The plan is built from the material, the deck is written,
and only then is the *written file* validated and previewed; result.json reports
what the validator found, not what the planner intended.  If a stage fails, the
baseline layer (floor.py) has already put a valid contract-complete deck in the
output directory, and this run reports itself as partial rather than pretending.

Exit code 0 means "a result.json was written", not "everything is perfect": the
run's own honesty lives in result.json's status, where a renderer or a reader
can act on it.
"""

import argparse
import json
import os
import sys
import traceback

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import scan as scan_mod          # noqa: E402
import figs as figs_mod          # noqa: E402
import plan as plan_mod          # noqa: E402
import build as build_mod        # noqa: E402
import validate as validate_mod  # noqa: E402
import docs as docs_mod          # noqa: E402
from pptlib import tmpl          # noqa: E402

LABELS = {
    "footer": "论文汇报",
    "subtitle": "论文汇报",
}


def prepare(work_dir):
    for sub in ("", "stage"):
        path = os.path.join(work_dir, sub)
        os.makedirs(path, exist_ok=True)


def run(input_dir, out_dir, work_dir):
    prepare(work_dir)
    os.makedirs(out_dir, exist_ok=True)

    found = scan_mod.scan(input_dir, work_dir)
    found["input"] = os.path.abspath(input_dir)
    registry = figs_mod.build_registry(found["blocks"], found["images"])
    if found.get("deck_outline") and not registry.get("entries"):
        # no paper: the starting deck is the material
        deck_plan = plan_mod.from_outline(found, LABELS)
    else:
        deck_plan = plan_mod.build(found, registry, LABELS)

    template = (found.get("template") or {}).get("abs") or ""
    deck_path, media_report, changes, filled = build_mod.build_deck(
        deck_plan, found, out_dir, work_dir, template=template,
        footer=LABELS["footer"])
    checks = validate_mod.validate(out_dir, deck_plan, found, {}, filled)
    preview = build_mod.render_preview(deck_path, out_dir, deck_plan, filled)
    # the page audit has to exist before it can be checked, and it quotes the
    # checks, so it is written twice: once to be inspected, once with the final
    # verdict after the preview exists
    docs_mod.template_map(found, filled, deck_plan, out_dir)
    docs_mod.page_audit(deck_plan, checks, preview, filled, out_dir)
    docs_mod.fit_log(deck_plan, filled, out_dir)
    checks = validate_mod.validate(out_dir, deck_plan, found, preview, filled)
    docs_mod.page_audit(deck_plan, checks, preview, filled, out_dir)

    docs_mod.slide_plan(deck_plan, out_dir)
    docs_mod.evidence_map(deck_plan, out_dir)
    docs_mod.speaker_notes(deck_plan, out_dir)
    docs_mod.change_log(deck_plan, out_dir)
    docs_mod.source_map(found, out_dir)
    docs_mod.checks_file(checks, out_dir)

    result, result_path = build_mod.write_result(
        deck_plan, found, out_dir, deck_path, media_report, checks, preview,
        {"mode": preview.get("mode")}, filled)
    docs_mod.limits(deck_plan, found, checks, preview, out_dir)

    with open(os.path.join(work_dir, "plan.json"), "w", encoding="utf-8") as handle:
        json.dump({"slides": len(deck_plan["slides"]),
                   "evidence": len(deck_plan["evidence"]),
                   "checks": checks.get("passed")}, handle, ensure_ascii=False)
    return result


def main(argv=None):
    parser = argparse.ArgumentParser(description="paper -> academic slide deck")
    parser.add_argument("--input", default="/input")
    parser.add_argument("--out", default="/app/output")
    parser.add_argument("--work", default="/app/work")
    args = parser.parse_args(argv)
    try:
        result = run(args.input, args.out, args.work)
        print(json.dumps({"status": result.get("status"),
                          "slides": result.get("slide_count"),
                          "case_id": result.get("case_id")},
                         ensure_ascii=False))
        return 0
    except Exception as error:
        traceback.print_exc()
        os.makedirs(args.out, exist_ok=True)
        fallback = {
            "case_id": os.path.basename(os.path.abspath(args.input)),
            "status": "failed",
            "status_reason": "pipeline error: %s" % str(error)[:200],
            "uncertainty": [{"kind": "run_failed", "detail": str(error)[:400]}],
            "change_record": [],
            "artifacts": {},
        }
        with open(os.path.join(args.out, "result.json"), "w", encoding="utf-8") as handle:
            json.dump(fallback, handle, ensure_ascii=False, indent=2)
        return 0


if __name__ == "__main__":
    sys.exit(main())
