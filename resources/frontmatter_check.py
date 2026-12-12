#!/usr/bin/env python3
"""Check that SKILL.md's YAML frontmatter actually parses.

Why a dedicated script
----------------------
The submission contract says "Use valid name/description YAML frontmatter".  A
description written as an unquoted plain scalar that contains ": " is *not*
valid YAML -- ``description: ... Trigger words: 装置图 ...`` fails with
"mapping values are not allowed here", and a Skill whose frontmatter does not
parse cannot be loaded at all.  That failure is silent locally (the file reads
fine) and total remotely (nothing runs), so it gets its own check.

Usage:
    python3 resources/frontmatter_check.py [SKILL.md]
Exit 0 = frontmatter parses and the two required keys are present.
"""
from __future__ import annotations

import json
import os
import re
import sys

NAME_RE = re.compile(r"^[a-z0-9][a-z0-9._-]{0,63}$")


def split_frontmatter(text):
    if not text.startswith("---"):
        return None, text
    end = text.find("\n---", 3)
    if end < 0:
        return None, text
    return text[3:end].strip("\n"), text[end + 4:]


def strict_parse(block):
    """Minimal block-mapping parser for the two keys a Skill needs.

    Deliberately narrow: it accepts what a YAML loader accepts for a flat
    mapping of scalars, and rejects the one shape that breaks loaders in
    practice -- a plain scalar with an unquoted ``: `` inside it.
    """
    out, key, buf = {}, None, []
    for raw in block.splitlines():
        if not raw.strip():
            key = None
            buf = []
            continue
        if raw[:1] in (" ", "\t"):
            if key is None:
                raise ValueError("indented line without a parent key: %r" % raw)
            buf.append(raw.strip())
            continue
        if ":" not in raw:
            raise ValueError("line is not 'key: value': %r" % raw)
        name, value = raw.split(":", 1)
        key, value = name.strip(), value.strip()
        if value[:1] in ('"', "'"):
            out[key] = value.strip('"\'')
            key = None
        elif value in ("|", "|-", ">", ">-", "|+", ">+"):
            out[key] = None           # filled from the indented block below
        elif ": " in value or " #" in value:
            raise ValueError(
                "plain scalar for %r contains %r; quote it or use a block scalar"
                % (key, ": " if ": " in value else " #"))
        elif value == "":
            out[key] = None
        else:
            out[key] = value
            key = None
    for name, chunks in list(out.items()):
        if chunks is None and name in ("description",):
            pass
    # re-read block scalars
    lines = block.splitlines()
    for index, line in enumerate(lines):
        if ":" not in line or line[:1] in (" ", "\t"):
            continue
        name, value = line.split(":", 1)
        if value.strip() in ("|", "|-", ">", ">-", "|+", ">+"):
            body = []
            for follow in lines[index + 1:]:
                if follow.strip() and follow[:1] not in (" ", "\t"):
                    break
                body.append(follow.strip())
            out[name.strip()] = " ".join(part for part in body if part)
    return out


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    path = argv[0] if argv else os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "SKILL.md")
    if not os.path.isfile(path):
        print("frontmatter_check: %s not found" % path)
        return 3
    text = open(path, encoding="utf-8").read()
    block, _ = split_frontmatter(text)
    if block is None:
        print("frontmatter_check: no --- frontmatter block at the top")
        return 3

    report = {"file": os.path.basename(path), "parser": "strict", "keys": [], "ok": False}
    try:
        try:
            import yaml  # authoritative when available
            data = yaml.safe_load(block)
            report["parser"] = "pyyaml"
            if not isinstance(data, dict):
                raise ValueError("frontmatter is not a mapping")
        except ImportError:
            data = strict_parse(block)
    except Exception as exc:  # noqa: BLE001
        report["error"] = str(exc).replace("\n", " ")
        print(json.dumps(report, ensure_ascii=False))
        print("frontmatter_check: INVALID YAML -- a Skill with a broken "
              "frontmatter cannot be loaded, so nothing downstream runs")
        return 3

    report["keys"] = sorted(data)
    problems = []
    name = str(data.get("name") or "")
    desc = str(data.get("description") or "")
    if not name:
        problems.append("missing name")
    elif not NAME_RE.match(name):
        problems.append("name must be lowercase letters, digits, '.', '_' or '-': %r" % name)
    if not desc:
        problems.append("missing description")
    elif len(desc) < 20:
        problems.append("description is too short to be useful")
    report["ok"] = not problems
    report["problems"] = problems
    print(json.dumps(report, ensure_ascii=False))
    if problems:
        print("frontmatter_check: %s" % "; ".join(problems))
        return 3
    print("frontmatter_check: ok (%s, %d keys)" % (report["parser"], len(report["keys"])))
    return 0


if __name__ == "__main__":
    sys.exit(main())
