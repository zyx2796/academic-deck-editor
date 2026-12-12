#!/usr/bin/env python3
"""Keep every version of the deck, so "which one did I send" has an answer.

The task names this failure directly: "多轮迭代之后无法回到上一版，也说不清哪一版
是交付版".  So each edit round lands in `versions/vN/` with a hash, a one-line
reason and a diff against the version before it; `restore` puts an earlier version
back without touching the history.
"""
import datetime
import hashlib
import json
import os
import shutil

import pptx_read as pr
import diff as diff_mod

VERSIONS = "versions"
INDEX = "VERSIONS.json"
CHANGES = "CHANGES.md"


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _load(path, default):
    try:
        with open(path, encoding="utf-8") as fh:
            return json.load(fh)
    except (OSError, ValueError):
        return default


def _dump(path, data):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
        fh.write("\n")


class Store(object):
    def __init__(self, out_dir):
        self.out = os.path.abspath(out_dir)
        self.dir = os.path.join(self.out, VERSIONS)
        self.index_path = os.path.join(self.out, INDEX)
        self.entries = _load(self.index_path, {"versions": []})

    # -- write -------------------------------------------------------------
    def next_label(self):
        return "v%d" % (len(self.entries["versions"]) + 1)

    def record(self, deck_path, reason, edits=None, label=None, before=None):
        """Copy `deck_path` into the store as the next version."""
        label = label or self.next_label()
        folder = os.path.join(self.dir, label)
        os.makedirs(folder, exist_ok=True)
        target = os.path.join(folder, "deck.pptx")
        shutil.copyfile(deck_path, target)
        digest = sha256(target)

        try:
            deck = pr.read_deck(target)
            slides = pr.summary(deck)
            count = deck["count"]
        except Exception:
            slides, count = [], 0

        entry = {
            "version": label,
            "created": datetime.datetime.now().astimezone().isoformat(timespec="seconds"),
            "reason": reason,
            "deck": os.path.relpath(target, self.out).replace("\\", "/"),
            "sha256": digest,
            "slides": count,
            "edits": edits or [],
            "slide_titles": [s["title"][:70] for s in slides],
        }
        if before and os.path.isfile(before):
            try:
                d = diff_mod.compare(pr.read_deck(before), pr.read_deck(target))
                entry["diff"] = {"changed": d["changed"], "added": d["added"],
                                 "removed": d["removed"],
                                 "numbers_added": d["numbers_added"],
                                 "numbers_removed": d["numbers_removed"]}
                with open(os.path.join(folder, "DIFF.md"), "w",
                          encoding="utf-8", newline="\n") as fh:
                    fh.write(diff_mod.to_markdown(
                        d, label_before=self._label_of(before), label_after=label))
                entry["diff_md"] = os.path.relpath(
                    os.path.join(folder, "DIFF.md"), self.out).replace("\\", "/")
            except Exception as error:
                entry["diff_error"] = str(error)

        self.entries["versions"].append(entry)
        self.entries["latest"] = label
        _dump(self.index_path, self.entries)
        self._append_changes(entry)
        return entry

    def _label_of(self, path):
        digest = sha256(path)
        for entry in self.entries["versions"]:
            if entry.get("sha256") == digest:
                return entry["version"]
        return "上一版"

    def _append_changes(self, entry):
        path = os.path.join(self.out, CHANGES)
        new = not os.path.isfile(path)
        lines = []
        if new:
            lines += ["# 改动记录", "",
                      "每一版一份文件，`versions/vN/deck.pptx`；哈希见 `VERSIONS.json`。", ""]
        lines += ["## %s — %s" % (entry["version"], entry["created"]), "",
                  "原因：%s" % entry["reason"], "",
                  "哈希：`%s`" % entry["sha256"][:16], ""]
        if entry.get("edits"):
            lines.append("改动：")
            for item in entry["edits"]:
                lines.append("- %s" % item)
            lines.append("")
        if entry.get("diff"):
            d = entry["diff"]
            lines.append("相对上一版：改动 %d 页，新增 %d 页，删除 %d 页"
                         % (d["changed"], len(d["added"]), len(d["removed"])))
            lines.append("")
        with open(path, "a", encoding="utf-8", newline="\n") as fh:
            fh.write("\n".join(lines) + "\n")

    # -- read / restore ----------------------------------------------------
    def latest(self):
        if not self.entries["versions"]:
            return None
        return self.entries["versions"][-1]

    def get(self, label):
        for entry in self.entries["versions"]:
            if entry["version"] == label:
                return entry
        return None

    def restore(self, label, target=None):
        """Put `label` back as the delivered deck; history is untouched."""
        entry = self.get(label)
        if not entry:
            raise KeyError("no such version: %s" % label)
        source = os.path.join(self.out, entry["deck"])
        target = target or os.path.join(self.out, "deck.pptx")
        shutil.copyfile(source, target)
        self.entries["restored_from"] = label
        self.entries["delivered"] = os.path.relpath(target, self.out).replace("\\", "/")
        _dump(self.index_path, self.entries)
        with open(os.path.join(self.out, CHANGES), "a", encoding="utf-8",
                  newline="\n") as fh:
            fh.write("\n## 回退 — %s\n\n恢复到 %s（哈希 `%s`），后续版本仍在 `versions/` 里。\n"
                     % (datetime.datetime.now().astimezone().isoformat(timespec="seconds"),
                        label, entry["sha256"][:16]))
        return target
