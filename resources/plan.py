"""Decide the page sequence, then make it fit.

This is where the paper's continuous argument becomes a deck: which sentences
are claims, which claim gets its own page, which page cites which figure, what
the speaker says over it, and whether the text physically fits the template.

Four rules govern everything here:

* One page, one claim.  A page whose title needs "and" twice is two pages.
* A claim appears once.  The abstract restates the results, so the same sentence
  arrives twice; the deck keeps the copy from the section that carries the
  evidence and drops the restatement.
* A page cites a figure only if the registry has that figure *and* the figure is
  about what the page claims.  Matching a caption to the page by shared terms is
  what stops Figure 1 (experimental design) from being pasted onto a results page
  just because it comes first in the paper.
* Fit is computed, not hoped for.  Any reduction, or any bullet dropped for
  space, is written into the change record.
"""

import os
import re

from pptlib import tmpl, textfit
import claims as claims_mod
import figs as figs_mod

DEFAULT = {"audience": "研究组会（同领域研究生与 PI）", "minutes": 12,
           "max_slides": 12, "language": "auto"}

ROLE_PAGES = ("question", "approach", "result", "limitation", "conclusion")

STOP = set(("the a an of in on at to for with by and or but that this these those is are "
            "was were be been being as from into than then which who whom whose it its "
            "we our they their he she his her not no nor do does did have has had can "
            "could may might will would should must also more most less least such "
            "there here about between within during after before both each other same "
            "using used show showed shown find found reveal revealed increase increased "
            "decrease decreased").split())


# ------------------------------------------------------------ constraints ----
def constraints(scan, task_text):
    """Audience, speaking time and slide cap: from the case first, then the task."""
    limits = dict(DEFAULT)
    contract = scan.get("contract") or {}
    for key in ("audience", "minutes", "duration_min", "max_slides", "slide_limit",
                "language"):
        if key in contract and contract[key] not in (None, ""):
            limits["minutes" if key == "duration_min" else key] = contract[key]
    blob = " ".join([str(task_text or "")] + [str(v) for v in contract.values()])
    match = re.search(r"(\d{1,2})\s*(?:min|minute|minutes|分钟)", blob, re.I)
    if match and limits["minutes"] == DEFAULT["minutes"]:
        limits["minutes"] = int(match.group(1))
    match = re.search(r"(?:at most|no more than|maximum of|up to|不超过|最多)\s*(\d{1,2})\s*"
                      r"(?:slides|slide|页|张)", blob, re.I)
    if match and limits["max_slides"] == DEFAULT["max_slides"]:
        limits["max_slides"] = int(match.group(1))
    try:
        limits["minutes"] = max(3, min(60, int(limits["minutes"])))
    except Exception:
        limits["minutes"] = DEFAULT["minutes"]
    try:
        limits["max_slides"] = max(4, min(30, int(limits["max_slides"])))
    except Exception:
        limits["max_slides"] = DEFAULT["max_slides"]
    # a talk is about one page per minute, and a cap is a cap
    limits["target"] = min(limits["max_slides"],
                           max(5, int(round(limits["minutes"] * 0.9)) + 1))
    return limits


# ------------------------------------------------------------------ terms ----
def _tokens(text):
    return [t for t in re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]{2,}", str(text or "").lower())
            if t not in STOP and len(t) > 1]


def _jaccard(a, b):
    if not a or not b:
        return 0.0
    return len(a & b) / float(len(a | b))


def _section_priority(section):
    low = (section or "").lower()
    for key, priority in (("result", 5), ("finding", 5), ("discussion", 4),
                          ("conclusion", 4), ("method", 3), ("experiment", 3),
                          ("intro", 2), ("background", 2), ("abstract", 1)):
        if key in low:
            return priority
    return 2


def _dedupe(items):
    """One copy of each claim, from the section that carries the evidence.

    Comparison runs on the sentence with its reporting clause removed, because
    "We found that X increased" and "X increased" are the same claim written
    twice -- once in the abstract, once in the results.
    """
    ordered = sorted(items, key=lambda it: (-it.get("priority", 2), it.get("index", 0)))
    kept = []
    for item in ordered:
        bag = set(_tokens(claims_mod.strip_lead_in(item["text"])))
        if any(_jaccard(bag, set(_tokens(claims_mod.strip_lead_in(other["text"]))))
               >= 0.72 for other in kept):
            continue
        kept.append(item)
    kept.sort(key=lambda it: it.get("index", 0))
    return kept


# --------------------------------------------------------------- fitting ----
def _box_pt(box):
    return box["w"] * 72.0, box["h"] * 72.0


def fit_bullets(items, box, start=tmpl.TYPE["body"], floor=tmpl.TYPE["body_min"]):
    """Largest readable size for these bullets; drop the tail only if forced."""
    dropped = []
    working = [dict(item) for item in items]
    width_pt, height_pt = _box_pt(box)
    while working:
        size, need = textfit.fit_size(working, width_pt - 6, height_pt - 2, start, floor)
        if size:
            for item in working:
                item["size"] = round(size, 1)
            return working, dropped, need
        if len(working) == 1:
            break
        # drop the least load-bearing bullet: the last one, and never a bullet
        # that carries a measured value, because that value is the evidence
        victim = None
        for index in range(len(working) - 1, -1, -1):
            if not claims_mod.numbers_in(working[index]["text"]):
                victim = index
                break
        if victim is None:
            victim = len(working) - 1
        dropped.append(working.pop(victim))
    size, need = textfit.fit_size(working or [{"text": " "}], width_pt - 6, height_pt - 2,
                                  start, max(10, floor - 2))
    for item in working:
        item["size"] = round(size or floor, 1)
    return working, dropped, need


def fit_title(title, box, numbers=(), sizes=None, allow_trim=True):
    """Title size, with a clause cut only if the claim truly cannot fit."""
    width_pt, height_pt = _box_pt(box)
    sizes = sizes or [tmpl.TYPE["title"], tmpl.TYPE["title"] - 3,
                      tmpl.TYPE["title"] - 6, tmpl.TYPE["title"] - 9]
    for size in sizes:
        para = [{"text": claims_mod.keyword_emphasis(title, numbers)}]
        ok, _need = textfit.fits(para, width_pt, height_pt, size, margin=0.95)
        if ok:
            return size, claims_mod.keyword_emphasis(title, numbers), ""
    if not allow_trim:
        return sizes[-1], claims_mod.keyword_emphasis(title, numbers), ""
    shorter = claims_mod.claim_title(title, max_chars=56, max_words=10)
    if shorter and shorter != title:
        for size in sizes:
            para = [{"text": claims_mod.keyword_emphasis(shorter, numbers)}]
            ok, _need = textfit.fits(para, width_pt, height_pt, size, margin=0.95)
            if ok:
                return size, claims_mod.keyword_emphasis(shorter, numbers), title
        return sizes[-1], claims_mod.keyword_emphasis(shorter, numbers), title
    return sizes[-1], claims_mod.keyword_emphasis(title, numbers), ""


# ------------------------------------------------------------------ notes ----
def _clip(text, limit):
    text = re.sub(r"\s+", " ", str(text or "")).strip()
    return text if len(text) <= limit else text[:limit - 1] + "…"


def build_notes(tail, locator, next_claim, extra=None, backup=""):
    """Notes that add what the slide does not say.

    Three things belong on a lectern and none of them is the slide text: where
    the claim comes from, the qualifier the page had to cut, and a backup
    sentence for the question that follows.  A note that reprints the bullet is
    noise -- the speaker can already see the bullet.
    """
    lines = ["依据：%s" % (locator or "材料自身表述")]
    if tail:
        lines.append("页面短语截去的限定：「%s」" % _clip(tail, 90))
    if backup:
        lines.append("被问到时的补充：「%s」" % _clip(backup, 120))
    if extra:
        lines.append("强调：%s" % extra)
    if next_claim:
        lines.append("过渡：下一页说「%s」。" % _clip(next_claim, 42))
    else:
        lines.append("收束：停在这页，把时间留给提问。")
    return "\n".join(lines)


# -------------------------------------------------------------- planning ----
CONTRIB_CUES = ("we describe", "we report", "we present", "we introduce", "we propose",
                "we develop", "here we", "本文提出", "本文报道", "我们提出", "我们报道")


def build(scan, registry, labels):
    """The deck plan: slides, evidence map, uncertainty, change record."""
    limits = constraints(scan, scan.get("task"))
    raw_blocks = [b for b in scan.get("blocks") or [] if b.get("kind") != "heading"]
    headings = [b["text"] for b in scan.get("blocks") or [] if b.get("kind") == "heading"]

    # Caption blocks feed the registry, never the narrative: a caption fragment
    # ("(B) Elimination rate ...") pasted in as a bullet is how a figure legend
    # ends up masquerading as a result.
    body_blocks = []
    for block in raw_blocks:
        text = (block.get("text") or "").strip()
        if figs_mod.CAPTION.match(text) and len(text) < 900:
            continue
        body_blocks.append(block)

    pool = []
    for block in body_blocks:
        for sentence in claims_mod.sentences(block["text"]):
            if len(sentence) < 20 or claims_mod.is_signpost(sentence):
                continue
            pool.append({"text": sentence, "locator": block.get("locator", ""),
                         "path": block.get("path", ""), "section": block.get("section", ""),
                         "priority": _section_priority(block.get("section")),
                         "kind": block.get("kind", "")})
    for index, item in enumerate(pool):
        item["index"] = index
    deduped = _dedupe(pool)

    uncertainty, changes = [], []

    # The abstract is a summary of the body: when the body is there, building the
    # talk from the abstract produces a deck that repeats itself and cites a
    # section that has no figure of its own.  Keep the abstract only as a
    # fallback for inputs that are nothing but an abstract.
    body_only = [item for item in deduped if item.get("priority", 2) >= 2]
    if len(body_only) >= 9 and len(body_only) < len(deduped):
        # Drop an abstract restatement only when the body says the same kind of
        # thing.  If the question is stated once, in the abstract, dropping it
        # would leave a deck that never says what it is answering.
        body_roles = {_role_for(item)[0] for item in body_only}
        keep_abstract = [item for item in deduped
                         if item.get("priority", 2) < 2
                         and _role_for(item)[0] not in body_roles
                         and _role_for(item)[0]]
        deduped = body_only + keep_abstract
        deduped.sort(key=lambda it: it.get("index", 0))
        changes.append({"slide": "-", "action": "abstract_excluded",
                        "detail": "正文已覆盖同类主张，摘要中的重复表述不再单独上页"
                                  "（正文未出现的角色仍保留）",
                        "text": "%d 句" % (len(body_only) + len(keep_abstract))})

    document_title = _document_title(scan, headings, deduped)

    buckets = {role: [] for role in ROLE_PAGES}
    for index, item in enumerate(deduped):
        role, weight = _role_for(item)
        if not role:
            continue
        item["score"] = weight
        item["index"] = index
        buckets[role].append(item)
    for bucket in buckets.values():
        bucket.sort(key=lambda it: (-it["score"], it["index"]))
    results = sorted(buckets["result"], key=lambda it: it["index"])

    if not deduped:
        uncertainty.append({"kind": "no_material",
                            "detail": "输入中没有可读的正文段落，页面只能放骨架。",
                            "handling": "标题页仍生成，其余页留待补材料。"})
    if not registry["entries"]:
        uncertainty.append({"kind": "no_figure_captions",
                            "detail": "材料中没有 Figure/Table 编号图注，页面不挂图号徽标。",
                            "handling": "只在有图注时引用图号，避免引用不存在的图。"})

    slides, evidence = [], []
    used_figures = set()

    # ---- 1. title
    slides.append({"layout": "title", "role": "title", "title": document_title,
                   "subtitle": _subtitle(scan, deduped, document_title),
                   "meta": "%s · %d 分钟 · 约 %d 页" % (limits["audience"],
                                                       limits["minutes"], limits["target"]),
                   "notes": build_notes("", _title_locator(scan),
                                        results[0]["text"] if results else "",
                                        "开场只说三件事：要解决的问题、用什么办法、结论是什么。")})
    evidence.append({"slide": 1, "role": "title", "claim": document_title,
                     "claim_source": _first_source(deduped),
                     "bullets": [], "figures": [], "notes_basis": "材料标题"})

    # ---- 2. question
    ask = buckets["question"] or [it for it in deduped if it["text"].strip().endswith("?")]
    if ask:
        chosen = ask[:2]
        slide = {"layout": "content", "role": "question",
                 "title": _question_title(chosen),
                 "bullets": _bullets(chosen, 3), "footer": labels["footer"]}
        # a page that frames the question does not borrow a results figure:
        # citing Figure 2 next to "we asked whether" points the audience at data
        # the page has not introduced
        slide["figure_ref"] = None
        slides.append(slide)
        evidence.append(_evidence(len(slides), "question", chosen, None))

    # ---- 3. approach
    approach = buckets["approach"][:3]
    if approach:
        slide = {"layout": "content", "role": "approach",
                 "title": _approach_title(approach[0]),
                 "bullets": _bullets(approach, 3), "footer": labels["footer"]}
        slide["figure_ref"] = _assign_figure(slide, registry, used_figures, "design")
        slides.append(slide)
        evidence.append(_evidence(len(slides), "approach", approach,
                                  slide.get("figure_ref")))

    # ---- 4. evidence
    per_slide = 2 if len(results) <= 4 else 3
    for cluster in _cluster(results, per_slide):
        head = cluster[0]
        numbers = claims_mod.numbers_in(head["text"])
        slide = {"layout": "content", "role": "result",
                 "title": _claim_title(head),
                 "bullets": _bullets(cluster, 3), "footer": labels["footer"]}
        slide["figure_ref"] = _assign_figure(slide, registry, used_figures, "result")
        # A single sentence with no figure of its own is a detail, not a page: it
        # joins the previous evidence page as one more bullet.  Two thin pages
        # cost the talk a minute each and say less than one full page.
        if len(cluster) == 1 and not slide["figure_ref"] and slides and \
                slides[-1].get("role") == "result" and len(slides[-1].get("bullets") or []) < 4:
            slides[-1]["bullets"].extend(slide["bullets"])
            changes.append({"slide": "-", "action": "page_merged",
                            "detail": "单句证据页并入前一页作为补充要点",
                            "text": head["text"]})
            continue
        notable = [n for n in numbers
                   if n.get("unit") or "." in n.get("value", "")
                   or (n.get("value", "").lstrip("-").isdigit()
                       and len(n.get("value", "")) >= 3)]
        if notable:
            slide["emphasis_extra"] = "页面上的 %s 直接来自 %s，不要四舍五入或换单位。" % (
                "、".join(n["text"] for n in notable[:2]), head["locator"] or "材料")
        slides.append(slide)
        evidence.append(_evidence(len(slides), "result", cluster, slide.get("figure_ref")))

    # ---- 5. data page, only when a table carries numbers the prose does not
    table_slide = _table_slide(scan, registry, labels)
    if table_slide:
        evidence.append(table_slide.pop("_evidence"))
        evidence[-1]["slide"] = len(slides) + 1
        slides.append(table_slide)

    # ---- 6. limitations
    limit_items = _limitations(buckets, body_blocks)
    if limit_items:
        slides.append({"layout": "content", "role": "limitation",
                       "title": _limit_title(limit_items[0]),
                       "bullets": _bullets(limit_items, 3), "footer": labels["footer"]})
        evidence.append(_evidence(len(slides), "limitation", limit_items, None))

    # ---- 7. conclusion
    contrib_cues = CONTRIB_CUES
    seen_titles = {_title_key(slide.get("title")) for slide in slides if slide.get("title")}
    conclusion = [c for c in buckets["conclusion"]
                  if _title_key(claims_mod.claim_title(c["text"], 86, 16)) not in seen_titles][:2]
    if not conclusion:
        # the paper's own contribution sentence ("We describe a ... sensor") says
        # what the talk is for; better than reprinting the last result page
        contrib = [it for it in deduped
                   if any(cue in it["text"].lower() for cue in contrib_cues)
                   and _title_key(claims_mod.claim_title(it["text"], 86, 16)) not in seen_titles]
        conclusion = contrib[:1]
    if not conclusion:
        fallback = [r for r in results
                    if _title_key(claims_mod.claim_title(r["text"], 86, 16)) not in seen_titles]
        conclusion = fallback[:1]
    if not conclusion:
        uncertainty.append({"kind": "no_distinct_conclusion",
                            "detail": "材料的结论句与前文证据页同句，未另立结论页。",
                            "handling": "结论由最后一页证据承担，避免同一句话讲两遍。"})
    if conclusion:
        slides.append({"layout": "statement", "role": "conclusion",
                       "title": claims_mod.claim_title(conclusion[0]["text"], 86, 16),
                       "bullets": _bullets(conclusion[:1], 1), "footer": labels["footer"]})
        evidence.append(_evidence(len(slides), "conclusion", conclusion, None))

    if len(slides) > limits["max_slides"]:
        # keep the opening pages and the closing pages: a talk that loses its
        # conclusion to a page cap has lost the reason for giving it
        head_count = max(4, limits["max_slides"] - 2)
        for item in slides[head_count:-2]:
            changes.append({"slide": "-", "action": "page_dropped",
                            "detail": "超过页数上限 %d，合并证据页" % limits["max_slides"],
                            "text": item.get("title") or ""})
        slides = slides[:head_count] + slides[-2:]

    for index, slide in enumerate(slides):
        if index < len(evidence):
            locator = (evidence[index].get("claim_source") or {}).get("locator")
            if locator:
                slide["claim_locator"] = locator

    block_ctx = {}
    for block in body_blocks:
        block_ctx[(block.get("path", ""), block.get("locator", ""))] = \
            claims_mod.sentences(block["text"])
    slides = _fit_all(slides, changes, block_ctx)
    return {"slides": slides, "evidence": evidence, "uncertainty": uncertainty,
            "changes": changes, "limits": limits, "registry": registry,
            "document_title": document_title}


PROCEDURAL = ("prepared", "synthesized", "synthesised", "fabricated", "deposited",
              "measured", "recorded", "collected", "cultured", "treated", "stained",
              "dissolved", "annealed", "washed", "dried", "centrifuged", "incubated",
              "assembled", "mounted", "calibrated", "制备", "合成", "沉积", "测量",
              "培养", "处理", "清洗", "干燥")


def _role_for(item):
    """Section prior on top of the sentence cues.

    A protocol sentence ("spines were counted at day 0 and day 7") contains
    numbers, so the cue reader calls it a result.  It is a method: the deck must
    not present the counting procedure as a finding.
    """
    role, weight = claims_mod.primary_role(item["text"])
    section = (item.get("section") or "").lower()
    low = item["text"].lower()
    methods_section = any(key in section for key in ("method", "experimental",
                                                     "protocol", "材料与方法", "方法", "实验"))
    result_section = any(key in section for key in ("result", "finding", "discussion",
                                                    "conclusion", "结果", "讨论", "结论"))
    if role == "result" and methods_section:
        return "approach", weight
    if role == "result" and not result_section:
        comparative = any(token in low for token in claims_mod.COMPARATIVE)
        if not comparative:
            return "approach", weight
    if not role and methods_section and (
            claims_mod.NUMBER.search(item["text"])
            or any(verb in low for verb in PROCEDURAL)):
        # A sentence in Methods that names a quantity or a bench action is the
        # method, even without a cue phrase: "We prepared Co-Ni foam by
        # electrodeposition at 25 mA/cm2 for 600 s" is the approach page.
        return "approach", 1.0
    return role, weight


def _title_locator(scan):
    for block in scan.get("blocks") or []:
        if block.get("kind") == "heading":
            return block.get("locator") or ""
    return ""


def _first_quote(pool):
    return pool[0]["text"] if pool else ""


def _first_locator(pool):
    return pool[0]["locator"] if pool else ""


def _first_source(pool):
    if not pool:
        return {}
    return {"locator": pool[0]["locator"], "quote": pool[0]["text"], "match": "exact"}


def _document_title(scan, headings, pool):
    for block in scan.get("blocks") or []:
        if block.get("kind") == "heading":
            text = block["text"].strip("# ").strip()
            if text.lower() in SECTION_NAMES:
                continue
            if 12 <= len(text) <= 140:
                return text
    # No headings (typical of a PDF): the first line of the first block is the
    # title -- never the file name, which says "case" and tells the audience
    # nothing.
    for block in scan.get("blocks") or []:
        first = (block.get("text") or "").splitlines()[0].strip() if block.get("text") else ""
        if 12 <= len(first) <= 140:
            return first
    for line in (scan.get("task") or "").splitlines():
        line = line.strip("# ").strip()
        if 12 <= len(line) <= 140 and not line.lower().startswith(("case", "task")):
            return line
    return os.path.splitext(os.path.basename((scan.get("files") or ["case"])[0]))[0]


SECTION_NAMES = {"abstract", "introduction", "background", "methods", "method",
                 "materials and methods", "results", "discussion", "conclusion",
                 "conclusions", "references", "acknowledgements", "figure captions",
                 "摘要", "引言", "方法", "结果", "讨论", "结论", "参考文献", "致谢"}


def _subtitle(scan, pool, document_title=""):
    """One line under the title saying what this talk is.

    Never the paper's title again, and never the word "Introduction": a subtitle
    that repeats the title or names a section wastes the only line that could
    tell the audience what kind of session this is.
    """
    for block in scan.get("blocks") or []:
        if block.get("kind") != "heading":
            continue
        text = block["text"].strip("# ").strip()
        if not text or text == document_title:
            continue
        if text.strip().lower() in SECTION_NAMES:
            continue
        if 10 <= len(text) <= 90:
            return text
    files = ", ".join(os.path.basename(f) for f in (scan.get("files") or [])[:3])
    return ("组会汇报 · 材料：%s" % files) if files else "论文汇报"


def _claim_title(item):
    return claims_mod.claim_title(item["text"]) or item["text"][:60]


GAP_MARKERS = ("unknown", "unclear", "not been tested", "has not been", "whether",
               "remains to be", "open question", "未知", "尚不清楚", "是否存在")


def _question_title(items):
    """The page about the problem should be titled by the gap, not the backdrop.

    "Synaptic pruning shapes circuits" is context; "how pruning is restrained is
    unknown" is the question the talk answers.  Both are in the same bucket, so
    the title prefers a sentence that names the gap.
    """
    for item in items:
        if any(marker in item["text"].lower() for marker in GAP_MARKERS):
            title = claims_mod.claim_title(item["text"])
            if title:
                return title
    return _claim_title(items[0])


def _approach_title(item):
    """A method page may be named by what was done."""
    text = claims_mod.strip_lead_in(item["text"])
    text = re.sub(r"\s+", " ", text).strip(" .;,")
    return claims_mod.claim_title(text) or text[:60]


def _limit_title(item):
    return claims_mod.claim_title(item["text"], 74, 13) or "局限与未解问题"


def _bullets(items, bullets_max=3, sizes=None):
    """Bullets for one page, with repeated openings collapsed.

    Two "We used conditional P2ry12 knockout mice ..." lines are one method
    described twice; the second only earns a bullet when it adds something after
    the shared opening, and then it is the remainder that is kept.
    """
    out = []
    for item in items[:bullets_max]:
        text = _bullet_text(item["text"])
        if any(_same_opening(text, other["text"]) for other in out):
            continue
        out.append({"text": text, "level": 0,
                    "source": {"locator": item.get("locator", ""),
                               "quote": item["text"], "match": "exact"}})
    return out


def _title_key(text):
    """Comparable form of a claim: no markup, no punctuation, no case."""
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", str(text or "").lower())[:60]


def _repeats(text, title):
    """True when one of the two is just the other with a tail cut off."""
    a, b = _title_key(text), _title_key(title)
    if not a or not b:
        return False
    short, long_ = (a, b) if len(a) <= len(b) else (b, a)
    if len(short) < 18:
        return False
    return long_.startswith(short) or short.startswith(long_)


def _same_opening(a, b, span=38):
    return a[:span].lower() == b[:span].lower()


def _bullet_text(sentence):
    """A bullet is a speakable phrase; the full sentence stays in the evidence map."""
    text = claims_mod.strip_lead_in(sentence)
    text = re.sub(r"\s+", " ", text).strip(" .;,")
    if text[:1].islower() and str(sentence or "")[:1].isupper():
        text = text[:1].upper() + text[1:]
    if len(text) <= 116:
        return text
    parts = re.split(r"\s*(?:,|;|，|；|\bwhich\b|\bwhile\b|\bwhereas\b)\s*", text)
    out = parts[0]
    if len(out) < 40 and len(parts) > 1:
        out = out + ", " + parts[1]
    return out.strip(" .;,") or text[:116]


def _limitations(buckets, body_blocks):
    """Sentences that state a limit: flagged ones first, then hedged ones from
    the discussion -- a limit is often written as "the window may itself ..."."""
    chosen = list(buckets["limitation"][:3])
    if len(chosen) >= 2:
        return chosen
    hedges = (" may ", " might ", " cannot ", " unclear ", " possible ", "有限", "可能")
    for block in body_blocks:
        section = (block.get("section") or "").lower()
        if not any(key in section for key in ("discussion", "conclusion", "limitation",
                                             "讨论", "结论")):
            continue
        for sentence in claims_mod.sentences(block["text"]):
            low = " %s " % sentence.lower()
            if not any(hedge in low for hedge in hedges):
                continue
            # a hedged claim ("X may contribute") is not a limit of the study;
            # only sentences that hedge the *study* belong on this page
            if claims_mod.primary_role(sentence)[0] in ("conclusion", "result"):
                continue
            if any(_jaccard(set(_tokens(sentence)), set(_tokens(o["text"]))) > 0.7
                   for o in chosen):
                continue
            chosen.append({"text": sentence, "locator": block.get("locator", ""),
                           "path": block.get("path", ""),
                           "section": block.get("section", ""),
                           "score": 1.0, "index": 999})
            if len(chosen) >= 3:
                return chosen
    return chosen


def _cluster(results, size):
    out, current = [], []
    for item in results:
        current.append(item)
        if len(current) >= size:
            out.append(current)
            current = []
    if current:
        out.append(current)
    return out


def _assign_figure(slide, registry, used, prefer):
    """The figure whose caption is about this page, among the unused ones.

    The page title is weighted twice: a page's figure should illustrate the
    claim in its title, and a bullet that merely mentions a molecule should not
    be able to drag in a figure the title has nothing to do with.
    """
    head = set(_tokens(slide.get("title") or ""))
    rest = set(_tokens(" ".join(b["text"] for b in slide.get("bullets") or [])))
    if not head and not rest:
        return None
    best, best_score = None, 0.0
    for entry in registry["entries"]:
        if entry["id"] in used or entry["kind"] != "figure":
            continue
        caption = set(_tokens(entry.get("caption") or ""))
        if not caption:
            continue
        score = (2.0 * len(head & caption) + len(rest & caption)) / (2.0 * len(caption))
        if entry.get("images"):
            score += 0.06
        designish = any(word in (entry.get("caption") or "").lower()
                        for word in ("design", "schematic", "timeline", "workflow",
                                     "overview", "实验设计", "流程"))
        if prefer == "design" and designish:
            score += 0.30
        if prefer == "result" and designish:
            score -= 0.20
        if score > best_score:
            best, best_score = entry, score
    if best and best_score >= 0.22:
        used.add(best["id"])
        return best
    return None


def _evidence(index, role, items, figure):
    figures = []
    if figure:
        figures.append({"id": figure["id"], "caption": figure.get("caption", ""),
                        "locator": figure.get("locator", ""),
                        "image": (figure.get("images") or [None])[0]})
    head = items[0] if items else {}
    return {"slide": index, "role": role,
            "claim": head.get("text", ""),
            "claim_source": {"locator": head.get("locator", ""),
                             "quote": head.get("text", ""), "match": "exact"},
            "bullets": [{"text": _bullet_text(it["text"]),
                         "locator": it.get("locator", ""), "quote": it["text"]}
                        for it in items],
            "figures": figures,
            "notes_basis": "原句在 quote；页面只留主张，限定条件留在本表"}


def _numeric_column(table):
    """The measurement column: numeric in every row, and not a running index."""
    columns = []
    for index in range(len(table["header"])):
        values, ok = [], True
        for row in table["rows"]:
            cell = str(row[index]).replace(",", "").strip()
            if not re.match(r"^-?\d+(?:\.\d+)?$", cell):
                ok = False
                break
            values.append(float(cell))
        if ok and values:
            columns.append({"index": index, "values": values})
    if columns and columns[0]["index"] == 0:
        values = columns[0]["values"]
        if len(values) > 2 and all(values[i] < values[i + 1] for i in range(len(values) - 1)):
            columns = columns[1:]
    return columns


def _table_slide(scan, registry, labels):
    tables = scan.get("tables") or []
    if not tables:
        return None
    table = max(tables, key=lambda t: len(t["rows"]))
    if not table["rows"]:
        return None
    numeric = _numeric_column(table)
    if not numeric:
        return None
    measure = numeric[0]
    label_index = 0 if measure["index"] != 0 else 1
    if label_index >= len(table["header"]):
        return None
    rows = [[table["header"][label_index], table["header"][measure["index"]]]]
    for row in table["rows"][:8]:
        rows.append([str(row[label_index]), str(row[measure["index"]])])
    caption = next((e["id"] for e in registry["entries"] if e["kind"] == "table"), "")
    table_caption = next((e for e in registry["entries"] if e["kind"] == "table"), None)
    if table_caption and table_caption.get("caption"):
        title = claims_mod.claim_title(table_caption["caption"], 78, 14)
    else:
        title = "%s（%s 逐行数值）" % (table["header"][measure["index"]],
                                      os.path.splitext(table["name"])[0])
    slide = {"layout": "content", "role": "data", "title": title,
             "table": rows, "table_size": 12.0, "footer": labels["footer"]}
    if caption:
        slide["badge"] = caption
    slide["notes_override"] = (
        "依据：%s（%d 行数据，逐格搬入，未做换算或取整）。\n"
        "强调：若被问到取整，说明表内是原始值；完整表在该文件的全部行。"
        % (table["path"], len(rows) - 1))
    slide["_evidence"] = {
        "slide": 0, "role": "data", "claim": slide["title"],
        "claim_source": {"locator": table["path"],
                         "quote": table.get("raw_header") or " | ".join(table["header"]),
                         "match": "exact"},
        "bullets": [], "figures": ([{"id": caption, "caption": caption,
                                     "locator": table["path"], "image": None}]
                                   if caption else []),
        "notes_basis": "数值逐格搬自 %s，未做换算或取整" % table["path"]}
    return slide


# ------------------------------------------------------------- fit pass ----
def _fit_all(slides, changes, block_ctx=None):
    for index, slide in enumerate(slides, 1):
        layout = slide["layout"]
        # A figure column is only reserved when a bitmap will actually sit in it.
        # Citing a figure we could not extract belongs in the badge and the
        # evidence map, not in an empty half-page.
        has_image = bool((slide.get("figure_ref") or {}).get("images"))
        geo = tmpl.geometry(layout, with_figure=has_image)

        if slide.get("title"):
            numbers = claims_mod.numbers_in(slide["title"])
            display_sizes = [tmpl.TYPE["h1"], 36, 32, 28]
            size, text, trimmed = fit_title(
                slide["title"], geo["title"], numbers,
                sizes=display_sizes if layout in ("title", "section") else None,
                allow_trim=(layout not in ("title", "section")))
            slide["title"] = text
            slide["title_size"] = size
            if trimmed:
                changes.append({"slide": index, "action": "title_shortened",
                                "detail": "标题超出标题栏，按从句边界截短（原句见证据表）",
                                "from": trimmed, "to": text})

        if slide.get("title") and slide.get("bullets"):
            # a bullet that only re-says the title is not evidence, it is the
            # same sentence twice on one page
            # On a question page the title *is* the question, so the bullet that
            # repeats it adds nothing.  On a content page the title is a shortened
            # claim and the bullet is the full sentence -- dropping it would take
            # the numbers and conditions off the page, so it stays unless the
            # title already carries everything.
            tkey = len(_title_key(slide["title"]))
            keep = [b for b in slide["bullets"]
                    if not _repeats(b["text"], slide["title"])
                    or (slide.get("role") != "question"
                        and len(_title_key(b["text"])) > tkey + 8)]
            if len(keep) != len(slide["bullets"]):
                changes.append({"slide": index, "action": "bullet_repeats_title",
                                "detail": "要点与标题同句，已移到证据表",
                                "text": slide["bullets"][0]["text"]})
                slide["bullets"] = keep

        if slide.get("table") is None and slide.get("bullets"):
            box = geo.get("body")
            items = [{"text": b["text"], "level": b.get("level", 0), "indent_pt": 0.0}
                     for b in slide["bullets"]]
            kept, dropped, _need = fit_bullets(items, box)
            for kept_item, original in zip(kept, slide["bullets"]):
                original["size"] = kept_item["size"]
            if dropped:
                slide["bullets"] = slide["bullets"][:len(kept)]
                for item in dropped:
                    changes.append({"slide": index, "action": "bullet_dropped",
                                    "detail": "为放进版面去掉末尾要点；原文仍在证据表",
                                    "text": item["text"]})
            if kept and kept[0]["size"] < tmpl.TYPE["body"]:
                changes.append({"slide": index, "action": "font_reduced",
                                "detail": "正文由 %g pt 降到 %g pt，仍在可读下限 %g pt 之上"
                                          % (tmpl.TYPE["body"], kept[0]["size"],
                                             tmpl.TYPE["body_min"])})

        if slide.get("table"):
            rows = len(slide["table"])
            room = max(4, int((geo["body"]["h"] - 0.30) / 0.32))
            if rows > room:
                slide["table"] = slide["table"][:room]
                changes.append({"slide": index, "action": "table_truncated",
                                "detail": "表格按可用高度截为 %d 行，完整数据见源文件" % room})

        next_claim = slides[index]["title"] if index < len(slides) else ""
        if slide.get("notes_override"):
            slide["notes"] = slide["notes_override"]
        elif slide.get("notes"):
            pass            # the title page wrote its own note before the fit pass
        else:
            slide["notes"] = build_notes(_note_tail(slide), _note_locator(slide),
                                         next_claim, slide.get("emphasis_extra"),
                                         _note_backup(slide, block_ctx or {}))
        slide.pop("emphasis_extra", None)
    return slides


def _note_tail(slide):
    """What the bullet cut from its source sentence, given back to the speaker."""
    for bullet in slide.get("bullets") or []:
        quote = (bullet.get("source") or {}).get("quote") or ""
        text = bullet.get("text") or ""
        if text and quote.lower().startswith(text.lower()) and \
                len(quote) > len(text) + 8:
            return quote[len(text):].strip(" ,;.，；。")
    return ""


def _note_backup(slide, block_ctx):
    """A sentence from the same paragraph that no slide uses: the answer to the
    question the page invites."""
    source = (slide.get("bullets") or [{}])[0].get("source") or {}
    sentences = block_ctx.get((source.get("path", ""), source.get("locator", ""))) or []
    used = " ".join(b.get("text", "") for b in slide.get("bullets") or []).lower()
    for sentence in sentences:
        if len(sentence) < 40:
            continue
        if sentence.lower()[:34] in used:
            continue
        if sentence.lower() in used:
            continue
        return sentence
    return ""


def _note_locator(slide):
    """The page's own claim locator, not whatever bullet survived the fit pass."""
    if slide.get("claim_locator"):
        return slide["claim_locator"]
    for bullet in slide.get("bullets") or []:
        source = bullet.get("source") or {}
        if source.get("locator"):
            return source["locator"]
    return ""


# ------------------------------------------------------- starting-deck plan ----
LIMIT_CUES = ("limit", "limitation", "caveat", "future work", "not tested",
              "局限", "限制", "不足", "未来", "尚未")


def from_outline(scan, labels):
    """Plan a deck whose material is an existing deck, not a paper.

    Template-adaptation cases often hand over the starting deck itself.  The
    content is then already page-shaped: the job is to keep every page's claim
    and figure while re-laying it out in the target template.  So the outline is
    adopted page by page, roles are assigned by position (opening, question,
    approach, evidence, limitation, close), and each page keeps a locator back to
    the slide it came from -- "deck#slide5" is a citation a reviewer can open.
    """
    outline = scan.get("deck_outline") or {}
    entries = outline.get("slides") or []
    limits = constraints(scan, scan.get("task"))
    slides, evidence, changes = [], [], []
    if not entries:
        return {"slides": [], "evidence": [], "uncertainty": [], "changes": [],
                "limits": limits, "registry": {}, "document_title": ""}

    total = len(entries)
    for position, entry in enumerate(entries, 1):
        if position == 1:
            role = "title"
        elif position == 2:
            role = "question"
        elif position == 3:
            role = "approach"
        elif position == total:
            role = "conclusion"
        elif position == total - 1 and any(
                cue in (entry.get("title") or "").lower()
                or any(cue in line.lower() for line in entry.get("bullets") or [])
                for cue in LIMIT_CUES):
            role = "limitation"
        else:
            role = "evidence"

        title = (entry.get("title") or "").strip() or "（第 %d 页未写标题）" % position
        locator = "deck#slide%d" % position
        bullets = []
        for line in (entry.get("bullets") or [])[:4]:
            text = _bullet_text(line) if len(line) > 90 else line
            bullets.append({"text": text, "size": tmpl.TYPE["body"], "level": 0,
                            "source": {"locator": locator, "quote": line, "path": "deck"}})
        figure = None
        if entry.get("image"):
            figure = {"id": "Figure %d" % position, "kind": "figure", "caption": "",
                      "locator": locator, "images": [entry["image"]]}
        slide = {"layout": ("title" if role == "title" else
                            ("statement" if role == "conclusion" else "content")),
                 "role": role, "title": title, "bullets": bullets,
                 "figure_ref": figure, "caption": "", "footer": labels.get("footer", ""),
                 "claim_locator": locator,
                 "notes": entry.get("notes") or
                          build_notes("", locator,
                                      entries[position]["title"] if position < total else "")}
        slides.append(slide)
        evidence.append({"slide": position, "role": role, "claim": title,
                         "claim_source": {"locator": locator, "quote": title,
                                          "match": "deck"},
                         "bullets": [{"text": b["text"], "locator": locator,
                                      "quote": (b.get("source") or {}).get("quote", "")}
                                     for b in bullets],
                         "figures": ([{"id": figure["id"], "caption": "", "locator": locator,
                                       "image": figure["images"][0]}] if figure else []),
                         "notes_basis": "起始 deck 的既有文字；未回原文核对"})
        changes.append({"slide": position, "action": "carried_from_deck",
                        "detail": "沿用起始 deck 第 %d 页的主张与要点，只重排版式" % position,
                        "text": title[:60]})

    uncertainty = [{"kind": "source_is_deck",
                    "detail": "输入没有论文正文，内容取自起始 deck（%s）；"
                              "未逐句回原文核对，页码引用以 deck#slideN 记录"
                              % outline.get("path", "")}]
    return {"slides": slides, "evidence": evidence, "uncertainty": uncertainty,
            "changes": changes, "limits": limits, "registry": {},
            "document_title": slides[0]["title"] if slides else ""}
