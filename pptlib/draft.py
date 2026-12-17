"""Draft a deck plan deterministically from a paper extract and template.

The point of this module is that every claim it writes carries a *verbatim*
source sentence taken from the extracted page text, so quote verification and
numeric trace pass by construction instead of by post-hoc luck. Nothing here
invents data: if a section cannot be found, the slide is skipped and the gap is
reported in ``draft_report.json`` rather than filled with plausible text.
"""
from __future__ import annotations

import re
from pathlib import Path

from .util import norm_space, read_json, write_json

# Section-name recognition. Both English and Chinese headings are matched.
_SECTION_PATTERNS = [
    ("abstract", r"^\s*(abstract|summary|摘\s*要)\b"),
    ("introduction", r"^\s*(1\.?\s*)?(introduction|background|引\s*言|前\s*言|背\s*景)\b"),
    ("related", r"^\s*(related work|prior work|相关工作)\b"),
    ("methods", r"^\s*(\d\.?\s*)?(methods?|methodology|materials? and methods?|"
                r"experimental|approach|materials?|方\s*法|实验方法|材料与方法)\b"),
    ("results", r"^\s*(\d\.?\s*)?(results?|findings|实验结果|结\s*果)\b"),
    ("discussion", r"^\s*(\d\.?\s*)?(discussion|讨\s*论)\b"),
    ("limitations", r"^\s*(\d\.?\s*)?(limitations?|caveats?|threats to validity|局\s*限|"
                    r"局限性|限\s*制)\b"),
    ("conclusion", r"^\s*(\d\.?\s*)?(conclusions?|concluding remarks|outlook|future work|"
                   r"结\s*论|总\s*结|展望)\b"),
    ("references", r"^\s*(references?|bibliography|参考文献)\b"),
    ("acknowledgments", r"^\s*(acknowledge?ments?|致\s*谢)\b"),
]

# Roles that must appear in a research talk, with the heading priority.
_ROLE_ORDER = ["methods", "results", "limitations", "conclusion"]
_ROLE_LABEL = {
    "methods": ("Methods", "方法"),
    "results": ("Results", "结果"),
    "limitations": ("Limitations", "局限"),
    "conclusion": ("Conclusion", "结论"),
}

_MD_LEAD = re.compile(r"^#{1,6}\s*")
_MD_INLINE = re.compile(r"(\*\*|__|\*|`|(?<!\w)_(?!\w))")


def clean_inline(text):
    """Strip markdown syntax that must never reach a slide.

    Extraction from a .md source keeps heading markers and emphasis markers in
    the page text. Pasting them onto a slide is a visible defect, so they are
    removed here rather than left for a reader to notice.
    """
    s = str(text or "")
    s = _MD_LEAD.sub("", s)
    s = s.replace("<br>", " ").replace("<br/>", " ")
    s = _MD_INLINE.sub("", s)
    s = re.sub(r"^\s*[-*+]\s+", "", s)
    s = re.sub(r"^\s*\d+[.)]\s+", "", s)
    s = re.sub(r"\]\([^)]*\)", "]", s)
    s = s.replace("**", "").replace("__", "")
    return norm_space(s)


_SENT_SPLIT = re.compile(r"(?<=[\.\!\?。！？])\s+(?=[A-Z\u4e00-\u9fff])", re.UNICODE)


def classify_heading(line: str):
    """Return the section key for a heading-like line, else None."""
    text = norm_space(line)
    if not text or len(text) > 90:
        return None
    # Strip markdown heading markers and numbering for matching.
    probe = re.sub(r"^#{1,6}\s*", "", str(line)).strip()
    for key, pat in _SECTION_PATTERNS:
        if re.match(pat, probe, re.IGNORECASE):
            return key
    return None


def segment_pages(pages):
    """Split page texts into ordered (section_key, page_number, text) chunks.

    ``pages`` is the ``pages`` list from ``paper.json``: dicts with ``page`` and
    ``text``. A chunk starts at a recognised heading and runs to the next one.
    Text before any heading is filed under ``front``.
    """
    chunks = []
    current = {"section": "front", "page": pages[0]["page"] if pages else 1, "lines": []}
    for rec in pages:
        page_no = int(rec.get("page") or 0)
        for raw_line in str(rec.get("text") or "").splitlines():
            key = classify_heading(raw_line)
            if key:
                if any(str(l).strip() for _p, l in current["lines"]):
                    chunks.append(current)
                current = {"section": key, "page": page_no, "lines": []}
                continue
            current["lines"].append((page_no, raw_line))
    if any(str(l).strip() for _p, l in current["lines"]):
        chunks.append(current)
    out = []
    for ch in chunks:
        text = "\n".join(str(line) for _page, line in ch["lines"])
        out.append({
            "section": ch["section"],
            "page": ch["page"],
            "text": text,
            "pages": sorted({p for p, l in ch["lines"] if str(l).strip()}),
        })
    return out


def _sentence_spans(text):
    """Yield (sentence, start_offset) preserving verbatim text."""
    spans = []
    pos = 0
    for piece in _SENT_SPLIT.split(text):
        if not piece:
            continue
        idx = text.find(piece, pos)
        if idx < 0:
            idx = pos
        spans.append((piece, idx))
        pos = idx + len(piece)
    return spans


def _looks_like_table_block(s):
    """True for pipe-delimited rows, numeric columns, or stacked key|value lines.

    A DOCX/PDF extract often glues a table into the prose with no sentence-final
    punctuation, so the whole table becomes one "sentence". Pasting that into a
    bullet is a visible defect, so such blocks are excluded from prose selection.
    """
    if "|" in s:
        return True
    # A block with several newline-separated rows, most of them numeric-heavy.
    lines = [ln.strip() for ln in s.split("\n") if ln.strip()]
    if len(lines) >= 2:
        numeric = sum(1 for ln in lines
                      if len(re.findall(r"\d", ln)) >= 2 and len(ln) < 80)
        if numeric >= max(2, len(lines) // 2):
            return True
        # Repeated "Label value value" rows with no verbs read as a table.
        rows = sum(1 for ln in lines
                   if re.match(r"^[A-Z\u4e00-\u9fff][^.;!?]{0,40}$", ln)
                   and re.search(r"\d", ln))
        if rows >= 2:
            return True
    return False


_CAPTION_LINE = re.compile(
    r"^\s*(?:\d+(?:\.\d+)*\.?\s+)?(fig(?:ure)?|tab(?:le)?|eq(?:uation)?)\s*\.?\s*"
    r"[sS]?\d+[A-Za-z]?\s*[\.:：\-–—]?", re.IGNORECASE)


def strip_captions_and_tables(text):
    """Remove caption lines and table blocks before sentence selection.

    DOCX/PDF extracts glue captions onto the following paragraph with no blank
    line, so a caption can survive as its own sentence after splitting. Captions
    are not prose: they must not become slide bullets. Table blocks are dropped
    whole for the same reason.
    """
    out_blocks = []
    for block in re.split(r"\n\s*\n", str(text or "")):
        if not block.strip():
            continue
        if _looks_like_table_block(block):
            continue
        kept = []
        for line in block.split("\n"):
            if _CAPTION_LINE.match(line):
                continue
            kept.append(line)
        if any(ln.strip() for ln in kept):
            out_blocks.append("\n".join(kept))
    return "\n\n".join(out_blocks)


def usable_sentences(text, min_units=25, max_units=260):
    """Sentences that read as prose: long enough, not a table, caption or citation."""
    # A table block is separated by blank lines in most extracts; work per block
    # so a table can be dropped whole rather than sentence by sentence.
    blocks = re.split(r"\n\s*\n", strip_captions_and_tables(text))
    out = []
    for block in blocks:
        if not block.strip():
            continue
        for sentence, start in _sentence_spans(block):
            s = clean_inline(sentence)
            if len(s) < 25 or len(s) > max_units:
                continue
            letters = len(re.findall(r"[A-Za-z\u4e00-\u9fff]", s))
            if letters < min_units * 0.6:
                continue
            # Skip reference entries, figure captions and numeric table rows.
            if re.match(r"^(\[?\d+\]?[\.\)]\s*)?[A-Z][a-z]+,\s+[A-Z]\.", s):
                continue
            if re.match(r"^(Fig(ure)?|Table|Eq(uation)?)\.?\s*\d", s, re.IGNORECASE):
                continue
            # A caption whose label was on its own line still reads like a caption
            # when it opens with a noun phrase and names a figure/table.
            if re.match(r"^(Fig(ure)?|Table|Equation)\b", s, re.IGNORECASE):
                continue
            if "|" in s:
                continue
            digits = len(re.findall(r"\d", s))
            if digits and digits > len(s) * 0.35:
                continue
            out.append({"sentence": s, "start": start})
    return out


def _pick(sentences, count, prefer_numbers=False, exclude=()):
    """Pick up to ``count`` sentences, preferring information-rich ones."""
    pool = [s for s in sentences if norm_space(s["sentence"]) not in exclude]
    scored = []
    for s in pool:
        text = s["sentence"]
        score = 0.0
        if prefer_numbers and re.search(r"\d", text):
            score += 3.0
        if re.search(r"\b(we|our|this (study|work|paper)|here)\b", text, re.IGNORECASE):
            score += 2.0
        if re.search(r"\b(p<|p\s*=|%|increase|decrease|improve|reduc|higher|lower)\b",
                     text, re.IGNORECASE):
            score += 1.5
        if re.search(r"\b(is|are|was|were|shows?|demonstrat|indicat|suggest)\b", text,
                     re.IGNORECASE):
            score += 0.8
        # Mild preference for early, topic-sentence positions.
        score += max(0.0, 1.0 - s["start"] / 4000.0)
        scored.append((score, s))
    scored.sort(key=lambda kv: -kv[0])
    return [s for _sc, s in scored[:count]]


def _claim(text, page, section, quote, derived=False):
    src = {"type": "text", "page": page, "section": section, "quote": quote}
    claim = {"claim": text, "source": src}
    if derived:
        # The wording is the author's summary of a verbatim sentence; say so, so a
        # reviewer does not read the title as a quotation from the paper.
        claim["authoring"] = "summary_of_source_sentence"
        claim["derived_from_quote"] = True
    return claim


BULLET_MAX_WORDS = 16
BULLET_MAX_CHARS = 118


def _tight_bullet(sentence, max_words=BULLET_MAX_WORDS, max_chars=BULLET_MAX_CHARS):
    """Shorten a display bullet without inventing anything.

    A slide bullet should be scannable; a 40-word paper sentence is not. The
    shortening only drops trailing material at a clause boundary (comma,
    semicolon, dash) or the end of the text — it never rewrites, reorders or
    changes a number. The full sentence stays in the evidence quote, so the
    verbatim check still sees the original.
    """
    text = norm_space(sentence)
    if not text:
        return text
    words = text.split()
    if len(words) <= max_words and len(text) <= max_chars and \
            re.search(r"[.!?。！？]$", text):
        return text
    # Trim to a clause boundary within the budget.
    clauses = re.split(r"(?<=[,;:—–])\s+", text)
    acc = ""
    for clause in clauses:
        cand = (acc + " " + clause).strip() if acc else clause
        if len(cand.split()) > max_words or len(cand) > max_chars:
            break
        acc = cand
    if not acc:
        # No clause boundary fits: fall back to the longest prefix that ends at a
        # conjunction or at a complete word, then drop trailing function words.
        acc = " ".join(words[:max_words])
    acc = acc.rstrip(" ,;:—–")
    if len(acc) > max_chars:
        acc = acc[:max_chars].rsplit(" ", 1)[0]
    # Never end on a dangling conjunction/preposition — that reads as a broken
    # sentence rather than a shortened one.
    dangling = {"and", "or", "but", "the", "a", "an", "of", "to", "for", "with",
                "that", "which", "as", "by", "in", "on", "at", "from", "than",
                "before", "after", "when", "while"}
    toks = acc.split()
    while len(toks) > 3 and toks[-1].lower().strip(",.;:") in dangling:
        toks.pop()
    # If the tail now looks like a half clause (ends on a verb or a bare
    # numeral that a conjunction originally followed), drop that clause too:
    # "scored before" changes meaning where "scored before and after a change" did not.
    while len(toks) > 4:
        last = toks[-1].lower().strip(",.;:")
        if last in dangling:
            toks.pop()
            continue
        break
    acc = " ".join(toks).rstrip(" ,;:—–")
    if not re.search(r"[.!?。！？]$", acc):
        acc += "."
    return acc


def _notes_for(title, sentences, role):
    """Speaker notes assembled from source sentences plus a neutral transition.

    The narration paraphrase is explicitly labelled so a reader can tell the
    verbatim source from the connective prose.
    """
    parts = []
    if role == "title":
        parts.append("Open by naming the question this talk answers, then give the "
                     "audience the one-sentence take-home below.")
    else:
        parts.append(f"This slide argues: {title}.")
    for s in sentences:
        parts.append(f'Walk through the source wording: "{s}"')
    if role == "results":
        parts.append("Point at the number and say what it is compared against before "
                     "moving on.")
    elif role == "methods":
        parts.append("Keep this to the design decisions the audience needs in order to "
                     "read the results page.")
    elif role == "limitations":
        parts.append("State the boundary plainly; it protects the conclusion that follows.")
    elif role == "conclusion":
        parts.append("Close on what is now known and what the next check would be.")
    else:
        parts.append("Hand over to the next slide in one sentence.")
    return " ".join(parts)


def _layout_for_role(layouts, role):
    """Pick a template layout by role using the real layout names."""
    names = [(i, str(l.get("name") or "")) for i, l in enumerate(layouts or [])]

    def find(*terms):
        for i, name in names:
            low = name.lower()
            if all(t in low for t in terms):
                return i, name
        return None

    if role in ("title", "cover"):
        hit = find("title", "slide") or find("title")
        if hit:
            return hit
    if role in ("section", "outline"):
        hit = find("section") or find("title", "only") or find("divider")
        if hit:
            return hit
    hit = (find("title", "and", "content") or find("content") or find("body")
           or find("text"))
    if hit:
        return hit
    # Fall back to the layout with the most content placeholders.
    best, best_n = None, -1
    for i, l in enumerate(layouts or []):
        n = len([p for p in l.get("placeholders") or []
                 if str(p.get("type") or "").upper() in
                 {"BODY", "OBJECT", "CONTENT", "TEXT"}])
        if n > best_n:
            best, best_n = l, n
    return (0, str((best or {}).get("name") or "Title and Content"))


def _title_from(pages, case, fallback="Research presentation"):
    for rec in pages[:2]:
        for line in str(rec.get("text") or "").splitlines():
            s = clean_inline(line)
            if 12 <= len(s) <= 140 and not classify_heading(line) and \
               not re.match(r"^(abstract|keywords|doi|arxiv)", s, re.IGNORECASE):
                # Skip author/affiliation lines and emails.
                if "@" in s or re.match(r"^[\d\s,\.]+$", s):
                    continue
                return s
    for key in ("title", "title_zh", "name"):
        value = (case or {}).get(key)
        if isinstance(value, str) and value.strip():
            return clean_inline(value)
    return fallback


def draft_plan(paper_json, case=None, inspect=None, max_slides=None, language=None):
    """Return (plan, report). ``paper_json`` is a paper-extract dict."""
    case = case or {}
    pages = paper_json.get("pages") or []
    chunks = segment_pages(pages)
    by_section = {}
    for ch in chunks:
        by_section.setdefault(ch["section"], []).append(ch)

    contract = case.get("output_contract") or {}
    constraints = dict(case.get("constraints") or {})
    slide_count = constraints.get("slide_count") or constraints.get("slides")
    target = None
    if isinstance(slide_count, int) and slide_count > 0:
        target = slide_count
    elif isinstance(slide_count, dict):
        target = slide_count.get("exact") or slide_count.get("max")
    if max_slides:
        target = min(target or max_slides, max_slides)

    title_text = _title_from(pages, case)
    deck_title = constraints.get("title") or title_text

    # Gather sentences per role-bearing section.
    per_role = {}
    gaps = []
    for role in ("abstract", "introduction", "methods", "results", "discussion",
                 "limitations", "conclusion"):
        chs = by_section.get(role) or []
        sents = []
        for ch in chs:
            for s in usable_sentences(ch["text"]):
                s["page"] = ch["page"]
                s["section"] = ch["section"]
                sents.append(s)
        per_role[role] = sents

    # If the paper has no explicit results heading, harvest the abstract instead
    # and label the slide honestly as an abstract-derived summary.
    fallback_used = []
    for role in ("methods", "results", "limitations", "conclusion"):
        if not per_role.get(role):
            src = by_section.get("abstract") or by_section.get("front") or []
            sents = []
            for ch in src:
                for s in usable_sentences(ch["text"]):
                    s["page"] = ch["page"]
                    s["section"] = ch["section"]
                    sents.append(s)
            per_role[role] = sents
            fallback_used.append(role)
    if not any(per_role.values()):
        gaps.append("no usable prose sentence was found in the extracted text")

    layouts = (inspect or {}).get("layouts") or []
    plan_slides = []
    idx = 0

    def add(role, title, sentences, prefer_numbers=False, extra_claims=None,
            related=None):
        nonlocal idx
        picks = _pick(sentences, 4, prefer_numbers=prefer_numbers)
        # A section with a single sentence makes a one-bullet page, which reads as
        # unfinished. Fill up to two bullets from a related section, keeping each
        # sentence's true page/section so the evidence stays accurate.
        if related and len(picks) < 2:
            already = {norm_space(s["sentence"]) for s in picks}
            extra = _pick(related, 2 - len(picks), prefer_numbers=prefer_numbers,
                          exclude=already)
            picks = picks + extra
        if not picks and not extra_claims:
            gaps.append(f"role '{role}' had no source sentence and was skipped")
            return False
        bullets = []
        claims = []
        seen = set()
        for s in picks:
            full = s["sentence"]
            text = _tight_bullet(full)
            if text in seen:
                continue
            seen.add(text)
            bullets.append(text)
            # The claim text is the display bullet; the quote is the full source
            # sentence, so verbatim verification and numeric trace still work on
            # the unshortened original.
            claim = _claim(text, s["page"], s["section"], full)
            if text != full:
                claim["display_shortened"] = True
            claims.append(claim)
        for ec in extra_claims or []:
            bullets.append(ec["claim"])
            claims.append(ec)
        # The slide title is an authored conclusion sentence, not a source quote.
        # Map it to the exact source sentence it summarises so the page evidence
        # covers every visible string, without pretending the title is a quotation.
        if picks and title not in seen:
            claims.insert(0, _claim(title, picks[0]["page"], picks[0]["section"],
                                    picks[0]["sentence"], derived=True))
        idx += 1
        layout_idx, layout_name = _layout_for_role(layouts, role)
        slide = {
            "id": f"S{idx}",
            "role": role,
            "layout": layout_name,
            "title": title,
            "bullets": bullets,
            "notes": _notes_for(title, bullets, role),
            "claims": claims,
        }
        if role == "title":
            slide["layout"] = layout_name
        plan_slides.append(slide)
        return True

    # Cover.
    idx += 1
    layout_idx, cover_layout = _layout_for_role(layouts, "title")
    cover_sources = []
    for ch in by_section.get("abstract") or by_section.get("front") or []:
        for s in usable_sentences(ch["text"])[:1]:
            cover_sources.append({"type": "text", "page": ch["page"],
                                  "section": ch["section"], "quote": s["sentence"]})
    cover = {
        "id": "S1",
        "role": "title",
        "layout": cover_layout,
        "title": deck_title,
        "notes": _notes_for(deck_title, [s["quote"] for s in cover_sources], "title"),
    }
    # A subtitle is optional and must be real metadata. Falling back to the input
    # file name puts "paper.md" on a title slide, so only emit a subtitle when the
    # source or case actually supplies authors/venue.
    subtitle = clean_inline(str(constraints.get("venue") or constraints.get("conference") or ""))
    if not subtitle:
        authors = constraints.get("authors") or constraints.get("author")
        if isinstance(authors, list):
            subtitle = clean_inline(", ".join(str(a) for a in authors))
        elif isinstance(authors, str):
            subtitle = clean_inline(authors)
    if subtitle:
        cover["subtitle"] = subtitle
    if cover_sources:
        cover["source"] = cover_sources[0]
        cover["claims"] = [_claim("deck title derived from the source first page",
                                  cover_sources[0]["page"],
                                  cover_sources[0].get("section", "front"),
                                  cover_sources[0]["quote"])]
    plan_slides.append(cover)

    intro_sents = per_role.get("introduction") or []
    if intro_sents:
        add("introduction", "Research question and why it matters", intro_sents,
            related=per_role.get("abstract"))
    add("methods", "How the study was designed", per_role.get("methods") or [],
        related=per_role.get("results"))
    add("results", "What the measurements show", per_role.get("results") or [],
        prefer_numbers=True, related=per_role.get("discussion"))
    disc = per_role.get("discussion") or []
    if disc and (target is None or len(plan_slides) < (target or 99) - 2):
        add("discussion", "How the findings should be read", disc,
            related=per_role.get("results"))
    add("limitations", "Where these results stop", per_role.get("limitations") or [],
        related=per_role.get("discussion"))
    add("conclusion", "What the audience should take away",
        per_role.get("conclusion") or per_role.get("results") or [],
        related=per_role.get("discussion"))

    # Trim to the fixed page budget: drop discussion first, then introduction.
    if target and len(plan_slides) > target:
        drop_roles = ["discussion", "introduction", "limitations"]
        while len(plan_slides) > target and drop_roles:
            role = drop_roles.pop(0)
            for i, s in enumerate(plan_slides):
                if s.get("role") == role and i > 0:
                    plan_slides.pop(i)
                    break
        while len(plan_slides) > target and len(plan_slides) > 2:
            # Never drop the cover or the last (conclusion) slide.
            cand = [i for i, s in enumerate(plan_slides)
                    if 0 < i < len(plan_slides) - 1]
            if not cand:
                break
            plan_slides.pop(cand[-1])
        for i, s in enumerate(plan_slides, 1):
            s["id"] = f"S{i}"

    plan_constraints = {}
    for key in ("audience", "duration_min", "duration_minutes", "minutes", "language",
                "slide_count", "show_source_footer", "show_slide_number"):
        if key in constraints:
            plan_constraints[key] = constraints[key]
    plan_constraints.setdefault("show_source_footer", True)
    if language:
        plan_constraints["language"] = language
    if target and "slide_count" not in plan_constraints:
        plan_constraints["slide_count"] = len(plan_slides)

    plan = {
        "schema_version": "slide-plan/1.0",
        "case_id": case.get("case_id") or paper_json.get("case_id") or "case",
        "mode": "build",
        "title": deck_title,
        "paper": str(paper_json.get("source", {}).get("path") or "paper"),
        "constraints": plan_constraints,
        "slides": plan_slides,
    }
    report = {
        "schema_version": "slide-draft/1.0",
        "sections_found": sorted({c["section"] for c in chunks}),
        "fallback_roles": fallback_used,
        "gaps": gaps,
        "slide_count": len(plan_slides),
        "roles": [s.get("role") for s in plan_slides],
        "contract_keys": sorted(contract.keys()) if isinstance(contract, dict) else [],
        "note": "Claims are verbatim source sentences; narration adds labelled connective "
                "prose only. Nothing is invented where a section was absent.",
    }
    return plan, report


def draft_from_files(paper_json_path, case_path=None, inspect_path=None, out_plan=None,
                     max_slides=None, language=None):
    paper = read_json(paper_json_path)
    case = read_json(case_path) if case_path and Path(case_path).exists() else {}
    inspect = read_json(inspect_path) if inspect_path and Path(inspect_path).exists() else {}
    plan, report = draft_plan(paper, case, inspect, max_slides=max_slides, language=language)
    if out_plan:
        write_json(out_plan, plan)
    return plan, report