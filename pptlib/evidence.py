"""Build and format per-slide evidence mappings from a slide plan."""
from __future__ import annotations

import json
from pathlib import Path

from .util import as_list, norm_space

SOURCE_HINT_KEYS = {"quote", "page", "pages", "locator", "section", "figure", "table",
                    "label", "equation", "source_id", "span"}


def is_source_obj(obj) -> bool:
    return isinstance(obj, dict) and any(k in obj for k in SOURCE_HINT_KEYS)


def _dedupe(items):
    seen = set()
    out = []
    for item in items:
        if item is None:
            continue
        if isinstance(item, (dict, list)):
            key = json.dumps(item, ensure_ascii=False, sort_keys=True)
        else:
            key = str(item)
        if key not in seen:
            seen.add(key)
            out.append(item)
    return out


def collect_sources(obj):
    """Recursively collect source objects/strings from a plan (sub)structure."""
    if obj is None:
        return []
    if isinstance(obj, str):
        return [{"locator": obj, "type": "text"}]
    if isinstance(obj, list):
        out = []
        for item in obj:
            out.extend(collect_sources(item))
        return _dedupe(out)
    if not isinstance(obj, dict):
        return []
    if is_source_obj(obj):
        return [obj]
    out = []
    for key in ("source", "sources", "evidence", "claims", "visual", "table", "chart",
                "left", "right"):
        if key in obj:
            out.extend(collect_sources(obj[key]))
    return _dedupe(out)


def slide_sources(slide_plan):
    """All page/figure/text sources attached to a slide plan."""
    out = []
    for key in ("source", "sources", "evidence"):
        if key in slide_plan:
            out.extend(collect_sources(slide_plan[key]))
    for key in ("visual", "table", "chart", "left", "right"):
        if key in slide_plan:
            out.extend(collect_sources(slide_plan[key]))
    if isinstance(slide_plan.get("claims"), list):
        out.extend(collect_sources(slide_plan["claims"]))
    return _dedupe(out)


def format_source(src) -> str:
    if src is None:
        return ""
    if isinstance(src, str):
        return norm_space(src)
    if isinstance(src, list):
        return "; ".join(x for x in _dedupe([format_source(s) for s in src]) if x)
    if not isinstance(src, dict):
        return str(src)
    locator = src.get("locator") or src.get("short") or src.get("citation")
    if locator:
        return norm_space(locator)
    parts = []
    page = src.get("page") or src.get("pages")
    if page:
        if isinstance(page, (list, tuple)):
            parts.append("pp. " + "-".join(str(x) for x in [page[0], page[-1]]))
        else:
            parts.append("p. " + str(page))
    label = src.get("label") or src.get("figure") or src.get("table") or src.get("equation")
    if label:
        label = str(label)
        low = label.lower()
        if not low.startswith(("fig", "figure", "table", "eq", "eq.", "equation")):
            typ = str(src.get("type", "")).lower()
            if typ in ("figure", "fig", "image"):
                label = "Fig. " + label
            elif typ in ("table", "tab"):
                label = "Table " + label
            elif typ in ("equation", "eq"):
                label = "Eq. " + label
        parts.append(label)
    section = src.get("section") or src.get("chapter")
    if section:
        parts.append("§" + str(section))
    if not parts and src.get("type"):
        parts.append(str(src["type"]))
    if not parts and src.get("quote"):
        parts.append("quoted source")
    return ", ".join(parts)


def _norm_claim(claim, fallback_sources):
    if isinstance(claim, str):
        return {"claim": norm_space(claim), "source": fallback_sources}
    if isinstance(claim, dict):
        text = claim.get("claim") or claim.get("statement") or claim.get("text") or ""
        src = claim.get("source") or claim.get("sources") or claim.get("evidence") or fallback_sources
        srcs = collect_sources(src)
        return {"claim": norm_space(text), "source": srcs}
    return {"claim": str(claim), "source": fallback_sources}


def _text_blocks(plan):
    """Enumerate authored text and its local/page mapping, without truth claims."""
    page_sources = collect_sources(plan.get("source") or plan.get("sources"))
    for block in (plan, plan.get("left") or {}, plan.get("right") or {}):
        if not isinstance(block, dict):
            continue
        sources = collect_sources(block.get("source") or block.get("sources")) or page_sources
        for key in ("title", "subtitle", "caption"):
            if block.get(key):
                yield norm_space(block[key]), sources
        bullets = block.get("bullets") or []
        for value in ([bullets] if isinstance(bullets, str) else bullets):
            text = value.get("text", "") if isinstance(value, dict) else value
            if norm_space(text):
                yield norm_space(text), sources
        for key in ("visual", "table", "chart"):
            visual = block.get(key)
            if isinstance(visual, dict) and visual.get("caption"):
                yield norm_space(visual["caption"]), collect_sources(visual.get("source") or visual.get("sources")) or sources


def slide_claims(slide_plan):
    sources = slide_sources(slide_plan)
    explicit = slide_plan.get("claims")
    evidence = slide_plan.get("evidence")
    if explicit is None and isinstance(evidence, dict):
        explicit = evidence.get("claims")
    claims = [_norm_claim(c, sources) for c in explicit] if isinstance(explicit, list) else []
    mapped = {c["claim"] for c in claims}
    for text, local_sources in _text_blocks(slide_plan):
        if text not in mapped and local_sources:
            claims.append({"claim": text, "source": local_sources})
            mapped.add(text)
    return claims


def _visual_blocks(slide_plan):
    out = []
    for key in ("visual", "table", "chart"):
        obj = slide_plan.get(key)
        if isinstance(obj, dict) and obj:
            out.append({"kind": key, "caption": obj.get("caption", ""),
                        "path": obj.get("path") or obj.get("file") or obj.get("data_path"),
                        "source": collect_sources(obj.get("source") or obj.get("sources"))})
    for side in ("left", "right"):
        obj = slide_plan.get(side)
        if isinstance(obj, dict):
            for key in ("visual", "table", "chart"):
                sub = obj.get(key)
                if isinstance(sub, dict) and sub:
                    out.append({"kind": side + "." + key, "caption": sub.get("caption", ""),
                                "path": sub.get("path") or sub.get("file") or sub.get("data_path"),
                                "source": collect_sources(sub.get("source") or sub.get("sources"))})
    return out


def build_evidence_entry(slide_plan, slide_number, slide_id, role, title, layout,
                         action="new", base_index=None, notes=""):
    claims = slide_claims(slide_plan)
    visuals = _visual_blocks(slide_plan)
    sources = slide_sources(slide_plan)
    all_src = list(sources)
    for c in claims:
        all_src.extend(c.get("source") or [])
    for v in visuals:
        all_src.extend(v.get("source") or [])
    all_src = _dedupe(all_src)

    # Mapping coverage is separate from semantic verification.
    visible = [text for text, _ in _text_blocks(slide_plan)]
    mapped = {norm_space(c.get("claim", "")) for c in claims if c.get("source")}
    uncovered = [t for t in visible if t and t not in mapped]
    claim_ok = not uncovered and bool(claims) and all(len(c.get("source") or []) > 0 for c in claims)
    visual_ok = all(len(v.get("source") or []) > 0 for v in visuals)
    if not claims and not visuals:
        status = "missing"
    elif claim_ok and visual_ok and claims:
        status = "mapped"
    else:
        status = "partial"

    return {
        "slide_number": slide_number,
        "slide_id": slide_id,
        "role": role,
        "title": norm_space(title),
        "layout": layout,
        "action": action,
        "base_index": base_index,
        "claims": claims,
        "visuals": visuals,
        "sources": all_src,
        "source_labels": _dedupe([x for x in [format_source(s) for s in all_src] if x]),
        "notes": notes or "",
        "notes_present": bool(norm_space(notes)),
        "notes_words": len(norm_space(notes).split()) if notes else 0,
        "status": status,
        "verification_status": "unverified",
        "unmapped_text": uncovered,
    }


def build_evidence_map(entries, case_id, sources=None, paper=None):
    complete = sum(1 for e in entries if e["status"] == "mapped")
    partial = sum(1 for e in entries if e["status"] == "partial")
    missing = sum(1 for e in entries if e["status"] == "missing")
    return {
        "schema_version": "slide-evidence-map/1.0",
        "case_id": case_id,
        "summary": {"slides": len(entries), "complete": 0, "mapped": complete, "verified": 0, "partial": partial,
                    "missing": missing},
        "sources": sources or {},
        "paper_extract": paper,
        "slides": entries,
    }
