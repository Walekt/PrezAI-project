# -*- coding: utf-8 -*-
"""QA Validator v2 (v4.4)

Adds checks:
- filler text / internal labels
- long titles
- too small font sizes
- multi-block slides with empty blocks
- duplicate thank-you slides
- missing contract labels / leftover placeholders / suspicious small-slot misuse

The validator is best-effort and never blocks generation unless the caller
chooses to treat issues as fatal.
"""

from __future__ import annotations

from typing import Dict, List
import re

from pptx import Presentation

try:
    from project_specs.spec_04_layout_analysis.template_slot_miner import mine_text_slots, pick_title_slot, body_slots_sorted
except Exception:
    mine_text_slots = None
    pick_title_slot = None
    body_slots_sorted = None

try:
    from project_specs.spec_04_layout_analysis.layout_capability_profiler_v2 import profile_slide
except Exception:
    profile_slide = None  # type: ignore

FILLER_RE = re.compile(
    r"(lorem|ipsum|(?:вставьте|введите).{0,25}(?:заголовок|подзаголовок|текст)|slide title|name of presentation|click to add|your title|your text)",
    re.I,
)
INTERNAL_LABEL_RE = re.compile(r"^(?:text_\d+|column_\d+|block_?\d+|блок\s*\d+|цитата|quote|subtitle|caption)$", re.I)
THANKS_RE = re.compile(r"(спасибо\s*за\s*вним|вопросы\??|thank\s+you|questions\??)", re.I)
NUM_RE = re.compile(r"^\s*0?([1-9]|1\d|2\d)\s*$")
PHASE_RE = re.compile(r"^\s*(phase|этап)\s*0?[1-9]\d*\s*$", re.I)
CLICK_RE = re.compile(r"click to add|щелкните, чтобы добавить", re.I)
SLIDE_MARKER_RE = re.compile(r"^\s*(?:\d+\s*(?:-|–|—)?\s*(?:й|th)?\s*)?(?:слайд|слад|slide)\b", re.I)


def _walk_shapes(shapes):
    for sh in shapes:
        yield sh
        try:
            if getattr(sh, 'shape_type', None).name == 'GROUP':
                yield from _walk_shapes(sh.shapes)
        except Exception:
            pass


def _shape_text(sh) -> str:
    try:
        if not getattr(sh, "has_text_frame", False):
            return ""
        return " ".join((sh.text_frame.text or "").split()).strip()
    except Exception:
        return ""


def _shape_area(sh) -> int:
    try:
        return int(getattr(sh, "width", 0) or 0) * int(getattr(sh, "height", 0) or 0)
    except Exception:
        return 0


def _slide_dims(prs) -> tuple[int, int]:
    try:
        return int(prs.slide_width), int(prs.slide_height)
    except Exception:
        return 13_333_333, 7_500_000


def _looks_like_small_label(sh, sw: int, shh: int) -> bool:
    txt = _shape_text(sh)
    if not txt:
        return False
    w = int(getattr(sh, "width", 0) or 0)
    h = int(getattr(sh, "height", 0) or 0)
    area = _shape_area(sh)
    if NUM_RE.match(txt) and w <= int(sw * 0.14) and h <= int(shh * 0.12):
        return True
    if PHASE_RE.match(txt) and w <= int(sw * 0.24) and h <= int(shh * 0.12):
        return True
    if len(txt) <= 8 and area <= int(sw * shh * 0.012):
        return True
    return False


def _iter_font_sizes(shape) -> List[float]:
    sizes = []
    if not getattr(shape, "has_text_frame", False):
        return sizes
    try:
        tf = shape.text_frame
        for p in tf.paragraphs:
            try:
                if p.font.size is not None and getattr(p.font.size, "pt", None) is not None:
                    sizes.append(float(p.font.size.pt))
            except Exception:
                pass
            for r in getattr(p, "runs", []) or []:
                try:
                    if r.font.size is not None and getattr(r.font.size, "pt", None) is not None:
                        sizes.append(float(r.font.size.pt))
                except Exception:
                    pass
    except Exception:
        return sizes
    return sizes


def _slide_texts(slide) -> List[str]:
    texts = []
    for sh in _walk_shapes(slide.shapes):
        txt = _shape_text(sh)
        if txt:
            texts.append(txt)
    return texts


def validate_pptx(path: str, max_issues: int = 250, min_pt_title: int = 18, min_pt_body: int = 11) -> List[Dict[str, str]]:
    prs = Presentation(path)
    issues: List[Dict[str, str]] = []
    thanks_slides = []
    sw, sh = _slide_dims(prs)

    for si, slide in enumerate(prs.slides, start=1):
        texts = _slide_texts(slide)
        blob = " ".join(texts)
        blob_lower = blob.lower()

        if THANKS_RE.search(blob_lower):
            thanks_slides.append(si)

        nonempty_texts = 0
        filler_hits = 0
        placeholder_hits = 0
        small_label_with_long_text = 0

        for shx in _walk_shapes(slide.shapes):
            if not getattr(shx, "has_text_frame", False):
                continue
            txt = _shape_text(shx)
            if not txt:
                continue
            nonempty_texts += 1

            if FILLER_RE.search(txt):
                filler_hits += 1
                issues.append({"slide": str(si), "kind": "filler_text", "text": txt[:160]})
            if INTERNAL_LABEL_RE.search(txt.strip()):
                issues.append({"slide": str(si), "kind": "internal_placeholder_label", "text": txt[:160]})
            if CLICK_RE.search(txt):
                placeholder_hits += 1
                issues.append({"slide": str(si), "kind": "leftover_placeholder_text", "text": txt[:160]})

            if _looks_like_small_label(shx, sw, sh) and len(txt) > 20:
                small_label_with_long_text += 1
                issues.append({"slide": str(si), "kind": "long_text_in_small_slot", "text": txt[:160]})

            for pt in _iter_font_sizes(shx):
                if pt < float(min_pt_body) - 0.2:
                    issues.append({"slide": str(si), "kind": "small_font", "text": f"{pt:.1f}pt"})
                    break

            if len(issues) >= max_issues:
                return issues

        if nonempty_texts and filler_hits and filler_hits >= nonempty_texts:
            issues.append({"slide": str(si), "kind": "mostly_filler_slide", "text": f"{filler_hits}/{nonempty_texts}"})

        if mine_text_slots is not None and pick_title_slot is not None:
            try:
                slots = mine_text_slots(slide, include_empty=True)
                tslot = pick_title_slot(slots)
                if tslot and (tslot.sample_text or ""):
                    t = re.sub(r"\s+", " ", (tslot.sample_text or "").strip())
                    if len(t) > 140:
                        issues.append({"slide": str(si), "kind": "long_title", "text": t[:160]})
                    if SLIDE_MARKER_RE.search(t):
                        issues.append({"slide": str(si), "kind": "slide_marker_title", "text": t[:160]})
                    if len(t) > 100 and any(k in t.lower() for k in ("практик", "lesson", "урок", "questionnaires", "школ")):
                        issues.append({"slide": str(si), "kind": "title_contains_body_paragraph", "text": t[:160]})
            except Exception:
                pass

        if profile_slide is not None:
            try:
                prof = profile_slide(slide)
                if prof.multi_text_capacity >= 2:
                    filled = 0
                    total_body = 0
                    if mine_text_slots is not None and body_slots_sorted is not None:
                        slots = mine_text_slots(slide, include_empty=True)
                        tslot = pick_title_slot(slots) if pick_title_slot is not None else None
                        bslots = body_slots_sorted(slots, tslot)
                        total_body = len(bslots)
                        for bs in bslots:
                            txt = _shape_text(bs.shape)
                            if txt and not CLICK_RE.search(txt):
                                filled += 1
                    else:
                        total_body = prof.body_slots
                    if total_body >= 2 and filled >= 1 and filled < min(total_body, prof.multi_text_capacity):
                        issues.append({"slide": str(si), "kind": "empty_multiblock_slot", "text": f"filled={filled}, total={total_body}"})

                if prof.skip_kind == "toc":
                    nums = sum(1 for t in texts if NUM_RE.match(t.strip()))
                    if nums < 3:
                        issues.append({"slide": str(si), "kind": "toc_missing_indices", "text": f"indices={nums}"})
            except Exception:
                pass

        phase_labels = sum(1 for t in texts if PHASE_RE.match(t.strip()))
        if phase_labels == 1:
            issues.append({"slide": str(si), "kind": "phase_label_missing_pair", "text": "found only one phase label"})

        short_num_labels = sum(1 for t in texts if NUM_RE.match(t.strip()))
        if short_num_labels >= 2 and small_label_with_long_text:
            issues.append({"slide": str(si), "kind": "numbered_layout_corrupted", "text": f"labels={short_num_labels}"})

        if placeholder_hits >= 2 and nonempty_texts <= placeholder_hits + 1:
            issues.append({"slide": str(si), "kind": "mostly_unfilled_template", "text": f"placeholders={placeholder_hits}"})

        if len(issues) >= max_issues:
            return issues

    if len(thanks_slides) > 1:
        issues.append({"slide": ",".join(map(str, thanks_slides)), "kind": "duplicate_thanks", "text": f"count={len(thanks_slides)}"})

    return issues


def print_validation_report(path: str, max_issues: int = 60) -> List[Dict[str, str]]:
    issues = validate_pptx(path, max_issues=max_issues)
    if not issues:
        print("✅ QA v2: проблем не найдено")
        return []
    print(f"⚠️ QA v2: найдено {len(issues)} потенциальных проблем")
    for it in issues[:max_issues]:
        print(f" - slide {it['slide']}: {it['kind']} :: {it['text']}")
    return issues
