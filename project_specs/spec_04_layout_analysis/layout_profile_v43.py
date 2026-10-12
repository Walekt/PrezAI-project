# -*- coding: utf-8 -*-
from __future__ import annotations
from dataclasses import dataclass
from typing import Any, Iterable, List
import re
from pptx.enum.shapes import MSO_SHAPE_TYPE

try:
    from project_specs.spec_04_layout_analysis.template_slot_miner import mine_text_slots, pick_title_slot, body_slots_sorted
except Exception:
    mine_text_slots = pick_title_slot = body_slots_sorted = None  # type: ignore

_THANKS_RE = re.compile(r"\b(спасибо\s+за\s+внимани|thank\s+you|thanks\s+for\s+attention)\b", re.I)
_TOC_RE = re.compile(r"\b(содержание|оглавление|contents?|agenda|plan|outline)\b", re.I)
_FILLER_RE = re.compile(r"(lorem|ipsum|click to add|slide title|subtitle|section title|your text)", re.I)

SERVICE_PH_TYPES = {12, 13, 14, 15, 16}  # date/slide number/header/footer variants


def _walk_shapes(shapes: Iterable[Any]):
    for sh in shapes:
        yield sh
        try:
            if getattr(sh, 'shape_type', None) == MSO_SHAPE_TYPE.GROUP:
                yield from _walk_shapes(sh.shapes)
        except Exception:
            pass


def _safe_text(sh: Any) -> str:
    if not getattr(sh, 'has_text_frame', False):
        return ''
    try:
        return (sh.text or sh.text_frame.text or '').strip()
    except Exception:
        try:
            return (sh.text_frame.text or '').strip()
        except Exception:
            return ''


def _is_service_ph(sh: Any) -> bool:
    if not getattr(sh, 'is_placeholder', False):
        return False
    try:
        return int(sh.placeholder_format.type) in SERVICE_PH_TYPES
    except Exception:
        return False


@dataclass
class TemplateSlideProfile:
    text_shapes: int
    nonempty_text_shapes: int
    title_slot: bool
    body_slots: int
    subtitle_slots: int
    picture_slots: int
    picture_shapes: int
    multi_text_capacity: int
    has_thanks_text: bool
    likely_toc: bool
    likely_title_like: bool
    filler_ratio: float


def profile_existing_slide(slide: Any) -> TemplateSlideProfile:
    texts: List[str] = []
    picture_shapes = 0
    picture_slots = 0
    raw_text_shapes = 0
    for sh in _walk_shapes(slide.shapes):
        try:
            if getattr(sh, 'shape_type', None) == MSO_SHAPE_TYPE.PICTURE and not getattr(sh, 'is_placeholder', False):
                picture_shapes += 1
        except Exception:
            pass
        if getattr(sh, 'is_placeholder', False):
            try:
                if int(sh.placeholder_format.type) == 18:
                    picture_slots += 1
            except Exception:
                pass
        if not getattr(sh, 'has_text_frame', False):
            continue
        if _is_service_ph(sh):
            continue
        raw_text_shapes += 1
        t = _safe_text(sh)
        if t:
            texts.append(t)
    full = " \n ".join(texts)
    has_thanks = bool(_THANKS_RE.search(full))
    likely_toc = bool(_TOC_RE.search(full))
    filler_hits = sum(1 for t in texts if _FILLER_RE.search(t))
    filler_ratio = (filler_hits / float(max(1, len(texts)))) if texts else 0.0

    title_slot = False
    body_n = 0
    sub_n = 0
    multi_cap = 0
    if mine_text_slots is not None:
        try:
            slots = mine_text_slots(slide, include_empty=True)
            tslot = pick_title_slot(slots) if pick_title_slot is not None else None
            bslots = body_slots_sorted(slots, tslot) if body_slots_sorted is not None else []
            title_slot = bool(tslot)
            for s in slots:
                if s.role == 'subtitle':
                    sub_n += 1
            body_n = len([s for s in bslots if s.role in {'body','subtitle','quote'}])
            # estimate capacity by similarly-sized bodyish slots, ignore tiny decorations
            if bslots:
                areas = sorted([max(1, int(s.area)) for s in bslots], reverse=True)
                top = areas[0]
                good = [a for a in areas if a >= int(top * 0.22)]
                multi_cap = max(0, min(6, len(good)))
        except Exception:
            pass
    if multi_cap <= 0:
        multi_cap = min(6, raw_text_shapes)
    likely_title_like = False
    if title_slot and (body_n + sub_n) == 0:
        likely_title_like = True
    if len(texts) <= 2 and not picture_slots and not picture_shapes and any(len(t) <= 60 for t in texts):
        # often title/section separators
        likely_title_like = likely_title_like or True

    return TemplateSlideProfile(
        text_shapes=raw_text_shapes,
        nonempty_text_shapes=len(texts),
        title_slot=title_slot,
        body_slots=body_n,
        subtitle_slots=sub_n,
        picture_slots=picture_slots,
        picture_shapes=picture_shapes,
        multi_text_capacity=multi_cap,
        has_thanks_text=has_thanks,
        likely_toc=likely_toc,
        likely_title_like=likely_title_like,
        filler_ratio=filler_ratio,
    )


def should_skip_template_slide_for_content(profile: TemplateSlideProfile, slide_type: str) -> bool:
    st = (slide_type or '').strip().lower()
    if st == 'title':
        return False
    if st in {'thanks', 'thankyou', 'final'}:
        return False
    if profile.has_thanks_text:
        return True
    if profile.likely_toc:
        return True
    if profile.likely_title_like and (profile.body_slots + profile.subtitle_slots) <= 1:
        return True
    return False
