# -*- coding: utf-8 -*-
"""Layout Capability Profiler v2 (v4.4)

Profiles an existing slide (template slide or prototype) to understand:
- How many meaningful text slots exist
- Where title/body/subtitle likely are
- Whether the slide looks like multi-card, timeline, or process with connectors/arrows

This is used for:
- fill_existing matching (choose best template slides)
- multi-block filling (2/3/4 blocks)
- QA validation of mandatory slots

Heuristics are intentionally conservative.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, List, Optional, Tuple
import re

from pptx.enum.shapes import MSO_SHAPE_TYPE

try:
    from project_specs.spec_04_layout_analysis.template_slot_miner import mine_text_slots, pick_title_slot, body_slots_sorted
except Exception:
    mine_text_slots = None
    pick_title_slot = None
    body_slots_sorted = None

EMU_PER_INCH = 914400
SERVICE_PLACEHOLDER_TYPES = {12, 13, 14, 15, 16}
_NUM_RE = re.compile(r"^\s*0?([1-9]|1\d|2\d)\s*$")
_PHASE_RE = re.compile(r"^\s*(phase|этап)\s*0?[1-9]\d*\s*$", re.I)
_CLICK_RE = re.compile(r"click to add|щелкните, чтобы добавить", re.I)


@dataclass
class LayoutProfileV2:
    has_title: bool
    title_slots: int
    subtitle_slots: int
    body_slots: int
    picture_placeholders: int
    picture_shapes: int
    connectors: int
    arrows: int
    lines: int
    cards_like: bool
    timeline_like: bool
    multi_text_capacity: int
    skip_kind: str = ""


def _walk_shapes(shapes):
    for sh in shapes:
        yield sh
        try:
            if getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.GROUP:
                for c in _walk_shapes(sh.shapes):
                    yield c
        except Exception:
            pass


def _shape_area(shape: Any) -> int:
    try:
        return int(getattr(shape, "width", 0) or 0) * int(getattr(shape, "height", 0) or 0)
    except Exception:
        return 0


def _shape_text(shape: Any) -> str:
    try:
        if not getattr(shape, "has_text_frame", False):
            return ""
        return " ".join((shape.text_frame.text or "").split()).strip()
    except Exception:
        return ""


def _slide_dims(slide) -> Tuple[int, int]:
    try:
        prs = slide.part.package.presentation_part.presentation
        return int(prs.slide_width), int(prs.slide_height)
    except Exception:
        return 13_333_333, 7_500_000


def _is_service_placeholder(shape: Any) -> bool:
    try:
        if not getattr(shape, "is_placeholder", False):
            return False
        t = int(shape.placeholder_format.type)
        return t in SERVICE_PLACEHOLDER_TYPES
    except Exception:
        return False


def _is_small_number_label(shape: Any, slide_w: int, slide_h: int) -> bool:
    txt = _shape_text(shape)
    if not txt or not _NUM_RE.match(txt):
        return False
    w = int(getattr(shape, "width", 0) or 0)
    h = int(getattr(shape, "height", 0) or 0)
    y = int(getattr(shape, "top", 0) or 0)
    if y >= int(slide_h * 0.82) and w <= int(slide_w * 0.10) and h <= int(slide_h * 0.08):
        return True
    return w <= int(slide_w * 0.14) and h <= int(slide_h * 0.12)


def _is_forbidden_body_slot(shape: Any, slide_w: int, slide_h: int) -> bool:
    if _is_service_placeholder(shape):
        return True
    txt = _shape_text(shape)
    if not txt:
        return False
    if _CLICK_RE.search(txt):
        return True
    if _is_small_number_label(shape, slide_w, slide_h):
        return True
    if _PHASE_RE.match(txt):
        w = int(getattr(shape, "width", 0) or 0)
        h = int(getattr(shape, "height", 0) or 0)
        if w <= int(slide_w * 0.26) and h <= int(slide_h * 0.12):
            return True
    area = _shape_area(shape)
    if len(txt) <= 8 and area <= int(slide_w * slide_h * 0.012):
        return True
    return False


def _count_picture_placeholders(slide) -> int:
    n = 0
    for sh in _walk_shapes(slide.shapes):
        try:
            if getattr(sh, "is_placeholder", False) and int(sh.placeholder_format.type) == 18:
                n += 1
        except Exception:
            continue
    return n


def _count_picture_shapes(slide) -> int:
    n = 0
    for sh in _walk_shapes(slide.shapes):
        try:
            if getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE:
                n += 1
        except Exception:
            continue
    return n


def _count_connectors_arrows_lines(slide) -> Tuple[int, int, int]:
    connectors = 0
    arrows = 0
    lines = 0
    for sh in _walk_shapes(slide.shapes):
        st = getattr(sh, "shape_type", None)
        if st == MSO_SHAPE_TYPE.LINE:
            lines += 1
            continue
        if st == MSO_SHAPE_TYPE.AUTO_SHAPE:
            try:
                at = getattr(sh, "auto_shape_type", None)
                name = (getattr(at, "name", "") or str(at) or "").upper()
                if "ARROW" in name:
                    arrows += 1
                if name in {"LINE", "STRAIGHT_CONNECTOR", "ELBOW_CONNECTOR", "CURVE_CONNECTOR"} or "LINE" in name:
                    lines += 1
            except Exception:
                pass
    return connectors, arrows, lines


def _looks_like_thanks(slide) -> bool:
    blob = " ".join(_shape_text(sh) for sh in _walk_shapes(slide.shapes) if getattr(sh, "has_text_frame", False)).lower()
    return ("спасибо" in blob and ("вним" in blob or "вопрос" in blob)) or (
        "thank" in blob and ("attention" in blob or "question" in blob or "you" in blob)
    )


def _looks_like_toc(slide) -> bool:
    texts = [_shape_text(sh) for sh in _walk_shapes(slide.shapes) if getattr(sh, "has_text_frame", False)]
    texts = [t for t in texts if t]
    blob = " ".join(texts).lower()
    keywords = ("содержание", "оглавление", "agenda", "contents", "outline", "plan")
    if any(k in blob for k in keywords):
        return True
    numeric_short = sum(1 for t in texts if _NUM_RE.match(t.strip()))
    short_blocks = sum(1 for t in texts if 2 <= len(t) <= 45)
    return numeric_short >= 3 and short_blocks >= 4 and len(texts) >= 5


def _looks_like_title_slide(slide) -> bool:
    texts = []
    sw, sh = _slide_dims(slide)
    for shp in _walk_shapes(slide.shapes):
        if not getattr(shp, "has_text_frame", False):
            continue
        t = _shape_text(shp)
        if not t or _CLICK_RE.search(t):
            continue
        texts.append((t, int(getattr(shp, "top", 0) or 0), _shape_area(shp)))
    if not texts:
        return False
    lens = sorted([len(t[0]) for t in texts], reverse=True)
    # Conservative title-slide detection: do NOT mark a simple title+body slide as cover.
    if len(texts) == 1:
        txt, top, _ = texts[0]
        return len(txt) <= 110 and top <= int(sh * 0.45)
    if len(texts) == 2:
        (t1, top1, a1), (t2, top2, a2) = sorted(texts, key=lambda x: x[1])
        long_len = max(len(t1), len(t2))
        short_len = min(len(t1), len(t2))
        return long_len <= 110 and short_len <= 60 and max(top1, top2) <= int(sh * 0.76)
    return lens[0] > 3 * max(1, lens[1]) and lens[0] <= 110 and lens[0] > 24


def _cards_like(body_shapes: List[Any]) -> bool:
    if len(body_shapes) < 3:
        return False
    dims = []
    for sh in body_shapes[:6]:
        try:
            w = int(getattr(sh, "width", 0) or 0)
            h = int(getattr(sh, "height", 0) or 0)
            if w <= 0 or h <= 0:
                continue
            dims.append((w, h))
        except Exception:
            continue
    if len(dims) < 3:
        return False
    ws = [d[0] for d in dims]
    hs = [d[1] for d in dims]
    w_mean = sum(ws) / len(ws)
    h_mean = sum(hs) / len(hs)
    if w_mean <= 0 or h_mean <= 0:
        return False
    w_cv = (sum((w - w_mean) ** 2 for w in ws) / len(ws)) ** 0.5 / w_mean
    h_cv = (sum((h - h_mean) ** 2 for h in hs) / len(hs)) ** 0.5 / h_mean
    return w_cv < 0.22 and h_cv < 0.22


def _timeline_like(body_shapes: List[Any], connectors: int, arrows: int, lines: int, slide) -> bool:
    if len(body_shapes) < 3 or (connectors + arrows + lines) < 1:
        return False
    sw, sh = _slide_dims(slide)
    xs = [int(getattr(s, "left", 0) or 0) for s in body_shapes]
    ys = [int(getattr(s, "top", 0) or 0) for s in body_shapes]
    if not xs or not ys:
        return False
    y_spread = max(ys) - min(ys)
    x_spread = max(xs) - min(xs)
    if sh > 0 and (y_spread / sh) < 0.18 and (x_spread / sw) > 0.35:
        return True
    if sw > 0 and (x_spread / sw) < 0.18 and (y_spread / sh) > 0.35:
        return True
    return False


def profile_slide(slide) -> LayoutProfileV2:
    skip_kind = ""
    if _looks_like_thanks(slide):
        skip_kind = "thanks"
    elif _looks_like_toc(slide):
        skip_kind = "toc"
    elif _looks_like_title_slide(slide):
        skip_kind = "title"

    title_slots = 0
    subtitle_slots = 0
    body_slots = 0
    has_title = False
    body_shapes: List[Any] = []
    sw, sh = _slide_dims(slide)

    if mine_text_slots is not None:
        try:
            slots = mine_text_slots(slide, include_empty=True)
            tslot = pick_title_slot(slots) if pick_title_slot is not None else None
            bslots = body_slots_sorted(slots, tslot) if body_slots_sorted is not None else []
            for s in slots:
                ph = getattr(s, "placeholder_type", None)
                if getattr(s, "is_placeholder", False) and ph is not None:
                    try:
                        if int(ph) == 1:
                            title_slots += 1
                        elif int(ph) == 4:
                            subtitle_slots += 1
                    except Exception:
                        pass
            if tslot is not None:
                has_title = True
            for bs in bslots:
                if getattr(bs, "shape", None) is None:
                    continue
                if _is_forbidden_body_slot(bs.shape, sw, sh):
                    continue
                body_shapes.append(bs.shape)
            body_slots = len(body_shapes)
        except Exception:
            body_shapes = []

    if not body_shapes:
        text_shapes = []
        for shx in _walk_shapes(slide.shapes):
            if _is_forbidden_body_slot(shx, sw, sh):
                continue
            if getattr(shx, "has_text_frame", False):
                text_shapes.append(shx)
        if text_shapes:
            text_shapes.sort(key=_shape_area, reverse=True)
            top = int(getattr(text_shapes[0], "top", 0) or 0)
            if sh and (top / sh) < 0.32:
                has_title = True
                title_slots = 1
            body_shapes = text_shapes[1:] if has_title and len(text_shapes) > 1 else text_shapes
            body_slots = len(body_shapes)

    picture_placeholders = _count_picture_placeholders(slide)
    picture_shapes = _count_picture_shapes(slide)
    connectors, arrows, lines = _count_connectors_arrows_lines(slide)

    cards_like = _cards_like(body_shapes)
    timeline_like = _timeline_like(body_shapes, connectors, arrows, lines, slide)

    multi_text_capacity = 0
    if body_slots >= 2:
        multi_text_capacity = min(4, body_slots)
        if cards_like:
            multi_text_capacity = min(4, max(multi_text_capacity, 3))

    return LayoutProfileV2(
        has_title=has_title,
        title_slots=title_slots,
        subtitle_slots=subtitle_slots,
        body_slots=body_slots,
        picture_placeholders=picture_placeholders,
        picture_shapes=picture_shapes,
        connectors=connectors,
        arrows=arrows,
        lines=lines,
        cards_like=cards_like,
        timeline_like=timeline_like,
        multi_text_capacity=multi_text_capacity,
        skip_kind=skip_kind,
    )


def should_skip_for_content(profile: LayoutProfileV2, target_slide_type: str) -> bool:
    st = (target_slide_type or "regular").lower().strip()
    if profile.skip_kind == "thanks" and st != "thanks":
        return True
    if profile.skip_kind == "title" and st != "title":
        return True
    if profile.skip_kind == "toc" and st != "toc":
        return True
    return False
