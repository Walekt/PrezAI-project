# -*- coding: utf-8 -*-
from __future__ import annotations

import re
from typing import Any, Optional

from pptx.enum.shapes import MSO_SHAPE_TYPE

EMUS_PER_INCH = 914400

_MARKER_RE = re.compile(r"^\s*(?:0?\d{1,2}|[A-ZА-ЯЁ]|этап\s*\d+|phase\s*\d+|problem|solution|проблема|решение)\s*$", re.I)

_IMAGE_LABEL_RE = re.compile(r"^\s*(?:img|image)(?:\s*[\-_]?\s*\d+)?\s*$", re.I)


def shape_type_name(shape: Any) -> str:
    try:
        return str(getattr(shape, 'shape_type', ''))
    except Exception:
        return ''


def _shape_text(shape: Any) -> str:
    if not getattr(shape, 'has_text_frame', False):
        return ''
    try:
        return (shape.text_frame.text or '').strip()
    except Exception:
        return ''


def is_image_label_text(text: str) -> bool:
    return bool(_IMAGE_LABEL_RE.fullmatch((text or "").strip()))


def is_contract_marker_text(text: str) -> bool:
    txt = (text or '').strip()
    if not txt:
        return False
    if _MARKER_RE.fullmatch(txt):
        return True
    if len(txt) <= 6 and re.fullmatch(r"[0-9A-Za-zА-Яа-яЁё]+", txt):
        return True
    return False


def is_title_placeholder(shape: Any) -> bool:
    if not getattr(shape, 'is_placeholder', False):
        return False
    try:
        return int(shape.placeholder_format.type) in (1, 3)
    except Exception:
        return False


def is_body_placeholder(shape: Any) -> bool:
    if not getattr(shape, 'is_placeholder', False):
        return False
    try:
        return int(shape.placeholder_format.type) in (2, 4, 7)
    except Exception:
        return False


def is_primary_text_container(shape: Any) -> bool:
    """Writable primary text target for main slide content.

    Allowed:
    - title/body/subtitle/object placeholders
    - TEXT_BOX

    Rejected by default:
    - FREEFORM
    - AUTO_SHAPE
    - small marker boxes / decorative labels
    - any other risky text-capable shapes
    """
    if shape is None or not getattr(shape, 'has_text_frame', False):
        return False

    txt = _shape_text(shape)
    try:
        st = getattr(shape, 'shape_type', None)
    except Exception:
        st = None

    if is_image_label_text(txt):
        return False

    if getattr(shape, 'is_placeholder', False):
        if is_title_placeholder(shape) or is_body_placeholder(shape):
            try:
                w = int(getattr(shape, 'width', 0) or 0)
                h = int(getattr(shape, 'height', 0) or 0)
            except Exception:
                w = h = 0
            if is_contract_marker_text(txt) and w <= 1600000 and h <= 1000000:
                return False
            return True
        return False

    if st == MSO_SHAPE_TYPE.TEXT_BOX:
        try:
            w = int(getattr(shape, 'width', 0) or 0)
            h = int(getattr(shape, 'height', 0) or 0)
        except Exception:
            w = h = 0
        if is_contract_marker_text(txt):
            return False
        if txt and len(txt) <= 6 and (w * h) <= 1400000 * 900000:
            return False
        return True

    return False


def is_background_preservable_shape(shape: Any, slide_width: Optional[int] = None, slide_height: Optional[int] = None) -> bool:
    """Heuristic: keep likely decorative/background shapes on failed template foundation.

    We preserve non-text freeform/autoshape/group/picture-like large decoration so the template theme survives,
    but remove writable text targets and content-bearing placeholders.
    """
    if shape is None:
        return False
    if getattr(shape, 'is_placeholder', False):
        return False
    if getattr(shape, 'has_text_frame', False) and _shape_text(shape):
        return False

    try:
        st = getattr(shape, 'shape_type', None)
    except Exception:
        st = None

    # groups are usually decorative wrappers in designer templates
    if st == MSO_SHAPE_TYPE.GROUP:
        return True
    if st in {MSO_SHAPE_TYPE.FREEFORM, MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.PICTURE}:
        return True

    if slide_width and slide_height:
        try:
            w = int(getattr(shape, 'width', 0) or 0)
            h = int(getattr(shape, 'height', 0) or 0)
            l = int(getattr(shape, 'left', 0) or 0)
            t = int(getattr(shape, 'top', 0) or 0)
        except Exception:
            return False
        cover = (w * h) / max(1, slide_width * slide_height)
        if cover >= 0.18 and l <= int(slide_width * 0.08) and t <= int(slide_height * 0.08):
            return True
    return False
