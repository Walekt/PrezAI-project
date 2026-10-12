# -*- coding: utf-8 -*-
"""Capacity Splitter v1 (patched, no-continuation mode)

Old behavior pre-split long slides into several continuation slides.
For the current workflow we keep one semantic slide whenever possible:
- do not create "(продолжение)" pages automatically
- do not cut text mid-word
- optionally compress long narrative text into a short bullet summary
"""

from __future__ import annotations

import json
import os
import re
from statistics import median
from typing import Any, Dict, List, Optional, Tuple


def _norm_ws(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip())


def _slide_text_payload(sl: Dict[str, Any]) -> Tuple[str, List[str]]:
    bullets = sl.get("bullets")
    if isinstance(bullets, list):
        bl = [str(x).strip() for x in bullets if str(x).strip()]
    else:
        bl = []

    content = sl.get("content")
    if isinstance(content, str) and content.strip():
        txt = content.strip()
    else:
        sc = sl.get("structured_content")
        if isinstance(sc, list) and sc:
            txt = "\n\n".join([str(x).strip() for x in sc if str(x).strip()]).strip()
        else:
            txt = ""
    return txt, bl


def _payload_len(sl: Dict[str, Any]) -> int:
    txt, bl = _slide_text_payload(sl)
    if bl:
        return sum(len(_norm_ws(x)) for x in bl)
    return len(_norm_ws(txt))


def _split_bullets_by_cap(bullets: List[str], cap: int) -> List[List[str]]:
    out: List[List[str]] = []
    cur: List[str] = []
    cur_len = 0
    for b in bullets:
        l = len(_norm_ws(b))
        if cur and cur_len + l > cap:
            out.append(cur)
            cur = [b]
            cur_len = l
        else:
            cur.append(b)
            cur_len += l
    if cur:
        out.append(cur)
    return out


def _split_text_by_cap(text: str, cap: int) -> List[str]:
    t = (text or "").strip()
    if not t:
        return []

    paras = [p.strip() for p in re.split(r"\n\s*\n", t) if p.strip()]
    if len(paras) > 1:
        out: List[str] = []
        buf: List[str] = []
        cur = 0
        for p in paras:
            l = len(_norm_ws(p))
            if buf and cur + l > cap:
                out.append("\n\n".join(buf).strip())
                buf = [p]
                cur = l
            else:
                buf.append(p)
                cur += l
        if buf:
            out.append("\n\n".join(buf).strip())
        return out

    sents = [s.strip() for s in re.split(r"(?<=[\.!?])\s+", _norm_ws(t)) if s.strip()]
    if len(sents) > 1:
        out: List[str] = []
        buf: List[str] = []
        cur = 0
        for s in sents:
            l = len(s)
            if buf and cur + l > cap:
                out.append(" ".join(buf).strip())
                buf = [s]
                cur = l
            else:
                buf.append(s)
                cur += l
        if buf:
            out.append(" ".join(buf).strip())
        return out

    return [t]


def _sentences(text: str) -> List[str]:
    t = _norm_ws(text)
    if not t:
        return []
    return [s.strip() for s in re.split(r"(?<=[\.!?])\s+|\s*;\s*", t) if s.strip()]

def _compact_text_to_bullets(text: str, max_items: int = 5) -> List[str]:
    sents = [s for s in _sentences(text) if len(s) >= 18]
    if not sents:
        t = _norm_ws(text)
        return [t] if t else []
    head = sents[:2]
    tail = sorted(sents[2:], key=len, reverse=True)
    out: List[str] = []
    seen = set()
    for s in head + tail:
        k = s.lower()
        if k in seen:
            continue
        seen.add(k)
        out.append(s)
        if len(out) >= max_items:
            break
    return out

def derive_global_body_capacity_from_profile(profile_path: str) -> Optional[int]:
    try:
        with open(profile_path, "r", encoding="utf-8") as f:
            prof = json.load(f)
    except Exception:
        return None
    if str(prof.get("version")) != "v3":
        return None
    caps: List[int] = []
    for s in prof.get("slides", []) or []:
        for slot in s.get("slots", []) or []:
            if str(slot.get("role")) != "BODY":
                continue
            mc = slot.get("max_chars")
            if isinstance(mc, int) and mc > 0:
                caps.append(int(mc))
    if not caps:
        return None
    c = int(median(caps))
    return int(max(220, min(c, 1600)))


def split_plan_slides_by_capacity(
    slides: List[Dict[str, Any]],
    *,
    profile_path: Optional[str] = None,
    fallback_cap: int = 720,
    overflow_ratio: float = 1.15,
) -> List[Dict[str, Any]]:
    """
    Legacy entry point kept for compatibility.

    New behavior:
    - never split one slide into several continuation slides
    - never cut text by raw character windows
    - if a narrative block is extremely long, compress it into 4–5 bullets
      and keep it as ONE slide
    """
    cap = None
    if profile_path and os.path.exists(profile_path):
        cap = derive_global_body_capacity_from_profile(profile_path)
    cap = int(cap or fallback_cap)

    out: List[Dict[str, Any]] = []
    for sl in slides:
        st = str(sl.get("slide_type") or "regular")
        if st in ("title", "section", "quote"):
            out.append(sl)
            continue

        payload_len = _payload_len(sl)
        txt, bl = _slide_text_payload(sl)

        # Списки не делим: пусть дальше сработает shrink-font.
        if bl:
            out.append(sl)
            continue

        # Только для очень длинного обычного текста делаем компактные тезисы.
        if txt and payload_len > int(cap * max(1.6, overflow_ratio + 0.45)):
            compact = _compact_text_to_bullets(txt, max_items=5)
            if compact:
                ns = dict(sl)
                ns["bullets"] = compact
                ns["content"] = ""
                if st not in ("text_image", "quote"):
                    ns["slide_type"] = "bullet_list"
                out.append(ns)
                continue

        out.append(sl)

    return out
