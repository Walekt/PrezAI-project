# -*- coding: utf-8 -*-
"""Template Fill Controller (v4.4)

Centralizes:
- Template fill modes: replace_template / append / fill_existing
- Thanks slide policy: keep first/last; prefer template or AI
- Pre-clean of template filler text

This module is a thin orchestrator; the heavy lifting is still done in prezAI.py.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Dict, List, Optional

from pptx import Presentation

try:
    from project_specs.spec_04_layout_analysis.layout_capability_profiler_v2 import profile_slide, should_skip_for_content
except Exception:
    profile_slide = None  # type: ignore
    should_skip_for_content = None  # type: ignore


THANKS_RE = re.compile(r"(спасибо\s*за\s*вним|вопросы\??|thank\s+you|questions\??)", re.I)
FILLER_RE = re.compile(r"(lorem|ipsum|вставьте|введите|slide title|name of presentation|click to add|your title|your text|text_\d+|column_\d+|block_?\d+|блок\s*\d+)", re.I)


@dataclass
class FillSettings:
    fill_mode: str = "replace_template"  # replace_template|append|fill_existing
    layout_strategy: str = "balanced"  # balanced|coverage
    keep_template_thanks: bool = False


def is_thanks_text(text: str) -> bool:
    return bool(THANKS_RE.search((text or "").strip()))


def slide_is_thanks(slide) -> bool:
    texts = []
    for sh in getattr(slide, "shapes", []):
        if not getattr(sh, "has_text_frame", False):
            continue
        try:
            t = (sh.text_frame.text or "").strip()
        except Exception:
            t = ""
        if t:
            texts.append(t)
    return is_thanks_text(" ".join(texts))


def dedupe_thanks_in_prs(prs: Presentation) -> None:
    idxs = []
    for i, s in enumerate(prs.slides):
        try:
            if slide_is_thanks(s):
                idxs.append(i)
        except Exception:
            continue
    if len(idxs) <= 1:
        return
    keep_i = idxs[0]

    # delete from end
    for i in range(len(prs.slides) - 1, -1, -1):
        if i in idxs and i != keep_i:
            try:
                _delete_slide(prs, i)
            except Exception:
                pass


def _delete_slide(prs: Presentation, index: int) -> None:
    # Standard python-pptx delete hack
    slide_id_list = prs.slides._sldIdLst  # type: ignore
    slides = list(slide_id_list)
    slide_id_list.remove(slides[index])


def cleanup_filler_texts_on_slide(slide) -> None:
    for sh in getattr(slide, "shapes", []):
        if not getattr(sh, "has_text_frame", False):
            continue
        try:
            txt = (sh.text_frame.text or "").strip()
        except Exception:
            txt = ""
        if not txt:
            continue
        if FILLER_RE.search(txt):
            try:
                sh.text_frame.clear(); sh.text_frame.text = ""
            except Exception:
                try:
                    sh.text = ""
                except Exception:
                    pass


def template_slide_is_usable_for(plan_slide: Dict[str, Any], template_slide) -> bool:
    if profile_slide is None:
        return True
    try:
        prof = profile_slide(template_slide)
    except Exception:
        return True
    st = str(plan_slide.get("slide_type") or "regular")
    if should_skip_for_content is not None and should_skip_for_content(prof, st):
        return False
    return True
