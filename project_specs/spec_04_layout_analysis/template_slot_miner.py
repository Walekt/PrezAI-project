# -*- coding: utf-8 -*-
from __future__ import annotations
from dataclasses import dataclass
from typing import Any, Dict, Iterable, List, Optional
import re
from pptx.enum.shapes import MSO_SHAPE_TYPE

PH_TITLE, PH_BODY, PH_CENTER_TITLE, PH_SUBTITLE, PH_OBJECT, PH_PICTURE = 1,2,3,4,7,18
PH_DATE, PH_SLIDE_NUMBER, PH_HEADER, PH_FOOTER = 16,13,14,15
FILLER_RE = re.compile(r"(lorem|ipsum|вставьте|введите|заголовок|подзаголовок|subtitle|slide title|name of presentation|click to add|содержание|оглавление|agenda|contents?)", re.I)
QUOTE_HINT_RE = re.compile(r'^(?:[«\"]|—|–)|(?:[»\"]\s*$)|\\bцитат', re.I)
def _walk_shapes(shapes: Iterable[Any]):
    for sh in shapes:
        yield sh
        try:
            if getattr(sh,'shape_type',None) == MSO_SHAPE_TYPE.GROUP:
                yield from _walk_shapes(sh.shapes)
        except Exception:
            pass

def _shape_area(sh: Any) -> int:
    try: return int(sh.width) * int(sh.height)
    except Exception: return 0

def _safe_text(sh: Any) -> str:
    if not getattr(sh,'has_text_frame',False): return ''
    try: return (sh.text_frame.text or '').strip()
    except Exception: return ''

def _is_service_placeholder(sh: Any) -> bool:
    if not getattr(sh,'is_placeholder',False): return False
    try: pt = int(sh.placeholder_format.type)
    except Exception: return False
    return pt in {PH_DATE, PH_SLIDE_NUMBER, PH_HEADER, PH_FOOTER, PH_PICTURE}

def _placeholder_role(sh: Any) -> Optional[str]:
    if not getattr(sh,'is_placeholder',False): return None
    try: pt = int(sh.placeholder_format.type)
    except Exception: return None
    if pt in (PH_TITLE, PH_CENTER_TITLE): return 'title'
    if pt == PH_SUBTITLE: return 'subtitle'
    if pt in (PH_BODY, PH_OBJECT): return 'body'
    if pt == PH_PICTURE: return 'picture'
    if pt in (PH_DATE, PH_SLIDE_NUMBER, PH_HEADER, PH_FOOTER): return 'service'
    return None

@dataclass
class TextSlot:
    shape: Any
    role: str
    score: float
    left: int; top: int; width: int; height: int; area: int
    is_placeholder: bool
    placeholder_type: Optional[int]
    sample_text: str
    def short(self) -> Dict[str, object]:
        return {'role': self.role, 'score': round(self.score,2), 'bbox': [self.left,self.top,self.width,self.height], 'ph': self.placeholder_type, 'text': self.sample_text[:80]}

def _infer_nonplaceholder_role(sh: Any, sw: int, sh_h: int) -> str:
    txt = _safe_text(sh)
    left, top = int(getattr(sh,'left',0) or 0), int(getattr(sh,'top',0) or 0)
    width, height = int(getattr(sh,'width',0) or 0), int(getattr(sh,'height',0) or 0)
    area = max(1,width*height); slide_area = max(1,sw*sh_h); ratio = area/float(slide_area)
    chars = len(re.sub(r"\s+", " ", txt))
    if top >= int(sh_h*0.80) and height <= int(sh_h*0.18): return 'footer'
    if txt and chars <= 220 and QUOTE_HINT_RE.search(txt): return 'quote'
    if top <= int(sh_h*0.30) and width >= int(sw*0.28):
        if chars <= 120 or FILLER_RE.search(txt): return 'title'
        return 'subtitle'
    if 0.12 <= ratio <= 0.45 and chars <= 260 and height >= int(sh_h*0.14):
        return 'quote'
    return 'body'

def mine_text_slots(slide: Any, include_empty: bool=True) -> List[TextSlot]:
    try:
        prs = slide.part.package.presentation_part.presentation
        sw, sh_h = int(prs.slide_width), int(prs.slide_height)
    except Exception:
        sw, sh_h = 13_333_333, 7_500_000
    out: List[TextSlot] = []
    for sh in _walk_shapes(slide.shapes):
        if not getattr(sh,'has_text_frame',False):
            continue
        txt = _safe_text(sh)
        if (not include_empty) and (not txt):
            continue
        if _is_service_placeholder(sh):
            continue
        left, top = int(getattr(sh,'left',0) or 0), int(getattr(sh,'top',0) or 0)
        width, height = int(getattr(sh,'width',0) or 0), int(getattr(sh,'height',0) or 0)
        area = _shape_area(sh)
        if area <= 0:
            continue
        is_ph = bool(getattr(sh,'is_placeholder',False))
        pt = None
        if is_ph:
            try: pt = int(sh.placeholder_format.type)
            except Exception: pt = None
        role = _placeholder_role(sh) or _infer_nonplaceholder_role(sh, sw, sh_h)
        if role in ('picture','service'):
            continue
        score = 0.0
        if is_ph: score += 5.0
        score += min(3.5, area/float(max(1,sw*sh_h))*8.0)
        if role == 'title':
            if top <= int(sh_h*0.25): score += 1.2
            if width >= int(sw*0.45): score += 0.8
            if txt and len(txt) <= 100: score += 0.5
        elif role == 'body':
            if top >= int(sh_h*0.18): score += 0.4
            if height >= int(sh_h*0.12): score += 0.6
        elif role in ('subtitle','quote'):
            score += 0.4
        elif role == 'footer':
            score -= 3.0
        if txt and FILLER_RE.search(txt): score += 0.4
        out.append(TextSlot(sh, role, score, left, top, width, height, area, is_ph, pt, txt))
    uniq=[]; seen=set()
    for s in out:
        try: k=id(s.shape._element)
        except Exception: k=id(s.shape)
        if k in seen: continue
        seen.add(k); uniq.append(s)
    return uniq

def pick_title_slot(slots: List[TextSlot]) -> Optional[TextSlot]:
    def _title_badness(s: TextSlot):
        # избегаем выбора большого body-блока как title
        txt = (s.sample_text or '').strip()
        chars = len(re.sub(r"\s+", " ", txt))
        words = len([w for w in re.split(r"\s+", txt) if w])
        penalty = 0.0
        if s.top > int(7_500_000 * 0.35):  # эвристика для std slide height
            penalty += 4.0
        if s.height > int(7_500_000 * 0.30):
            penalty += 3.0
        if chars > 140 or words > 18:
            penalty += 5.0
        if s.role == 'quote':
            penalty += 2.0
        return penalty

    titles=[s for s in slots if s.role=='title']
    if titles:
        titles.sort(key=lambda s:(_title_badness(s), -(2.5 if s.is_placeholder else 0), -s.score, s.top, s.left, -s.area))
        return titles[0]
    subs=[s for s in slots if s.role=='subtitle']
    if subs:
        subs.sort(key=lambda s:(_title_badness(s), -s.score, s.top, s.left, -s.area))
        return subs[0]
    others=[s for s in slots if s.role in {'body','quote'}]
    if not others: return None
    others.sort(key=lambda s:(_title_badness(s), s.top, -s.width, -s.area))
    return others[0]

def body_slots_sorted(slots: List[TextSlot], title_slot: Optional[TextSlot]=None) -> List[TextSlot]:
    out=[s for s in slots if s.role in {'body','subtitle','quote'}]
    if title_slot is not None:
        try: tid=id(title_slot.shape._element)
        except Exception: tid=id(title_slot.shape)
        out=[s for s in out if id(getattr(s.shape,'_element',s.shape)) != tid]
    if not out: return []
    max_area=max(s.area for s in out)
    max_h=max(s.height for s in out)
    filtered=[]
    for s in out:
        if s.role=='footer':
            continue
        if s.area < int(max_area*0.08) and s.height < int(max_h*0.55):
            continue
        filtered.append(s)
    if filtered: out=filtered
    out.sort(key=lambda s:(0 if s.is_placeholder else 1, s.left, s.top, -s.area))
    return out

def summarize_slots(slide: Any) -> Dict[str, object]:
    slots = mine_text_slots(slide, include_empty=True)
    t = pick_title_slot(slots)
    bs = body_slots_sorted(slots, t)
    return {'title': t.short() if t else None, 'bodies': [b.short() for b in bs], 'all': [s.short() for s in slots]}
