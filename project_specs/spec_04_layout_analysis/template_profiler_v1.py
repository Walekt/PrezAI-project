"""template_profiler_v1.py

Iteration-1/2: automatic template profiling for any uploaded PPTX.

Goal:
- Extract a lightweight map of text/image containers from a template.
- Provide best-effort role hints (TITLE/BODY/UNKNOWN) using placeholder type,
  geometry, and sample text.
- Save as JSON to be reused as cache / debug artifact.

This profiler is intentionally conservative.

Iteration-2 addition:
- Infer a small set of "contract" slide types when confidence is high.
  This enables contract-based prototype selection in adaptive mode without
  full-blown auto-layout scoring.
"""

from __future__ import annotations

import json
import os
import hashlib
from dataclasses import dataclass, asdict
from typing import Any, Dict, List, Optional, Tuple

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER

import re

_RE_NUM = re.compile(r"^\s*0?([1-9]|1\d|2\d)\s*$")
_RE_PHASE = re.compile(r"^\s*(phase|этап)\s*0?[1-9]\d*\s*$", re.I)


def _emu_to_pt(v: int) -> float:
    return float(v) / 12700.0


def _safe_text(shape) -> str:
    try:
        if not getattr(shape, "has_text_frame", False):
            return ""
        t = (shape.text_frame.text or "").strip()
        return " ".join(t.split())
    except Exception:
        return ""


def _placeholder_role(shape) -> Optional[str]:
    try:
        if not shape.is_placeholder:
            return None
        pht = shape.placeholder_format.type
        if pht in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
            return "TITLE"
        if pht in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.CONTENT, PP_PLACEHOLDER.OBJECT):
            return "BODY"
        if pht == PP_PLACEHOLDER.SUBTITLE:
            return "SUBTITLE"
        return None
    except Exception:
        return None


def _role_heuristic(shape, slide_w_emu: int, slide_h_emu: int) -> str:
    ph_role = _placeholder_role(shape)
    if ph_role:
        return ph_role

    text = _safe_text(shape).lower()
    if any(k in text for k in ("table of contents", "agenda", "contents", "содержание", "оглавление")):
        return "TITLE"
    if any(k in text for k in ("conclusions", "вывод", "summary", "literature", "references")):
        return "TITLE"

    return "UNKNOWN"


@dataclass
class Slot:
    slot_id: str
    shape_id: int
    name: str
    role: str
    bbox_emu: Tuple[int, int, int, int]
    placeholder_type: Optional[str]
    sample_text: str
    font_pt: Optional[float] = None
    max_lines: Optional[int] = None
    max_chars: Optional[int] = None


def _extract_anchor_font_pt(shape) -> Optional[float]:
    try:
        if not getattr(shape, "has_text_frame", False):
            return None
        tf = shape.text_frame
        if not tf.paragraphs:
            return None
        p = tf.paragraphs[0]
        if p.runs:
            r = p.runs[0]
            sz = r.font.size
            if sz is not None:
                return float(sz.pt)
        sz2 = p.font.size
        if sz2 is not None:
            return float(sz2.pt)
    except Exception:
        return None
    return None


def _estimate_capacity_chars(bbox_emu: Tuple[int, int, int, int], font_pt: Optional[float]) -> Tuple[int, int]:
    _, _, w_emu, h_emu = bbox_emu
    w_pt = _emu_to_pt(int(w_emu))
    h_pt = _emu_to_pt(int(h_emu))
    fp = float(font_pt or 14.0)
    fp = max(9.0, min(fp, 40.0))
    chars_per_line = int(max(6.0, w_pt / (fp * 0.55)))
    max_lines = int(max(1.0, h_pt / (fp * 1.25)))
    max_chars = int(max(20, chars_per_line * max_lines))
    return max_lines, max_chars


def _shape_area_bbox(bbox: Tuple[int, int, int, int]) -> int:
    _, _, w, h = bbox
    return int(max(0, w)) * int(max(0, h))


def _text_len(t: str) -> int:
    return len(re.sub(r"\s+", " ", (t or "").strip()))


def _h_overlap_ratio(a: Tuple[int, int, int, int], b: Tuple[int, int, int, int]) -> float:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    a1, a2 = ax, ax + aw
    b1, b2 = bx, bx + bw
    inter = max(0, min(a2, b2) - max(a1, b1))
    denom = max(1, min(aw, bw))
    return inter / float(denom)


def _v_gap(a: Tuple[int, int, int, int], b: Tuple[int, int, int, int]) -> int:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    a_bot = ay + ah
    b_bot = by + bh
    if a_bot <= by:
        return by - a_bot
    if b_bot <= ay:
        return ay - b_bot
    return 0


def _is_small_number_label(slot: "Slot", slide_w: int, slide_h: int) -> bool:
    txt = (slot.sample_text or "").strip()
    if not txt or not _RE_NUM.match(txt):
        return False
    x, y, w, h = slot.bbox_emu
    return w <= int(slide_w * 0.14) and h <= int(slide_h * 0.12)


def _is_bottom_slide_counter(slot: "Slot", slide_w: int, slide_h: int) -> bool:
    txt = (slot.sample_text or "").strip()
    if not txt or not _RE_NUM.match(txt):
        return False
    x, y, w, h = slot.bbox_emu
    return y >= int(slide_h * 0.82) and w <= int(slide_w * 0.10) and h <= int(slide_h * 0.08)


def _is_phase_label(slot: "Slot") -> bool:
    txt = (slot.sample_text or "").strip()
    return bool(txt and _RE_PHASE.match(txt))


def _looks_like_item_title(slot: "Slot", slide_w: int, slide_h: int) -> bool:
    txt = (slot.sample_text or "").strip()
    x, y, w, h = slot.bbox_emu
    chars = _text_len(txt)
    if not txt or _is_small_number_label(slot, slide_w, slide_h) or _is_bottom_slide_counter(slot, slide_w, slide_h):
        return False
    return chars <= 40 and h <= int(slide_h * 0.08) and w >= int(slide_w * 0.25)


def _looks_like_body(slot: "Slot", slide_w: int, slide_h: int) -> bool:
    txt = (slot.sample_text or "").strip()
    chars = _text_len(txt)
    x, y, w, h = slot.bbox_emu
    area = _shape_area_bbox(slot.bbox_emu)

    if _is_bottom_slide_counter(slot, slide_w, slide_h):
        return False
    if _is_small_number_label(slot, slide_w, slide_h):
        return False

    if chars >= 36:
        return True
    if h >= int(slide_h * 0.09) and w >= int(slide_w * 0.20):
        return True
    if area >= int(slide_w * slide_h * 0.028):
        return True
    return False


def _looks_like_subtitle(slot: "Slot", slide_w: int, slide_h: int) -> bool:
    txt = (slot.sample_text or "").strip()
    chars = _text_len(txt)
    x, y, w, h = slot.bbox_emu

    if not txt:
        return False
    if _is_small_number_label(slot, slide_w, slide_h):
        return False
    if _is_bottom_slide_counter(slot, slide_w, slide_h):
        return False

    return chars <= 90 and h <= int(slide_h * 0.10) and w >= int(slide_w * 0.18)


def _pick_title_candidate(slots: List["Slot"], slide_w: int, slide_h: int) -> Optional["Slot"]:
    cands = []
    for s in slots:
        txt = (s.sample_text or "").strip()
        if not txt:
            continue
        if _is_small_number_label(s, slide_w, slide_h):
            continue
        if _is_bottom_slide_counter(s, slide_w, slide_h):
            continue
        x, y, w, h = s.bbox_emu
        chars = _text_len(txt)
        score = 0.0
        if y <= int(slide_h * 0.22):
            score += 4.0
        if w >= int(slide_w * 0.35):
            score += 2.0
        if chars <= 120:
            score += 1.2
        if h <= int(slide_h * 0.14):
            score += 0.8
        if any(k in txt.lower() for k in ("contents", "agenda", "conclusions", "literature", "analysis", "development", "оглавление", "вывод", "литература")):
            score += 2.0
        cands.append((score, -y, w, s))

    if not cands:
        return None
    cands.sort(key=lambda x: (-x[0], x[1], -x[2]))
    best = cands[0][3]
    if best.bbox_emu[1] > int(slide_h * 0.35):
        return None
    return best


def _refine_roles(slots: List["Slot"], slide_w: int, slide_h: int) -> None:
    if not slots:
        return

    # explicit special labels first
    for s in slots:
        txt = (s.sample_text or "").strip()
        if s.role == "UNKNOWN":
            if _is_bottom_slide_counter(s, slide_w, slide_h):
                s.role = "DECORATIVE"
            elif _is_small_number_label(s, slide_w, slide_h):
                s.role = "NUMBER_LABEL"
            elif _is_phase_label(s):
                s.role = "PHASE_LABEL"

    if not any(s.role == "TITLE" for s in slots):
        cand = _pick_title_candidate(slots, slide_w, slide_h)
        if cand is not None and cand.role in {"UNKNOWN", "SUBTITLE", "BODY"}:
            cand.role = "TITLE"

    # promote large text containers to BODY
    for s in slots:
        if s.role == "UNKNOWN" and _looks_like_body(s, slide_w, slide_h):
            s.role = "BODY"

    bodies = [s for s in slots if s.role == "BODY"]

    # short headings above bodies become SUBTITLE / ITEM_TITLE / TOC_TEXT
    for s in slots:
        if s.role != "UNKNOWN":
            continue
        txt = (s.sample_text or "").strip()
        if not txt:
            continue
        if not _looks_like_subtitle(s, slide_w, slide_h):
            continue

        best_body = None
        best_score = -1e9
        for b in bodies:
            overlap = _h_overlap_ratio(s.bbox_emu, b.bbox_emu)
            gap = _v_gap(s.bbox_emu, b.bbox_emu)
            if overlap < 0.55 or gap > int(slide_h * 0.12):
                continue
            score = overlap * 3.0 - gap / max(1.0, slide_h)
            if b.bbox_emu[1] >= s.bbox_emu[1] and score > best_score:
                best_score = score
                best_body = b

        if best_body is not None:
            low = txt.lower()
            if _looks_like_item_title(s, slide_w, slide_h):
                if any(k in low for k in ("hypothesis", "гипотез", "step", "шаг", "phase", "этап")):
                    s.role = "ITEM_TITLE"
                else:
                    s.role = "SUBTITLE"
            else:
                s.role = "SUBTITLE"

    # TOC-specific normalization: 01..06 + short section titles + short descriptions
    blob = " ".join((s.sample_text or "") for s in slots).lower()
    if any(k in blob for k in ("table of contents", "agenda", "contents", "оглавление", "содержание")):
        for s in slots:
            txt = (s.sample_text or "").strip()
            if _is_small_number_label(s, slide_w, slide_h):
                s.role = "TOC_INDEX"
            elif s.role in {"SUBTITLE", "TITLE"} and 2 <= _text_len(txt) <= 36 and txt.lower() not in ("table of contents", "agenda", "contents"):
                if s.bbox_emu[1] > int(slide_h * 0.20):
                    s.role = "TOC_TEXT"

    for s in slots:
        if s.role != "UNKNOWN":
            continue
        txt = (s.sample_text or "").strip()
        if not txt:
            s.role = "DECORATIVE"
            continue
        if _looks_like_body(s, slide_w, slide_h):
            s.role = "BODY"
        else:
            s.role = "DECORATIVE"


def _infer_contract(slots: List["Slot"]) -> Tuple[str, float]:
    texts = " ".join((s.sample_text or "") for s in slots).lower()

    if any(k in texts for k in ("table of contents", "agenda", "contents", "оглавление", "содержание")):
        return ("TOC", 0.96)

    if any(k in texts for k in ("literature", "references", "bibliography", "источники", "литература")):
        return ("LITERATURE", 0.93)

    if any(k in texts for k in ("conclusions", "summary", "вывод", "итог")):
        return ("CONCLUSIONS", 0.91)

    body_cnt = sum(1 for s in slots if s.role == "BODY")
    subtitle_cnt = sum(1 for s in slots if s.role in {"SUBTITLE", "ITEM_TITLE"})
    number_cnt = sum(1 for s in slots if s.role in {"NUMBER_LABEL", "TOC_INDEX"})
    phase_cnt = sum(1 for s in slots if s.role == "PHASE_LABEL")
    item_title_cnt = sum(1 for s in slots if s.role == "ITEM_TITLE")

    if phase_cnt >= 2 and body_cnt >= 2:
        return ("PHASES_2", 0.89)

    if number_cnt >= 3 and (body_cnt >= 3 or item_title_cnt >= 3):
        return ("NUMBERED_3", 0.87)

    if body_cnt >= 4 and subtitle_cnt >= 3:
        return ("CONCLUSIONS", 0.74)

    return ("DEFAULT", 0.0)


def build_template_profile(template_path: str) -> Dict[str, Any]:
    prs = Presentation(template_path)
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)

    slides_out: List[Dict[str, Any]] = []

    for si, slide in enumerate(prs.slides):
        text_shapes = []
        for shape in slide.shapes:
            if getattr(shape, "has_text_frame", False):
                txt = _safe_text(shape)
                if not txt and not getattr(shape, "is_placeholder", False):
                    continue
                role = _role_heuristic(shape, slide_w, slide_h)
                ph_type = None
                try:
                    if shape.is_placeholder:
                        ph_type = str(shape.placeholder_format.type)
                except Exception:
                    ph_type = None
                bbox = (int(shape.left), int(shape.top), int(shape.width), int(shape.height))
                font_pt = _extract_anchor_font_pt(shape)
                ml, mc = _estimate_capacity_chars(bbox, font_pt)
                text_shapes.append(
                    Slot(
                        slot_id=f"s{si}_sh{shape.shape_id}",
                        shape_id=int(shape.shape_id),
                        name=str(getattr(shape, "name", "")),
                        role=role,
                        bbox_emu=bbox,
                        placeholder_type=ph_type,
                        sample_text=txt[:120],
                        font_pt=font_pt,
                        max_lines=ml,
                        max_chars=mc,
                    )
                )

        _refine_roles(text_shapes, slide_w, slide_h)
        contract_type, contract_conf = _infer_contract(text_shapes)

        slides_out.append(
            {
                "slide_index": si,
                "contract_type": contract_type,
                "contract_confidence": contract_conf,
                "slots": [asdict(s) for s in text_shapes],
            }
        )

    return {
        "version": "v5",
        "template_path": os.path.basename(template_path),
        "slide_size_emu": {"w": slide_w, "h": slide_h},
        "slides": slides_out,
    }


def _file_hash(path: str) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()[:16]


def ensure_template_profile(template_path: str, *, out_dir: Optional[str] = None) -> str:
    if not out_dir:
        out_dir = os.path.dirname(os.path.abspath(template_path))
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(template_path))[0]
    prof_path = os.path.join(out_dir, f"{base}.{_file_hash(template_path)}.template_profile.json")
    if os.path.exists(prof_path):
        try:
            with open(prof_path, "r", encoding="utf-8") as f:
                existing = json.load(f)
            if str(existing.get("version")) == "v5":
                return prof_path
        except Exception:
            pass

    prof = build_template_profile(template_path)
    with open(prof_path, "w", encoding="utf-8") as f:
        json.dump(prof, f, ensure_ascii=False, indent=2)
    return prof_path
