# -*- coding: utf-8 -*-
"""
Adaptive Template Mode (python-pptx)

Цель:
- Берём ПРОТОТИПНЫЕ слайды из PPTX (со smartart/фигурами/нестандартной сеткой)
- Для каждого контент-слайда (из плана) выбираем лучший прототип по структуре/объёму/картинке
- Дублируем выбранный прототип-слайд внутри того же файла (без COM)
- Заменяем только "контентные" тексты (placeholders + шаблонные тексты), не трогаем декоративные элементы
- Картинки меняем только в picture placeholder или в "примерной большой фотке" (по строгому правилу)
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List, Optional, Dict, Tuple, Any
import re
import math
import os
from copy import deepcopy

from pptx import Presentation
from pptx.slide import Slide
from pptx.shapes.base import BaseShape
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Pt

try:
    from PIL import Image
except Exception:  # pragma: no cover
    Image = None  # type: ignore
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

try:
    from project_specs.spec_04_layout_analysis.template_profiler_v1 import ensure_template_profile
except Exception:
    ensure_template_profile = None  # type: ignore

# v4.1 slot routing / style-preserving write
try:
    from project_specs.spec_04_layout_analysis.template_slot_miner import mine_text_slots, pick_title_slot, body_slots_sorted
    from project_specs.spec_05_rendering.style_preserving_writer import write_text_preserve_style, TextFitPolicy
except Exception:
    mine_text_slots = pick_title_slot = body_slots_sorted = None  # type: ignore
    write_text_preserve_style = None  # type: ignore
    TextFitPolicy = None  # type: ignore


# -------------------------
# Конфиг / эвристики
# -------------------------

TEMPLATE_TEXT_RE = re.compile(
    r"(lorem|ipsum|вставьте|введите|заголовок|подзаголовок|subtitle|slide title|name of presentation|click to add|your title|your text)",
    re.IGNORECASE,
)

TOC_TEXT_RE = re.compile(r"(оглавлени|содержани|agenda|contents|table of contents|outline)", re.IGNORECASE)

EXAMPLE_PIC_MIN_AREA_RATIO = 0.18
EXAMPLE_PIC_MAX_AREA_RATIO = 0.78

BASE_CAPACITY_CHARS = 900
BASE_AREA_RATIO = 0.30

EMU_PER_INCH = 914400

_SLIDE_MARKER_RE = re.compile(r"^\s*(?:\d+\s*[-–—.]?\s*)?(?:слайд|слад|slide)\b[\s.:,-]*", re.I)


def _debug_enabled() -> bool:
    return os.getenv("PREZAI_DEBUG", "0").strip().lower() in {"1", "true", "yes", "on"}


def _debug(msg: str) -> None:
    if not _debug_enabled():
        return
    line = f"[ADAPTIVE] {msg}"
    try:
        print(line)
    except Exception:
        pass
    path = (os.getenv("PREZAI_DEBUG_LOG") or "").strip()
    if path:
        try:
            with open(path, "a", encoding="utf-8") as f:
                f.write(line + "\n")
        except Exception:
            pass


def _normalize_title_and_blocks(title: str, blocks: List[str]) -> Tuple[str, List[str]]:
    t = re.sub(r"\s+", " ", (title or "").strip())
    bs = [str(b).strip() for b in (blocks or [])]
    if t:
        t = re.sub(r"^\s*\d+\s*(?:-|–|—)?\s*(?:й|th)?\s*(?:слайд|слад|slide)\b[\s.:,-]*", "", t, flags=re.I).strip()
    if t and len(t) >= 110 and not any(bs):
        bs = [t]
        words = t.split()
        picked = []
        cur_len = 0
        for w in words:
            add_len = len(w) if not picked else len(w) + 1
            if picked and (len(picked) >= 7 or cur_len + add_len > 72):
                break
            picked.append(w)
            cur_len += add_len
        t = " ".join(picked).strip() or t
    if re.fullmatch(r"(?i)(?:\d+\s*)?(?:слайд|слад|slide)", t.strip(" .:-")):
        t = ""
    return t, bs


# -------------------------
# Датаклассы
# -------------------------

@dataclass
class SlideSpec:
    title: str
    blocks: List[str]           # 1..4 блока текста (колонки)
    is_bullets: bool = False
    want_image: bool = False
    image_path: Optional[str] = None
    kind: str = "regular"       # title|regular|bullet_list|quote|text_image|two_texts|three_texts|four_texts|thanks


@dataclass
class ProtoSig:
    idx: int
    title_candidates: int
    body_candidates: int
    columns: int
    text_area_ratio: float
    has_picture_placeholder: bool
    has_rotated_candidates: bool
    is_title_only: bool
    toc_like: bool
    has_any_rotated_text: bool
    hint_text: str
    contract_type: str = "DEFAULT"
    contract_confidence: float = 0.0
    # Iteration-3: capacity hint from template_profile.json (median of BODY slot max_chars)
    body_capacity_chars: int = 0
    # Iteration-4: per-slot capacities for BODY-like containers (sorted, desc)
    body_slot_caps: List[int] = field(default_factory=list)


# -------------------------
# Общие хелперы
# -------------------------

def slide_area(prs: Presentation) -> int:
    return int(prs.slide_width) * int(prs.slide_height)

def shape_area(sh: BaseShape) -> int:
    try:
        return int(sh.width) * int(sh.height)
    except Exception:
        return 0

def area_ratio(prs: Presentation, sh: BaseShape) -> float:
    sa = slide_area(prs)
    return (shape_area(sh) / sa) if sa else 0.0


def _add_picture_contained(slide: Slide, img_path: str, left: int, top: int, width: int, height: int):
    if not img_path or not os.path.exists(img_path):
        return None
    try:
        box_left, box_top, box_w, box_h = int(left), int(top), max(1, int(width)), max(1, int(height))
        if Image is not None:
            with Image.open(img_path) as im:
                iw, ih = im.size
            if iw > 0 and ih > 0:
                scale = min(float(box_w) / float(iw), float(box_h) / float(ih))
                pic_w = max(1, int(round(iw * scale)))
                pic_h = max(1, int(round(ih * scale)))
                box_left = box_left + max(0, (box_w - pic_w) // 2)
                box_top = box_top + max(0, (box_h - pic_h) // 2)
                box_w, box_h = pic_w, pic_h
        return slide.shapes.add_picture(img_path, box_left, box_top, width=box_w, height=box_h)
    except Exception:
        return None


def shape_area_in2(sh: BaseShape) -> float:
    try:
        w = float(getattr(sh, "width", 0)) / EMU_PER_INCH
        h = float(getattr(sh, "height", 0)) / EMU_PER_INCH
        a = w * h
        return a if a > 0 else 0.0
    except Exception:
        return 0.0



def is_rotated(sh: BaseShape) -> bool:
    try:
        return hasattr(sh, "rotation") and abs(float(sh.rotation)) > 1e-3
    except Exception:
        return False

def is_vertical_text(sh: BaseShape) -> bool:
    if not getattr(sh, "has_text_frame", False):
        return False
    try:
        xml = sh._element.xml
        m = re.search(r'vert="([^"]+)"', xml)
        if not m:
            return False
        return m.group(1).lower() != "horz"
    except Exception:
        return False

def is_bad_text_container(sh: BaseShape) -> bool:
    return is_rotated(sh) or is_vertical_text(sh)

def has_template_text(sh: BaseShape) -> bool:
    if not getattr(sh, "has_text_frame", False):
        return False
    try:
        txt = (sh.text_frame.text or "").strip()
    except Exception:
        return False
    if not txt:
        return False
    return bool(TEMPLATE_TEXT_RE.search(txt))


def looks_like_title_box(prs: Presentation, sh: BaseShape) -> bool:
    """Эвристика: большой горизонтальный текстовый контейнер в верхней части."""
    if not getattr(sh, "has_text_frame", False):
        return False
    if not is_primary_text_container(sh):
        return False
    if is_bad_text_container(sh):
        return False
    try:
        sw = int(prs.slide_width)
        shh = int(prs.slide_height)
        top = int(sh.top)
        width = int(sh.width)
        height = int(sh.height)
    except Exception:
        return False

    if top > int(shh * 0.34):
        return False
    if width < int(sw * 0.35):
        return False
    if height > int(shh * 0.35):
        return False
    if area_ratio(prs, sh) < 0.035:
        return False
    return True


def looks_like_body_box(prs: Presentation, sh: BaseShape) -> bool:
    """Эвристика: текстовый контейнер для основного контента (даже если пустой)."""
    if not getattr(sh, "has_text_frame", False):
        return False
    if not is_primary_text_container(sh):
        return False
    if is_bad_text_container(sh):
        return False
    try:
        sw = int(prs.slide_width)
        shh = int(prs.slide_height)
        top = int(sh.top)
        width = int(sh.width)
        height = int(sh.height)
    except Exception:
        return False

    # не захватываем заголовок
    if top < int(shh * 0.18):
        return False
    # футеры и совсем низ
    if top > int(shh * 0.90):
        return False
    if top > int(shh * 0.78) and height < int(shh * 0.22):
        return False

    # базовые размеры
    if width < int(sw * 0.30) or height < int(shh * 0.10):
        if area_ratio(prs, sh) < 0.045:
            return False

    if area_ratio(prs, sh) < 0.035:
        return False
    return True

def iter_shapes(slide: Slide):
    """Рекурсивный обход shapes (включая вложенные GROUP)."""

    def walk(shapes):
        for sh in shapes:
            yield sh
            try:
                if getattr(sh, "shape_type", None) == MSO_SHAPE_TYPE.GROUP:
                    for sub in walk(sh.shapes):
                        yield sub
            except Exception:
                continue

    yield from walk(slide.shapes)


def token_set(s: str) -> set:
    toks = re.findall(r"[A-Za-zА-Яа-я0-9]+", (s or "").lower())
    return set(toks)

def jaccard(a: set, b: set) -> float:
    if not a or not b:
        return 0.0
    inter = len(a & b)
    uni = len(a | b)
    return inter / uni if uni else 0.0


# -------------------------
# Удаление слайда (XML)
# -------------------------

def delete_slide(prs: Presentation, index: int) -> None:
    sldIdLst = prs.slides._sldIdLst
    sldId = list(sldIdLst)[index]
    rId = sldId.rId
    try:
        prs.part.drop_rel(rId)
    except Exception:
        pass
    sldIdLst.remove(sldId)


# -------------------------
# Дублирование слайда (внутри того же файла)
# -------------------------

def duplicate_slide_in_same_prs(prs: Presentation, source_slide: Slide) -> Slide:
    """
    Дублирует слайд внутри одного Presentation.

    Важно:
    - internal rels копируем через relate_to(rel.target_part, ...)
    - external rels (URL/hyperlinks) копируем через relate_to_external(rel.target_ref, ...)
    - если какой-то rel не удаётся скопировать, мы его пропускаем и затем вычищаем
      "битые" rId-ссылки из XML, чтобы итоговый .pptx не требовал Repair в PowerPoint.
    """
    layout = source_slide.slide_layout
    new_slide = prs.slides.add_slide(layout)

    # 1) очистим spTree у нового слайда (оставим extLst если есть)
    spTree = new_slide.shapes._spTree
    for el in list(spTree):
        tag = el.tag.lower()
        if tag.endswith("}extlst"):
            continue
        spTree.remove(el)

    # 2) скопируем отношения (rels) с remap rId
    rid_map: Dict[str, str] = {}
    for rel in source_slide.part.rels.values():
        # layout/notes не переносим
        if rel.reltype in {RT.SLIDE_LAYOUT, RT.NOTES_SLIDE}:
            continue
        try:
            if getattr(rel, "is_external", False):
                new_rid = new_slide.part.relate_to_external(rel.target_ref, rel.reltype)
            else:
                new_rid = new_slide.part.relate_to(rel.target_part, rel.reltype)
            rid_map[rel.rId] = new_rid
        except Exception:
            # пропускаем проблемный rel, затем вычистим битые ссылки
            continue

    # 3) фон (p:bg) если задан на уровне slide
    try:
        src_bg = source_slide._element.xpath(".//p:cSld/p:bg", namespaces=source_slide._element.nsmap)
        if src_bg:
            dst_cSld = new_slide._element.xpath(".//p:cSld", namespaces=new_slide._element.nsmap)[0]
            for old in dst_cSld.xpath("./p:bg", namespaces=new_slide._element.nsmap):
                dst_cSld.remove(old)
            dst_cSld.insert(0, deepcopy(src_bg[0]))
    except Exception:
        pass

    RID_RE = re.compile(r"^rId\d+$")

    def scrub_broken_rids(new_el):
        # удаляем атрибуты, которые ссылаются на rId, которого нет в rid_map
        for node in new_el.iter():
            for k, v in list(node.attrib.items()):
                if isinstance(v, str) and RID_RE.match(v) and v not in rid_map:
                    del node.attrib[k]

    # 4) копируем shape XML и ремапим rId; затем вычищаем битые ссылки
    src_spTree = source_slide.shapes._spTree
    for el in list(src_spTree):
        tag = el.tag.lower()
        if tag.endswith("}extlst"):
            continue

        new_el = deepcopy(el)

        for node in new_el.iter():
            for k, v in list(node.attrib.items()):
                if isinstance(v, str) and v in rid_map:
                    node.attrib[k] = rid_map[v]

        scrub_broken_rids(new_el)

        spTree.insert_element_before(new_el, "p:extLst")

    return new_slide
# -------------------------
# Каталогизация прототип-слайдов
# -------------------------

def extract_hint_text(slide: Slide) -> str:
    parts: List[str] = []
    for sh in iter_shapes(slide):
        if not getattr(sh, "has_text_frame", False):
            continue
        try:
            t = (sh.text_frame.text or "").strip()
            if t:
                parts.append(t)
        except Exception:
            pass
    return " ".join(parts)[:2000]

def find_candidate_text_boxes(prs: Presentation, slide: Slide) -> Tuple[List[BaseShape], List[BaseShape]]:
    """Найти кандидаты под title/body на прототип-слайде.

    Важно: многие дизайнерские шаблоны используют НЕ placeholders, а обычные text-box'ы
    (часто пустые). Раньше такие контейнеры не находились, из-за чего adaptive-режим мог
    выбрать "title-only" прототип и в итоге не вставлять основной текст.
    """

    title_boxes: List[BaseShape] = []
    body_boxes: List[BaseShape] = []

    slide_h = int(prs.slide_height)

    for sh in iter_shapes(slide):
        if not getattr(sh, "has_text_frame", False):
            continue
        if not is_primary_text_container(sh):
            continue
        if is_bad_text_container(sh):
            continue

        ph_type = None
        if getattr(sh, "is_placeholder", False):
            try:
                ph_type = sh.placeholder_format.type
            except Exception:
                ph_type = None

        # 1) Явные placeholder'ы
        if ph_type == PP_PLACEHOLDER.TITLE:
            title_boxes.append(sh)
            continue
        if ph_type in {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE}:
            body_boxes.append(sh)
            continue

        # 2) Шаблонный текст ("lorem", "вставьте" и т.п.)
        if has_template_text(sh):
            try:
                if int(sh.top) < int(slide_h * 0.28):
                    title_boxes.append(sh)
                else:
                    body_boxes.append(sh)
            except Exception:
                body_boxes.append(sh)
            continue

        # 3) Пустые/примерные text-box'ы: определяем по геометрии (даже если текст пуст)
        try:
            raw_txt = (sh.text_frame.text or "").strip()
        except Exception:
            raw_txt = ""

        # title-кандидат (верхняя крупная область)
        if looks_like_title_box(prs, sh):
            if sh not in title_boxes:
                title_boxes.append(sh)
            continue

        # body-кандидат (центральная/нижняя область)
        if looks_like_body_box(prs, sh):
            if sh not in body_boxes:
                body_boxes.append(sh)
            continue

        # 4) В крайних случаях: если текст есть и контейнер большой — считаем body.
        if raw_txt and area_ratio(prs, sh) >= 0.06:
            if sh not in body_boxes:
                body_boxes.append(sh)

    # стабильный порядок
    title_boxes.sort(key=lambda x: (int(getattr(x, "top", 0)), -shape_area(x)))
    body_boxes.sort(key=lambda x: (int(getattr(x, "left", 0)), int(getattr(x, "top", 0)), -shape_area(x)))

    return title_boxes, body_boxes


def has_picture_placeholder(slide: Slide) -> bool:
    for sh in iter_shapes(slide):
        if getattr(sh, "is_placeholder", False):
            try:
                if sh.placeholder_format.type == PP_PLACEHOLDER.PICTURE:
                    return True
            except Exception:
                pass
    return False

def cluster_columns(prs: Presentation, boxes: List[BaseShape]) -> int:
    if not boxes:
        return 0
    xs = []
    for sh in boxes:
        try:
            xs.append(int(sh.left) + int(sh.width) / 2)
        except Exception:
            continue
    if not xs:
        return 0
    xs.sort()
    thr = int(prs.slide_width) * 0.12
    cols = 1
    last = xs[0]
    for x in xs[1:]:
        if x - last > thr:
            cols += 1
            last = x
    return max(1, min(cols, 4))

def build_prototype_signatures(
    prs: Presentation,
    profile_by_index: Optional[Dict[int, Dict[str, Any]]] = None,
) -> List[ProtoSig]:
    sigs: List[ProtoSig] = []
    sa = slide_area(prs)

    for i, slide in enumerate(prs.slides):
        title_boxes, body_boxes = find_candidate_text_boxes(prs, slide)
        cols = cluster_columns(prs, body_boxes)

        text_area = sum(shape_area(b) for b in body_boxes)
        text_ratio = (text_area / sa) if sa else 0.0

        # любой повернутый/вертикальный текст на слайде — красный флаг (обычно это спец. макет)
        any_bad_text = False
        for sh in iter_shapes(slide):
            if getattr(sh, "has_text_frame", False) and (is_rotated(sh) or is_vertical_text(sh)):
                any_bad_text = True
                break

        # "кандидаты" с повернутым текстом (placeholders или template-text)
        rotated_candidates = False
        for sh in iter_shapes(slide):
            if getattr(sh, "has_text_frame", False) and (is_rotated(sh) or is_vertical_text(sh)):
                if getattr(sh, "is_placeholder", False) or has_template_text(sh):
                    rotated_candidates = True
                    break

        is_title_only = (len(title_boxes) >= 1 and len(body_boxes) == 0)
        hint = extract_hint_text(slide)
        toc_like = bool(TOC_TEXT_RE.search(hint))

        ctype = "DEFAULT"
        cconf = 0.0
        bcap = 0
        bcaps: List[int] = []
        if profile_by_index and i in profile_by_index:
            try:
                meta = profile_by_index[i] or {}
                ctype = str(meta.get("contract_type") or "DEFAULT")
                cconf = float(meta.get("contract_confidence") or 0.0)
                bcap = int(meta.get("body_capacity_chars") or 0)
                bcaps = [int(x) for x in (meta.get("body_slot_caps") or []) if isinstance(x, int) or str(x).isdigit()]
            except Exception:
                pass

        sigs.append(
            ProtoSig(
                idx=i,
                title_candidates=len(title_boxes),
                body_candidates=len(body_boxes),
                columns=cols if body_boxes else 0,
                text_area_ratio=text_ratio,
                has_picture_placeholder=has_picture_placeholder(slide),
                has_rotated_candidates=rotated_candidates,
                is_title_only=is_title_only,
                toc_like=toc_like,
                has_any_rotated_text=any_bad_text,
                hint_text=hint,
                contract_type=ctype,
                contract_confidence=cconf,
                body_capacity_chars=int(bcap or 0),
                body_slot_caps=sorted([int(x) for x in bcaps if int(x) > 0], reverse=True),
            )
        )

    return sigs


# -------------------------
# Преобразование плана -> SlideSpec
# -------------------------

def spec_from_plan_slide(s: Dict[str, Any]) -> SlideSpec:
    st = (s.get("slide_type") or "regular").strip()
    title = (s.get("title") or "").strip()
    content = (s.get("content") or "").strip()
    bullets = s.get("bullets") or []
    structured = s.get("structured_content") or []
    img_path = s.get("image_path") or None

    is_bullets = (st == "bullet_list") or bool(bullets)
    want_image = (st == "text_image") or bool(img_path) or ("[IMG" in content)

    if bullets and not content:
        content = "\n".join(f"• {b}".strip() for b in bullets if str(b).strip())

    blocks: List[str] = []
    if st in ("two_texts", "three_texts", "four_texts") and structured:
        blocks = [str(x).strip() for x in structured if str(x).strip()]
    else:
        # если structured_content есть (хоть st другой) — тоже учитываем
        if structured:
            blocks = [str(x).strip() for x in structured if str(x).strip()]
        else:
            blocks = [content] if content else [""]

    # убрать маркеры картинок из текста
    blocks = [re.sub(r"\[IMG[^\]]*\]", "", b).strip() for b in blocks]
    title, blocks = _normalize_title_and_blocks(title, blocks)

    return SlideSpec(
        title=title,
        blocks=blocks,
        is_bullets=is_bullets,
        want_image=want_image,
        image_path=img_path,
        kind=st,
    )


def desired_contract_for_spec(spec: SlideSpec) -> Tuple[str, float]:
    """Rule-based contract preference for a content slide.

    Returns (contract_type, confidence). Confidence is used only to gate filtering.
    """
    t = (spec.title or "").lower()
    body = "\n".join(spec.blocks).lower()

    if any(k in t for k in ("содержание", "оглавление", "agenda", "table of contents", "contents")):
        return ("TOC", 0.85)
    if any(k in t for k in ("литература", "источники", "references", "literature", "bibliography")):
        return ("LITERATURE", 0.85)
    if any(k in t for k in ("вывод", "итог", "conclusion", "conclusions", "summary")):
        return ("CONCLUSIONS", 0.82)

    blocks = [b for b in (spec.blocks or []) if b.strip()]
    if len(blocks) == 2 or spec.kind == "two_texts":
        return ("PHASES_2", 0.78)

    if len(blocks) == 3:
        # если каждый блок относительно короткий — это часто "3 пункта"/"3 шага"
        if all(len(re.sub(r"\s+", " ", b)) <= 220 for b in blocks):
            return ("NUMBERED_3", 0.76)

    # bullets with clear 3 items
    if spec.is_bullets:
        items = [l.strip() for l in "\n".join(blocks).splitlines() if l.strip()]
        # убрать маркеры
        items = [re.sub(r"^([-•]|\d+[\)\.])\s+", "", x).strip() for x in items]
        items = [x for x in items if x]
        if len(items) == 3:
            return ("NUMBERED_3", 0.70)

    return ("DEFAULT", 0.0)


# -------------------------
# Влезаемость и авто-деление
# -------------------------

def estimate_capacity_chars(proto: ProtoSig) -> int:
    # Iteration-4: Prefer explicit per-slot capacities when available.
    try:
        caps = list(getattr(proto, "body_slot_caps", []) or [])
        if caps:
            # total capacity ~ sum of largest N slots (for multi-column layouts)
            n = int(getattr(proto, "columns", 1) or 1)
            n = max(1, min(n, len(caps)))
            total = int(sum(caps[:n]))
            return int(max(220, min(total, 3600)))
    except Exception:
        pass

    # Prefer explicit per-prototype capacity derived from template_profile.json (v3)
    try:
        if int(getattr(proto, "body_capacity_chars", 0) or 0) > 0:
            return int(proto.body_capacity_chars)
    except Exception:
        pass
    if proto.text_area_ratio <= 0.01:
        return 0
    scale = proto.text_area_ratio / BASE_AREA_RATIO
    return int(BASE_CAPACITY_CHARS * max(0.5, min(scale, 2.0)))

def split_text_to_n_parts(text: str, n: int, bullets: bool) -> List[str]:
    """Если у прототипа много колонок, а у нас 1 блок — аккуратно поделим."""
    text = (text or "").strip()
    if not text or n <= 1:
        return [text]

    if bullets:
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        # нормализуем маркеры
        items = []
        for l in lines:
            l = re.sub(r"^([-•]|\d+[\)\.])\s+", "", l).strip()
            if l:
                items.append(l)
        if not items:
            return [text]
        # распределим ПОСЛЕДОВАТЕЛЬНО (contiguous), чтобы не ломать смысл
        n = max(1, min(n, len(items)))
        step = int(math.ceil(len(items) / n))
        chunks = []
        for i in range(0, len(items), step):
            chunk = ["• " + x for x in items[i:i+step]]
            if chunk:
                chunks.append("\n".join(chunk).strip())
        return chunks

    # абзацы
    paras = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
    if len(paras) >= n:
        # балансируем по длине, сохраняя порядок
        total = sum(len(p) for p in paras)
        target = max(1, total // n)
        parts: List[str] = []
        buf: List[str] = []
        cur = 0
        for p in paras:
            if buf and cur + len(p) > target and len(parts) < n - 1:
                parts.append("\n\n".join(buf).strip())
                buf = [p]
                cur = len(p)
            else:
                buf.append(p)
                cur += len(p)
        if buf:
            parts.append("\n\n".join(buf).strip())
        return [x for x in parts if x]
    # предложения
    sents = re.split(r"(?<=[\.\!\?])\s+", text)
    if len(sents) < n:
        return [text]
    # Если предложений мало/текст связный — не режем без крайней необходимости.
    return [text]

def split_spec_if_needed(spec: SlideSpec, proto: ProtoSig) -> List[SlideSpec]:
    # v11: no automatic pagination / continuation slides in adaptive mode.
    # We keep the semantic slide intact and let later stages shrink or compact text.
    return [spec]

    def _norm_ws(s: str) -> str:
        return re.sub(r"\s+", " ", (s or "").strip())

    def _split_bullets_by_cap(lines: List[str], cap1: int) -> List[List[str]]:
        out: List[List[str]] = []
        cur: List[str] = []
        cur_len = 0
        for ln in lines:
            l = len(_norm_ws(ln))
            if cur and cur_len + l > cap1:
                out.append(cur)
                cur = [ln]
                cur_len = l
            else:
                cur.append(ln)
                cur_len += l
        if cur:
            out.append(cur)
        return out

    def _split_text_by_cap(text: str, cap1: int) -> List[str]:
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
                if buf and cur + l > cap1:
                    out.append("\n\n".join(buf).strip())
                    buf = [p]
                    cur = l
                else:
                    buf.append(p)
                    cur += l
            if buf:
                out.append("\n\n".join(buf).strip())
            return out
        sents = [s.strip() for s in re.split(r"(?<=[\.!\?])\s+", _norm_ws(t)) if s.strip()]
        if len(sents) > 1:
            out: List[str] = []
            buf: List[str] = []
            cur = 0
            for s in sents:
                l = len(s)
                if buf and cur + l > cap1:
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

    blocks = [b.strip() for b in spec.blocks if b.strip()]
    if not blocks:
        return [spec]

    contract_type = str(getattr(proto, "contract_type", "DEFAULT") or "DEFAULT")
    slot_caps: List[int] = list(getattr(proto, "body_slot_caps", []) or [])

    # Helper: build SlideSpec page
    def _mk(page_blocks: List[str], *, keep_image: bool) -> SlideSpec:
        return SlideSpec(
            title=spec.title,
            blocks=page_blocks,
            is_bullets=spec.is_bullets,
            want_image=(spec.want_image if keep_image else False),
            image_path=(spec.image_path if keep_image else None),
            kind=spec.kind,
        )

    # Contract-aware splitting.
    if contract_type == "PHASES_2" and len(slot_caps) >= 2:
        # Ensure 2 blocks.
        if len(blocks) == 1:
            blocks = split_text_to_n_parts(blocks[0], 2, bullets=spec.is_bullets)
        blocks = (blocks + [""] * 2)[:2]
        capA, capB = int(slot_caps[0]), int(slot_caps[1])

        if spec.is_bullets:
            a_lines = [l.strip() for l in blocks[0].splitlines() if l.strip()]
            b_lines = [l.strip() for l in blocks[1].splitlines() if l.strip()]
            a_chunks = _split_bullets_by_cap(a_lines, capA)
            b_chunks = _split_bullets_by_cap(b_lines, capB)
            pages = max(len(a_chunks), len(b_chunks), 1)
            out_specs: List[SlideSpec] = []
            for i in range(pages):
                pa = "\n".join(a_chunks[i]) if i < len(a_chunks) else ""
                pb = "\n".join(b_chunks[i]) if i < len(b_chunks) else ""
                out_specs.append(_mk([pa.strip(), pb.strip()], keep_image=(i == 0)))
            return out_specs

        a_chunks = _split_text_by_cap(blocks[0], capA) or [blocks[0]]
        b_chunks = _split_text_by_cap(blocks[1], capB) or [blocks[1]]
        pages = max(len(a_chunks), len(b_chunks), 1)
        out_specs = []
        for i in range(pages):
            pa = a_chunks[i] if i < len(a_chunks) else ""
            pb = b_chunks[i] if i < len(b_chunks) else ""
            out_specs.append(_mk([pa.strip(), pb.strip()], keep_image=(i == 0)))
        return out_specs

    if contract_type == "NUMBERED_3" and len(slot_caps) >= 3:
        # Ensure 3 blocks.
        if len(blocks) == 1:
            blocks = split_text_to_n_parts(blocks[0], 3, bullets=spec.is_bullets)
        blocks = (blocks + [""] * 3)[:3]
        caps3 = [int(slot_caps[i]) for i in range(3)]

        # Split each item independently and zip pages.
        item_chunks: List[List[str]] = []
        for it, cap1 in zip(blocks, caps3):
            if spec.is_bullets:
                lines = [l.strip() for l in it.splitlines() if l.strip()]
                parts = ["\n".join(x).strip() for x in _split_bullets_by_cap(lines, cap1)]
            else:
                parts = [x.strip() for x in _split_text_by_cap(it, cap1)]
            item_chunks.append([p for p in parts if p] or [it.strip()])

        pages = max(len(x) for x in item_chunks) if item_chunks else 1
        out_specs: List[SlideSpec] = []
        for i in range(pages):
            page_blocks = [
                (item_chunks[0][i] if i < len(item_chunks[0]) else ""),
                (item_chunks[1][i] if i < len(item_chunks[1]) else ""),
                (item_chunks[2][i] if i < len(item_chunks[2]) else ""),
            ]
            out_specs.append(_mk([b.strip() for b in page_blocks], keep_image=(i == 0)))
        return out_specs

    # DEFAULT / unknown contract: split by total capacity.
    body_text = "\n\n".join(blocks).strip()
    cap = estimate_capacity_chars(proto)
    if cap <= 0 or len(_norm_ws(body_text)) <= cap:
        return [spec]

    if spec.is_bullets:
        lines = [l.strip() for l in body_text.splitlines() if l.strip()]
        chunks = _split_bullets_by_cap(lines, cap)
        out_specs = []
        for i, ch in enumerate(chunks):
            out_specs.append(_mk(["\n".join(ch).strip()], keep_image=(i == 0)))
        return out_specs

    parts = _split_text_by_cap(body_text, cap)
    if len(parts) <= 1:
        return [spec]
    out_specs = []
    for i, p in enumerate(parts):
        out_specs.append(_mk([p.strip()], keep_image=(i == 0)))
    return out_specs


# -------------------------
# Скоринг и выбор прототипа
# -------------------------

def score_proto(spec: SlideSpec, proto: ProtoSig) -> float:
    """Скоринг "прототип -> контент".

    Критично: для обычных контентных слайдов НЕ выбираем прототипы без body-контейнеров,
    иначе получится ситуация "только заголовки" (как в присланной кумарной презентации).
    """

    # жёсткие исключения
    if spec.kind not in ("title", "thanks"):
        if proto.toc_like:
            return -1e9
        if proto.has_rotated_candidates:
            return -1e9
        # главный фикс: если под body нет контейнеров — прототип непригоден
        if proto.body_candidates <= 0:
            return -1e9

    # для title/thanks допускаем title-only, но всё равно не берём TOC-подобные
    if spec.kind in ("title", "thanks") and proto.toc_like:
        return -1e9

    desired_cols = min(max(len([b for b in spec.blocks if b.strip()]), 1), 4)

    # колонки
    if desired_cols == 1 and proto.columns in (2, 3, 4):
        col_pen = -0.6 * abs((proto.columns or 1) - desired_cols)
    else:
        col_pen = -1.8 * abs((proto.columns or 1) - desired_cols)

    # картинки
    img_score = 0.0
    if spec.want_image:
        img_score += 3.8 if proto.has_picture_placeholder else -1.2
    else:
        img_score += 0.6 if not proto.has_picture_placeholder else -0.2

    # влезаемость
    text_len = len(("\n\n".join(spec.blocks)).strip())
    cap = estimate_capacity_chars(proto)
    fit = 0.0
    if cap > 0:
        ratio = text_len / cap
        if ratio <= 1.0:
            fit += 2.0 - abs(1.0 - ratio) * 1.6
        else:
            fit += -3.2 * (ratio - 1.0)

    # слабый контекстный сигнал
    spec_tokens = token_set(spec.title + " " + " ".join(spec.blocks))
    proto_tokens = token_set(proto.hint_text)
    ctx = 1.2 * jaccard(spec_tokens, proto_tokens)

    # количество контейнеров под текст
    blocks_score = 0.0
    if proto.body_candidates >= desired_cols:
        blocks_score += 1.8 - 0.35 * max(0, proto.body_candidates - desired_cols)
    else:
        blocks_score -= 1.2 * (desired_cols - proto.body_candidates)

    # Day-2 improvement: do not aggressively choose dense/grid prototypes for single-block content.
    if desired_cols == 1 and spec.kind not in ('title', 'thanks'):
        if proto.body_candidates >= 4:
            blocks_score -= 2.2
        elif proto.body_candidates == 3:
            blocks_score -= 1.1
        if proto.contract_type in {'TOC', 'NUMBERED_3', 'PHASES_2', 'CONCLUSIONS'} and proto.contract_confidence >= 0.70:
            blocks_score -= 2.4
        slot_caps = list(getattr(proto, 'body_slot_caps', []) or [])
        if len(slot_caps) >= 3 and max(slot_caps[:3]) < 220:
            blocks_score -= 1.6

    # title/thanks предпочтения
    special = 0.0
    if spec.kind == "title":
        special += 2.8 if proto.is_title_only else 0.0
        special += 0.8 if proto.title_candidates > 0 else -1.2
        special -= 0.8 * max(0, proto.body_candidates - 1)
    if spec.kind == "thanks":
        special += 2.0 if proto.is_title_only else 0.0
        special += 0.6 if proto.title_candidates > 0 else -0.8
        special -= 0.6 * max(0, proto.body_candidates - 1)

    # мягкий общий штраф, если на слайде есть повернутые/вертикальные декоративные тексты
    bad_pen = -2.0 if proto.has_any_rotated_text else 0.0

    title_score = 0.4 if proto.title_candidates > 0 else -1.0

    return col_pen + img_score + fit + ctx + blocks_score + special + bad_pen + title_score


def choose_best_proto(spec: SlideSpec, protos: List[ProtoSig], used_penalty: Dict[int, int]) -> ProtoSig:
    desired, dconf = desired_contract_for_spec(spec)
    candidates = protos
    if desired != "DEFAULT" and dconf >= 0.72:
        filtered = [p for p in protos if p.contract_type == desired and p.contract_confidence >= 0.75]
        if filtered:
            candidates = filtered

    best = None
    best_score = -1e18
    for p in candidates:
        s = score_proto(spec, p)
        s -= 0.9 * used_penalty.get(p.idx, 0)
        if s > best_score:
            best_score = s
            best = p
    assert best is not None
    _debug(f"proto_choose title={spec.title[:42]!r} kind={spec.kind} desired={desired} idx={best.idx} contract={best.contract_type} conf={best.contract_confidence:.2f} score={best_score:.2f}")
    used_penalty[best.idx] = used_penalty.get(best.idx, 0) + 1
    return best

def peek_best_proto(spec: SlideSpec, protos: List[ProtoSig]) -> ProtoSig:
    """Выбрать лучший прототип без учёта used_penalty (без сайд-эффектов)."""
    desired, dconf = desired_contract_for_spec(spec)
    candidates = protos
    if desired != "DEFAULT" and dconf >= 0.72:
        filtered = [p for p in protos if p.contract_type == desired and p.contract_confidence >= 0.75]
        if filtered:
            candidates = filtered

    best = None
    best_score = -1e18
    for p in candidates:
        s = score_proto(spec, p)
        if s > best_score:
            best_score = s
            best = p
    assert best is not None
    return best



# -------------------------
# Заполнение слайда
# -------------------------

def clear_text_shape(sh: BaseShape) -> None:
    if not getattr(sh, "has_text_frame", False):
        return
    tf = sh.text_frame
    tf.clear()
    tf.text = ""

def set_text_in_shape(sh: BaseShape, text: str, bullets: bool) -> None:
    if not getattr(sh, "has_text_frame", False):
        return
    if write_text_preserve_style is not None:
        try:
            pol = TextFitPolicy() if TextFitPolicy is not None else None
            write_text_preserve_style(sh, text=text.strip(), bullets=bullets, is_title=False, policy=pol, enable_auto_fit=True)
            return
        except Exception:
            pass

    clear_text_shape(sh)
    tf = sh.text_frame
    tf.word_wrap = True

    if not text.strip():
        return

    if bullets:
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        items = []
        for l in lines:
            l = re.sub(r"^([-•]|\d+[\)\.])\s+", "", l).strip()
            if l:
                items.append(l)
        if not items:
            return
        p0 = tf.paragraphs[0]
        p0.text = items[0]
        p0.level = 0
        for it in items[1:]:
            p = tf.add_paragraph()
            p.text = it
            p.level = 0
    else:
        tf.text = text.strip()

def get_title_shape(prs: Presentation, slide: Slide) -> Optional[BaseShape]:
    try:
        if mine_text_slots is not None:
            slots = mine_text_slots(slide, include_empty=True)
            ts = pick_title_slot(slots) if pick_title_slot is not None else None
            if ts is not None:
                return ts.shape
    except Exception:
        pass
    for sh in iter_shapes(slide):
        if getattr(sh, "is_placeholder", False):
            try:
                if sh.placeholder_format.type == PP_PLACEHOLDER.TITLE and not is_bad_text_container(sh):
                    return sh
            except Exception:
                pass

    # fallback: шаблонный верхний textbox
    candidates = []
    for sh in iter_shapes(slide):
        if not getattr(sh, "has_text_frame", False):
            continue
        if is_bad_text_container(sh):
            continue
        if has_template_text(sh) or looks_like_title_box(prs, sh):
            candidates.append(sh)
    if not candidates:
        return None
    candidates.sort(key=lambda x: (int(getattr(x, "top", 10**9)), -shape_area(x)))
    return candidates[0]

def get_body_shapes(prs: Presentation, slide: Slide) -> List[BaseShape]:
    """Возвращает контейнеры под основной текст (body).

    В adaptive-режиме важно уметь находить body-области даже в дизайнах без placeholders
    (обычные text-box'ы, часто пустые). Если body не найти — текст на слайд не попадёт.
    """
    try:
        if mine_text_slots is not None:
            slots = mine_text_slots(slide, include_empty=True)
            ts = pick_title_slot(slots) if pick_title_slot is not None else None
            bslots = body_slots_sorted(slots, ts) if body_slots_sorted is not None else []
            if bslots:
                return [bs.shape for bs in bslots]
    except Exception:
        pass

    bodies: List[BaseShape] = []

    # 1) placeholders BODY/OBJECT/SUBTITLE
    for sh in iter_shapes(slide):
        if not getattr(sh, "has_text_frame", False):
            continue
        if is_bad_text_container(sh):
            continue
        if getattr(sh, "is_placeholder", False):
            try:
                t = sh.placeholder_format.type
                if t in {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE}:
                    bodies.append(sh)
            except Exception:
                pass

    # 2) любые текстовые контейнеры, похожие на body по геометрии
    for sh in iter_shapes(slide):
        if not getattr(sh, "has_text_frame", False):
            continue
        if is_bad_text_container(sh):
            continue
        if sh in bodies:
            continue

        # Явный шаблонный текст
        if has_template_text(sh):
            bodies.append(sh)
            continue

        # Пустой/примерный контейнер
        if looks_like_body_box(prs, sh):
            bodies.append(sh)
            continue

        # Крупный контейнер с текстом (пример контента в шаблоне)
        try:
            raw_txt = (sh.text_frame.text or "").strip()
        except Exception:
            raw_txt = ""
        if raw_txt and area_ratio(prs, sh) >= 0.06:
            bodies.append(sh)

    bodies.sort(key=lambda x: (int(getattr(x, "left", 0)), int(getattr(x, "top", 0)), -shape_area(x)))
    return bodies



def replace_picture_at_same_box(slide: Slide, old_pic: BaseShape, new_img_path: str) -> None:
    """Заменить PICTURE shape: вставить новую картинку в те же координаты и удалить старую."""
    try:
        left, top, width, height = old_pic.left, old_pic.top, old_pic.width, old_pic.height
        _add_picture_contained(slide, new_img_path, left, top, width, height)
        old_pic._element.getparent().remove(old_pic._element)
    except Exception:
        pass

def fill_slide(prs: Presentation, slide: Slide, spec: SlideSpec, proto: Optional[ProtoSig] = None) -> None:
    sw = int(prs.slide_width)
    sh = int(prs.slide_height)

    def looks_like_footer(shape: BaseShape) -> bool:
        try:
            top = int(shape.top)
            left = int(shape.left)
            width = int(shape.width)
            height = int(shape.height)
        except Exception:
            return False
        if top < int(sh * 0.78):
            return False
        if height > int(sh * 0.22):
            return False
        if width < int(sw * 0.18):
            return False
        return area_ratio(prs, shape) <= 0.08

    def looks_like_logo_text(shape: BaseShape, text_val: str) -> bool:
        try:
            if int(shape.top) > int(sh * 0.20):
                return False
            if int(shape.left) > int(sw * 0.40):
                return False
            if shape_area(shape) > int(sw * sh * 0.045):
                return False
        except Exception:
            return False
        t = (text_val or '').strip()
        if len(t) > 60:
            return False
        if re.search(r"\d", t):
            return False
        return True

    def is_service_placeholder(shape: BaseShape) -> bool:
        if not getattr(shape, 'is_placeholder', False):
            return False
        try:
            t = shape.placeholder_format.type
        except Exception:
            return False
        # даты/номер слайда/футер трогать нельзя
        return t in {PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.SLIDE_NUMBER, PP_PLACEHOLDER.FOOTER}

    # --- title
    title_shape = get_title_shape(prs, slide)

    # fallback: если на прототипе не найден контейнер под заголовок — создаём textbox сверху
    if title_shape is None and spec.title.strip():
        try:
            tb = slide.shapes.add_textbox(int(sw * 0.08), int(sh * 0.06), int(sw * 0.84), int(sh * 0.12))
            title_shape = tb
        except Exception:
            title_shape = None
    # sanity: если выбранный title-контейнер слишком низко, это чаще body, чем заголовок
    if title_shape is not None and spec.kind not in ("title", "thanks"):
        try:
            if int(getattr(title_shape, "top", 0)) > int(sh * 0.30):
                title_shape = None
                tb = slide.shapes.add_textbox(int(sw * 0.08), int(sh * 0.06), int(sw * 0.84), int(sh * 0.12))
                title_shape = tb
        except Exception:
            pass

    if title_shape and spec.title.strip():
        set_text_in_shape(title_shape, spec.title.strip(), bullets=False)

    # --- body
    body_shapes = get_body_shapes(prs, slide)
    # не даём body перезаписать заголовок (иногда slot-miner ошибочно выбирает один и тот же контейнер)
    if title_shape is not None and body_shapes:
        try:
            title_id = id(title_shape._element)
            body_shapes = [b for b in body_shapes if id(b._element) != title_id]
        except Exception:
            pass

    # Убираем мелкие label/caption/contract markers из body-targets.
    try:
        filtered_body_shapes = [b for b in body_shapes if not _is_bad_body_target(b)]
        if filtered_body_shapes:
            body_shapes = filtered_body_shapes
    except Exception:
        pass


    blocks = [b.strip() for b in spec.blocks if b.strip()]
    if not blocks:
        blocks = [""]

    # Contract-specific routing (Iteration-2):
    # If the template slide has a known contract, try to map blocks into the
    # intended sub-containers (e.g., numbered list with 3 items, 2 phases).
    contract_type = (proto.contract_type if proto else "DEFAULT")
    contract_conf = (proto.contract_confidence if proto else 0.0)

    def _shape_text_local(shape: BaseShape) -> str:
        try:
            return " ".join((shape.text_frame.text or "").split()).strip()
        except Exception:
            return ""

    def _should_keep_contract_label(shape: BaseShape, txt: str) -> bool:
        t = (txt or "").strip()

        if contract_type in {"NUMBERED_3", "TOC"}:
            if re.fullmatch(r"0?([1-9]|1\d|2\d)", t):
                try:
                    if area_ratio(prs, shape) <= 0.06:
                        return True
                except Exception:
                    return True

        if contract_type == "PHASES_2":
            if re.fullmatch(r"(?i)(phase|этап)\s*0?[1-9]\d*", t):
                return True

        return False

    def _is_bad_body_target(shape: BaseShape) -> bool:
        if not getattr(shape, "has_text_frame", False):
            return True
        if is_bad_text_container(shape):
            return True
        if is_service_placeholder(shape):
            return True
        try:
            if shape.shape_type in {MSO_SHAPE_TYPE.FREEFORM, MSO_SHAPE_TYPE.AUTO_SHAPE}:
                return True
        except Exception:
            pass

        txt = _shape_text_local(shape)

        if title_shape is not None:
            try:
                if id(shape._element) == id(title_shape._element):
                    return True
            except Exception:
                pass

        if looks_like_footer(shape):
            return True
        if looks_like_logo_text(shape, txt):
            return True
        if _should_keep_contract_label(shape, txt):
            return True

        try:
            if area_ratio(prs, shape) <= 0.010:
                return True
        except Exception:
            pass

        if txt and len(txt) <= 10:
            try:
                if area_ratio(prs, shape) <= 0.018:
                    return True
            except Exception:
                pass

        return False

    def _pick_safe_body_shape(shapes: List[BaseShape]) -> Optional[BaseShape]:
        if not shapes:
            return None
        cands = [s for s in shapes if not _is_bad_body_target(s)]
        if not cands:
            cands = [s for s in shapes if getattr(s, "has_text_frame", False)]
        if not cands:
            return None
        cands.sort(key=lambda s: shape_area(s), reverse=True)
        return cands[0]

    def _contract_fill_ok(ctype: str, targets: List[BaseShape], assign: List[str]) -> bool:
        nonempty = sum(1 for a in assign if str(a).strip())

        if ctype == "PHASES_2":
            return len(targets) >= 2 and nonempty >= 2

        if ctype == "NUMBERED_3":
            return len(targets) >= 3 and nonempty >= 3

        if ctype == "TOC":
            return len(targets) >= min(4, max(1, nonempty)) and nonempty >= 4

        if ctype == "CONCLUSIONS":
            return len(targets) >= 3 and nonempty >= 3

        return True

    def _find_number_labels() -> List[BaseShape]:
        nums = []
        for shx in iter_shapes(slide):
            if not getattr(shx, 'has_text_frame', False):
                continue
            if is_bad_text_container(shx):
                continue
            try:
                txt = (shx.text_frame.text or '').strip()
            except Exception:
                txt = ''
            if not txt:
                continue
            if re.fullmatch(r"0?([1-9]|1\d|2\d)", txt):
                # usually small label
                if area_ratio(prs, shx) <= 0.06:
                    nums.append(shx)
        nums.sort(key=lambda x: (int(getattr(x, 'top', 0)), int(getattr(x, 'left', 0))))
        return nums

    def _pair_label_to_textbox(label: BaseShape, candidates: List[BaseShape]) -> Optional[BaseShape]:
        try:
            ly = int(label.top)
            lh = int(label.height)
            lmid = ly + lh // 2
            lx = int(label.left)
        except Exception:
            return None
        best = None
        best_dist = 1e18
        for c in candidates:
            try:
                cx = int(c.left)
                cy = int(c.top)
                ch = int(c.height)
                cmid = cy + ch // 2
            except Exception:
                continue
            if cx <= lx:
                continue
            if abs(cmid - lmid) > int(sh * 0.18):
                continue
            dist = (cx - lx) + abs(cmid - lmid) * 0.6
            if dist < best_dist:
                best_dist = dist
                best = c
        return best

    if contract_type == "PHASES_2" and contract_conf >= 0.75:
        # two columns: prefer 2 largest body boxes
        if len(body_shapes) >= 2 and len(blocks) >= 2:
            # keep only first two content blocks
            blocks = blocks[:2]

    if contract_type == "NUMBERED_3" and contract_conf >= 0.75:
        # Map to 3 item textboxes to the right of numeric labels.
        nums = _find_number_labels()
        # candidates: body boxes excluding title, sorted
        cand = [b for b in body_shapes]
        paired: List[BaseShape] = []
        used_ids = set()
        for nlab in nums[:6]:
            tb = _pair_label_to_textbox(nlab, cand)
            if tb is not None and id(tb._element) not in used_ids:
                paired.append(tb)
                used_ids.add(id(tb._element))
            if len(paired) >= 3:
                break
        if len(paired) >= 3:
            body_shapes = paired[:3]
            if len(blocks) == 1:
                # try to split 1 block into 3 parts
                blocks = split_text_to_n_parts(blocks[0], 3, bullets=spec.is_bullets)
            blocks = (blocks + [""] * 3)[:3]

    if contract_type == "TOC" and contract_conf >= 0.80:
        # TOC uses multiple text boxes; if we only have one block, split into lines.
        if len(body_shapes) >= 2 and len(blocks) == 1:
            lines = [l.strip() for l in blocks[0].splitlines() if l.strip()]
            if not lines and spec.is_bullets:
                lines = [l.strip() for l in blocks[0].split('•') if l.strip()]
            if lines:
                blocks = lines

    # fallback: если в прототипе не нашли body-контейнеров, создаём textbox,
    # иначе контент может "потеряться" (получатся слайды только с заголовками).
    if not body_shapes and ("\n\n".join(blocks).strip()):
        try:
            left = int(sw * 0.08)
            top = int(sh * 0.24)
            width = int(sw * 0.84)
            height = int(sh * 0.66)
            if title_shape is not None:
                try:
                    top = int(title_shape.top + title_shape.height + int(sh * 0.04))
                    top = max(top, int(sh * 0.20))
                    top = min(top, int(sh * 0.55))
                    height = int(sh * 0.90) - top
                except Exception:
                    pass
            tb = slide.shapes.add_textbox(left, top, width, height)
            body_shapes = [tb]
        except Exception:
            body_shapes = []

    # Мысль не переносим и автоматически по колонкам не дробим.
    # Несколько body-контейнеров используем только для явно структурированных слайдов.
    if len(blocks) == 1 and body_shapes and len(body_shapes) >= 2:
        do_split = False
        if do_split:
            blocks = split_text_to_n_parts(blocks[0], min(len(body_shapes), 4), bullets=spec.is_bullets)

    # 1:1 если контейнеров хватает, иначе склеиваем
    if len(body_shapes) >= len(blocks) and 1 <= len(blocks) <= 4:
        assign = blocks
    else:
        assign = ["\n\n".join(blocks).strip()]

    targets = body_shapes[:len(assign)] if body_shapes else []

    if not _contract_fill_ok(contract_type, targets, assign):
        _debug(
            f"adaptive_fallback contract={contract_type} conf={contract_conf:.2f} targets={len(targets)} assign={len(assign)} body_shapes={len(body_shapes)}"
        )
        safe_body = _pick_safe_body_shape(body_shapes)
        joined = "\n\n".join([str(x).strip() for x in blocks if str(x).strip()]).strip()
        if safe_body is not None and joined:
            targets = [safe_body]
            assign = [joined]
        else:
            targets = body_shapes[:1] if body_shapes else []
            assign = [joined] if joined else []

    _debug(f"adaptive_fill contract={contract_type} targets={len(targets)} assign={len(assign)} title={spec.title[:42]!r}")
    for shx, block in zip(targets, assign):
        set_text_in_shape(shx, block, bullets=spec.is_bullets)

    # --- очистка старого текста (главное улучшение):
    # по ТЗ в режиме прототипов мы стараемся заменить ВЕСЬ контентный текст,
    # оставляя только сервисные/брендовые/футерные элементы.
    keep_el_ids = set()
    if title_shape is not None:
        keep_el_ids.add(id(title_shape._element))
    for shx in targets:
        keep_el_ids.add(id(shx._element))

    for shx in iter_shapes(slide):
        if not getattr(shx, 'has_text_frame', False):
            continue
        if is_bad_text_container(shx):
            # повернутый/вертикальный текст обычно декоративный — не трогаем
            continue
        if is_service_placeholder(shx):
            continue
        if id(shx._element) in keep_el_ids:
            continue

        txt = ''
        try:
            txt = (shx.text_frame.text or '').strip()
        except Exception:
            txt = ''
        if not txt:
            continue

        # сохраняем футеры/копирайт/логотип-текст
        if looks_like_footer(shx) and ('©' in txt or len(txt) <= 40):
            continue
        if looks_like_logo_text(shx, txt):
            continue

        # сохраняем служебные labels контракта:
        # 1/2/3, 01..06, Phase 01/02 и т.п.
        if _should_keep_contract_label(shx, txt):
            continue

        # Явные остатки шаблона/placeholder удаляем безусловно.
        if TEMPLATE_TEXT_RE.search(txt) or re.search(r"click to add|you can describe", txt, re.I):
            clear_text_shape(shx)
            continue

        # остальное считаем контентом прототипа и чистим
        clear_text_shape(shx)

    # --- картинки (сохраняем всё; меняем только если у нас есть image_path)
    if spec.image_path:
        inserted = False
        for shx in iter_shapes(slide):
            if getattr(shx, 'is_placeholder', False):
                try:
                    if shx.placeholder_format.type == PP_PLACEHOLDER.PICTURE:
                        shx.insert_picture(spec.image_path)
                        inserted = True
                        break
                except Exception:
                    pass

        # если placeholder нет, заменим "примерную большую фотку" (только PICTURE)
        if not inserted:
            candidates = []
            for shx in slide.shapes:
                if getattr(shx, 'shape_type', None) == MSO_SHAPE_TYPE.PICTURE:
                    ar = area_ratio(prs, shx)
                    if EXAMPLE_PIC_MIN_AREA_RATIO <= ar <= EXAMPLE_PIC_MAX_AREA_RATIO:
                        candidates.append((ar, shx))
            if candidates:
                candidates.sort(key=lambda x: x[0], reverse=True)
                _, old_pic = candidates[0]
                replace_picture_at_same_box(slide, old_pic, spec.image_path)
# -------------------------

def build_adaptive_from_plan(
    plan: Dict[str, Any],
    template_path: str,
    out_path: str,
    add_thanks: bool = False,
) -> None:
    prs = Presentation(template_path)

    profile_by_index: Optional[Dict[int, Dict[str, Any]]] = None
    if ensure_template_profile is not None:
        try:
            prof_path = ensure_template_profile(template_path, out_dir=os.path.dirname(out_path))
            import json
            with open(prof_path, 'r', encoding='utf-8') as f:
                prof = json.load(f)
            pb: Dict[int, Dict[str, Any]] = {}
            for sd in prof.get('slides', []) or []:
                try:
                    idx = int(sd.get('slide_index'))
                except Exception:
                    continue
                ctype = str(sd.get('contract_type') or 'DEFAULT')
                try:
                    cconf = float(sd.get('contract_confidence') or 0.0)
                except Exception:
                    cconf = 0.0
                caps: List[int] = []
                for sl in sd.get('slots', []) or []:
                    try:
                        if str(sl.get('role')) == 'BODY':
                            mc = sl.get('max_chars')
                            if isinstance(mc, int) and mc > 0:
                                caps.append(int(mc))
                    except Exception:
                        continue
                bcap = 0
                if caps:
                    caps_sorted = sorted(caps)
                    bcap = caps_sorted[len(caps_sorted)//2]
                pb[idx] = {
                    'contract_type': ctype,
                    'contract_confidence': float(cconf),
                    'body_capacity_chars': int(bcap),
                    'body_slot_caps': sorted([int(x) for x in caps if int(x) > 0], reverse=True),
                }
            profile_by_index = pb
        except Exception:
            profile_by_index = None

    protos = build_prototype_signatures(prs, profile_by_index=profile_by_index)

    original_proto_indices = [p.idx for p in protos]
    used_penalty: Dict[int, int] = {}

    slides = plan["slides"] if isinstance(plan, dict) and "slides" in plan else plan
    specs = [spec_from_plan_slide(s) for s in slides]

    # IMPORTANT: финальный "Спасибо" НЕ добавляется кодом.
    # Если он нужен — он должен быть в плане, пришедшем из нейросети/текста пользователя.
    if add_thanks:
        print("⚠️  add_thanks отключён политикой проекта. Игнорирую и продолжаю без добавления слайда.")

    for spec in specs:
        proto_for_cap = peek_best_proto(spec, protos)
        pieces = split_spec_if_needed(spec, proto_for_cap)
        _debug(f"adaptive_plan title={spec.title[:42]!r} kind={spec.kind} pieces={len(pieces)} cap_proto={proto_for_cap.idx} contract={proto_for_cap.contract_type}")

        for piece in pieces:
            chosen = choose_best_proto(piece, protos, used_penalty)
            src = prs.slides[chosen.idx]
            new_slide = duplicate_slide_in_same_prs(prs, src)
            fill_slide(prs, new_slide, piece, chosen)

    # удаляем исходные прототипные слайды
    for idx in sorted(original_proto_indices, reverse=True):
        if 0 <= idx < len(prs.slides):
            delete_slide(prs, idx)

    prs.save(out_path)
    _debug(f"adaptive_saved slides={len(prs.slides)} out={out_path}")
    try:
        from project_specs.spec_06_quality_assurance.qa_validator_v2 import print_validation_report as _print_validation_report_v2
        if os.getenv("PREZAI_QA_VALIDATE", "1").strip().lower() not in ("0", "false", "no"):
            _print_validation_report_v2(out_path, max_issues=80)
    except Exception as _e:
        _debug(f"adaptive_qa_unavailable err={_e}")
