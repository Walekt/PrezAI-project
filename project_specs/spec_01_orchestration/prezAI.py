# -*- coding: utf-8 -*-

import json
import math
import os
import re
import tempfile
import shutil
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from pptx import Presentation
from project_specs.spec_04_layout_analysis.adaptive_mode import build_adaptive_from_plan, duplicate_slide_in_same_prs  # NEW: adaptive prototype mode
from pptx.enum.shapes import MSO_SHAPE_TYPE
try:
    from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
except Exception:  # pragma: no cover
    MSO_AUTO_SHAPE_TYPE = None  # type: ignore
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.util import Inches, Pt

from docx import Document
try:
    from lxml import etree
except Exception:  # pragma: no cover
    etree = None  # type: ignore


try:
    from PIL import Image
except Exception:  # pragma: no cover
    Image = None  # type: ignore

from project_specs.spec_02_ai_and_planning.AI import generate_normalized_json_two_stage, parse_ai_response_to_slides, determine_slide_type
from project_specs.spec_03_source_ingest.docx_marker import mark_images_in_docx
from project_specs.spec_03_source_ingest.image_utils import extract_images_from_docx, cleanup_temp_images
from project_specs.spec_04_layout_analysis.text_target_policy import is_primary_text_container, is_background_preservable_shape

# v4.1 template-aware slot routing + style-preserving write
try:
    from project_specs.spec_04_layout_analysis.template_slot_miner import mine_text_slots, pick_title_slot, body_slots_sorted
    from project_specs.spec_05_rendering.style_preserving_writer import write_text_preserve_style, TextFitPolicy, split_long_title_to_title_and_lead
except Exception:
    mine_text_slots = pick_title_slot = body_slots_sorted = None  # type: ignore
    write_text_preserve_style = None  # type: ignore
    TextFitPolicy = None  # type: ignore
    split_long_title_to_title_and_lead = None  # type: ignore

try:
    from project_specs.spec_02_ai_and_planning.content_structurer_v2 import build_blocks_for_layout as v44_build_blocks_for_layout
except Exception:
    v44_build_blocks_for_layout = None  # type: ignore

# v4.4.1: robust multi-block filler for internet templates (4 cards / 2-per-card placeholders)
try:
    from project_specs.spec_05_rendering.multiblock_filler_v2 import group_text_shapes_into_cards, split_block_to_card_parts
except Exception:
    group_text_shapes_into_cards = None  # type: ignore
    split_block_to_card_parts = None  # type: ignore

try:
    from project_specs.spec_04_layout_analysis.layout_capability_profiler_v2 import profile_slide as profile_existing_slide, should_skip_for_content as should_skip_template_slide_for_content
except Exception:
    profile_existing_slide = None  # type: ignore
    should_skip_template_slide_for_content = None  # type: ignore

try:
    from project_specs.spec_05_rendering.template_fill_controller import dedupe_thanks_in_prs as _dedupe_thanks_slides_in_prs_v44
except Exception:
    _dedupe_thanks_slides_in_prs_v44 = None  # type: ignore

try:
    from project_specs.spec_05_rendering.gbs_slide_library import add_gbs_slide, choose_gbs_layout, predict_gbs_layout_goodness, choose_blank_layout_index
except Exception:
    add_gbs_slide = None  # type: ignore
    choose_gbs_layout = None  # type: ignore
    predict_gbs_layout_goodness = None  # type: ignore
    choose_blank_layout_index = None  # type: ignore


EMU_PER_INCH = 914400

_DEBUG_LOG_PATH: Optional[str] = None
_DEFAULT_TEXT_STYLE_CACHE: Optional[Dict[str, Any]] = None


def _debug_enabled() -> bool:
    return (os.getenv("PREZAI_DEBUG", "") or "").strip().lower() in {"1", "true", "yes", "on", "debug"}


def _debug_log(msg: str) -> None:
    global _DEBUG_LOG_PATH
    if not _debug_enabled():
        return
    line = f"[DEBUG] {msg}"
    try:
        if _DEBUG_LOG_PATH:
            with open(_DEBUG_LOG_PATH, "a", encoding="utf-8") as fh:
                fh.write(line + "\n")
        else:
            print(line)
    except Exception:
        pass


def _debug_init_for_output(output_pptx_path: str) -> None:
    global _DEBUG_LOG_PATH
    if not _debug_enabled():
        _DEBUG_LOG_PATH = None
        return
    try:
        _DEBUG_LOG_PATH = output_pptx_path + '.debug.log'
        with open(_DEBUG_LOG_PATH, 'w', encoding='utf-8') as fh:
            fh.write('PrezAI debug log\n')
        os.environ['PREZAI_DEBUG_LOG'] = _DEBUG_LOG_PATH
    except Exception:
        _DEBUG_LOG_PATH = None




def _slide_layout_name(slide: Any) -> str:
    try:
        return str(getattr(getattr(slide, 'slide_layout', None), 'name', '') or '').strip()
    except Exception:
        return ''


def _is_title_info(info: Dict[str, Any], *, position: Optional[int] = None, total: Optional[int] = None) -> bool:
    st = str(info.get('slide_type') or '').strip().lower()
    title = str(info.get('title') or '').strip().lower()
    content = str(info.get('content') or '').strip().lower()
    if st in {'title', 'cover'}:
        return True
    if position == 0:
        if re.search(r'(практик|отч[её]т|презентац|доклад|проект|исследован)', title + ' ' + content):
            return True
    return False


def _is_thanks_info(info: Dict[str, Any], *, position: Optional[int] = None, total: Optional[int] = None) -> bool:
    st = str(info.get('slide_type') or '').strip().lower()
    title = str(info.get('title') or '').strip().lower()
    content = str(info.get('content') or '').strip().lower()
    thanks_like = any(k in (title + ' ' + content) for k in ('спасибо', 'благодар', 'thank you', 'thanks', 'за внимание'))
    if st in {'thanks', 'thankyou', 'thank_you'} or thanks_like:
        return True
    if total is not None and position is not None and position == total - 1 and thanks_like:
        return True
    return False


def _extract_default_text_style(prs: Presentation) -> Dict[str, Any]:
    style: Dict[str, Any] = {}
    def _scan_shapes(shapes) -> bool:
        nonlocal style
        for sh in list(shapes):
            if not getattr(sh, 'has_text_frame', False):
                continue
            try:
                txt = (sh.text_frame.text or '').strip()
            except Exception:
                txt = ''
            if not txt and not getattr(sh, 'is_placeholder', False):
                continue
            try:
                paras = list(sh.text_frame.paragraphs or [])
            except Exception:
                paras = []
            for p in paras:
                runs = list(getattr(p, 'runs', []) or [])
                if not runs and txt:
                    runs = [None]
                for run in runs:
                    font = getattr(run, 'font', None) if run is not None else None
                    if font is None:
                        continue
                    try:
                        if getattr(font, 'name', None):
                            style['font_name'] = font.name
                    except Exception:
                        pass
                    try:
                        if getattr(font.color, 'rgb', None) is not None:
                            style['rgb'] = font.color.rgb
                    except Exception:
                        pass
                    try:
                        if getattr(font.color, 'theme_color', None) is not None:
                            style['theme_color'] = font.color.theme_color
                    except Exception:
                        pass
                    if style.get('rgb') is not None or style.get('theme_color') is not None:
                        return True
        return False

    try:
        for s in prs.slides:
            if _scan_shapes(getattr(s, 'shapes', [])):
                return style
    except Exception:
        pass
    try:
        for layout in prs.slide_layouts:
            if _scan_shapes(getattr(layout, 'shapes', [])):
                return style
    except Exception:
        pass
    return style


def _apply_default_text_style_to_slide(slide: Any, style: Optional[Dict[str, Any]], explicit_font: Optional[str] = None) -> None:
    style = dict(style or {})
    font_name = (explicit_font or '').strip()
    if font_name and font_name.lower() in {'auto', 'theme', 'default'}:
        font_name = ''
    if not font_name:
        font_name = str(style.get('font_name') or '').strip()
    if not font_name:
        return
    # ВАЖНО: не перекрашиваем весь deck в один цвет.
    for sh in _walk_shapes(slide.shapes):
        if not getattr(sh, 'has_text_frame', False):
            continue
        try:
            paragraphs = list(sh.text_frame.paragraphs or [])
        except Exception:
            paragraphs = []
        for p in paragraphs:
            runs = list(getattr(p, 'runs', []) or [])
            for run in runs:
                try:
                    run.font.name = font_name
                except Exception:
                    pass

def _apply_default_text_style_to_presentation(prs: Presentation) -> None:
    global _DEFAULT_TEXT_STYLE_CACHE
    style = dict(_DEFAULT_TEXT_STYLE_CACHE or {})
    if not style:
        try:
            style = _extract_default_text_style(prs)
        except Exception:
            style = {}
        _DEFAULT_TEXT_STYLE_CACHE = style or {}
    if not style:
        return
    explicit_font = os.getenv('PREZAI_FONT_FAMILY', 'auto')
    for s in prs.slides:
        _apply_default_text_style_to_slide(s, style, explicit_font=explicit_font)


def _cooldown_layout_candidates(ranked: List[Tuple[int, float]], recent_indices: Optional[List[int]] = None, *, hard_window: int = 3) -> List[Tuple[int, float]]:
    recent_indices = list(recent_indices or [])
    if not ranked:
        return ranked
    blocked = set(int(x) for x in recent_indices[-hard_window:])
    non_blocked = [x for x in ranked if int(x[0]) not in blocked]
    return non_blocked if non_blocked else ranked

def _extract_doc_title(docx_path: str) -> str:
    """Достаём заголовок документа для титульного слайда.

    Правило:
    - сначала ищем стиль Title/Heading*;
    - иначе берём первый непустой абзац;
    - иначе fallback на имя файла.
    """
    try:
        doc = Document(docx_path)
        # 1) title/heading
        for p in doc.paragraphs:
            t = (p.text or "").strip()
            if not t:
                continue
            style = (p.style.name or "") if p.style else ""
            st = style.lower()
            if st == "title" or st.startswith("heading"):
                return t
        # 2) first non-empty
        for p in doc.paragraphs:
            t = (p.text or "").strip()
            if t:
                return t
    except Exception:
        pass
    return Path(docx_path).stem


def _looks_like_category(s: str) -> bool:
    """Эвристика: короткая категория/тег вместо темы (для титульника)."""
    t = (s or "").strip()
    if not t:
        return False
    if len(t) > 22:
        return False
    # 1-2 слова, без знаков препинания
    words = re.findall(r"[A-Za-zА-Яа-яЁё]+", t)
    if not (1 <= len(words) <= 2):
        return False
    if re.search(r"[\.:;!\?\-—]", t):
        return False
    return True


def _is_thanks_like_slide_dict(s: Dict[str, Any]) -> bool:
    parts: List[str] = []
    for key in ("title", "content", "notes"):
        v = s.get(key)
        if isinstance(v, str) and v.strip():
            parts.append(v)
    for key in ("bullets", "structured_content"):
        v = s.get(key)
        if isinstance(v, list):
            parts.extend([str(x) for x in v if str(x).strip()])
    blob = " ".join(parts).lower()
    return ("спасибо за внимание" in blob) or ("thank you" in blob) or ("thanks for" in blob)


def _prune_duplicate_thanks_in_plan(slides: List[Dict[str, Any]], keep: str = "first") -> List[Dict[str, Any]]:
    if not slides:
        return slides
    thanks_idx = [i for i, s in enumerate(slides) if isinstance(s, dict) and _is_thanks_like_slide_dict(s)]
    if len(thanks_idx) <= 1:
        return slides
    keep_i = thanks_idx[0] if str(keep).lower() == "first" else thanks_idx[-1]
    out: List[Dict[str, Any]] = []
    for i, s in enumerate(slides):
        if i in thanks_idx and i != keep_i:
            continue
        out.append(s)
    return out


def _normalize_thanks_slides(slides: List[Dict[str, Any]], keep: Optional[str] = None) -> List[Dict[str, Any]]:
    """Нормализация thank-you слайдов в плане.

    ВАЖНО: этот проект больше НЕ добавляет thank-you слайд программно.
    Если он нужен — модель/пользователь должны явно указать его в тексте.

    Здесь только удаляем дубликаты (если они есть).
    """
    if not slides:
        return slides
    keep_policy = (keep or 'first').strip().lower()
    return _prune_duplicate_thanks_in_plan(list(slides), keep=('last' if keep_policy == 'last' else 'first'))


def _shape_area_in2(shape: Any) -> float:
    try:
        w = float(getattr(shape, "width", 0)) / EMU_PER_INCH
        h = float(getattr(shape, "height", 0)) / EMU_PER_INCH
        a = w * h
        return a if a > 0 else 0.0
    except Exception:
        return 0.0



def _split_list_contiguous(items: List[str], n: int) -> List[List[str]]:
    if n <= 1 or len(items) <= 1:
        return [items]
    n = max(1, min(n, len(items)))
    step = int(math.ceil(len(items) / n))
    out: List[List[str]] = []
    for i in range(0, len(items), step):
        out.append(items[i:i+step])
    return out


def _split_text_to_n_parts(text: str, n: int) -> List[str]:
    """Аккуратно делим текст на n частей (по абзацам/предложениям) с сохранением порядка."""
    t = (text or "").strip()
    if not t or n <= 1:
        return [t]

    paras = [p.strip() for p in re.split(r"\n\s*\n", t) if p.strip()]
    if len(paras) >= n:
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

    sents = [s.strip() for s in re.split(r"(?<=[\.!\?])\s+", t) if s.strip()]
    if len(sents) < n:
        return [t]
    total = sum(len(s) for s in sents)
    target = max(1, total // n)
    parts: List[str] = []
    buf: List[str] = []
    cur = 0
    for s in sents:
        if buf and cur + len(s) > target and len(parts) < n - 1:
            parts.append(" ".join(buf).strip())
            buf = [s]
            cur = len(s)
        else:
            buf.append(s)
            cur += len(s)
    if buf:
        parts.append(" ".join(buf).strip())
    return [p for p in parts if p]


def _split_text_units(text: str) -> List[str]:
    raw = (text or "").strip()
    if not raw:
        return []
    paras = [p.strip() for p in re.split(r"\n\s*\n", raw) if p.strip()]
    units: List[str] = []
    if len(paras) >= 2:
        for p in paras:
            ss = [x.strip() for x in re.split(r"(?<=[\.!\?])\s+", re.sub(r"\s+", " ", p)) if x.strip()]
            units.extend(ss or [p])
    else:
        units = [x.strip() for x in re.split(r"(?<=[\.!\?])\s+", re.sub(r"\s+", " ", raw)) if x.strip()]
    return units or [re.sub(r"\s+", " ", raw)]


def _balanced_chunks_from_units(units: List[str], n: int) -> List[str]:
    units = [str(u).strip() for u in (units or []) if str(u).strip()]
    if not units:
        return []
    if n <= 1:
        return [" ".join(units).strip()]
    n = max(1, min(n, len(units)))
    total = sum(max(1, len(u)) for u in units)
    target = max(1, total // n)
    out: List[str] = []
    buf: List[str] = []
    cur = 0
    for i, u in enumerate(units):
        remaining_units = len(units) - i - 1
        remaining_slots = n - len(out) - 1
        should_break = buf and cur + len(u) > target and len(out) < n - 1 and remaining_units >= remaining_slots
        if should_break:
            out.append(" ".join(buf).strip())
            buf = [u]
            cur = len(u)
        else:
            buf.append(u)
            cur += len(u)
    if buf:
        out.append(" ".join(buf).strip())
    return [x for x in out if x]




def _chunk(items: List[str], groups: int) -> List[List[str]]:
    """Разбивает список на почти равные группы с сохранением порядка."""
    seq = [x for x in (items or []) if str(x).strip()]
    if not seq:
        return []
    g = max(1, int(groups or 1))
    if g <= 1:
        return [seq]
    g = min(g, len(seq))

    base = len(seq) // g
    extra = len(seq) % g
    out: List[List[str]] = []
    start = 0
    for i in range(g):
        size = base + (1 if i < extra else 0)
        if size <= 0:
            continue
        part = seq[start:start + size]
        if part:
            out.append(part)
        start += size
    if start < len(seq):
        tail = seq[start:]
        if tail:
            if out:
                out[-1].extend(tail)
            else:
                out = [tail]
    return out

def _build_full_text_chunks(content: str, bullets: List[str], structured: List[str], n: int) -> List[str]:
    """Сохраняет весь текст и распределяет его по всем доступным блокам.

    Не режет полуслово и не добавляет раннее многоточие. Сначала равномерный split,
    затем shrink-font в writer'е, а уже потом верхний уровень может решить вопрос
    с continuation slide.
    """
    n = max(1, int(n or 1))
    if n <= 1:
        if bullets:
            return ["\n".join([str(x).strip() for x in bullets if str(x).strip()])]
        if structured:
            return ["\n\n".join([str(x).strip() for x in structured if str(x).strip()])]
        return [(content or "").strip()]

    if structured:
        blocks = [str(x).strip() for x in structured if str(x).strip()]
        if len(blocks) >= n:
            return _balanced_chunks_from_units(blocks, n)
        units: List[str] = []
        for b in blocks:
            units.extend(_split_text_units(b))
        chunks = _balanced_chunks_from_units(units, n)
        return chunks if chunks else blocks[:n]

    if bullets:
        items = [str(x).strip() for x in bullets if str(x).strip()]
        if not items:
            return []
        groups = _chunk(items, min(n, len(items)))
        return ["\n".join(group).strip() for group in groups if group]

    units = _split_text_units(content)
    chunks = _balanced_chunks_from_units(units, n)
    return chunks if chunks else _split_text_to_n_parts(content, n)


# -----------------------------
# Утилиты чтения DOCX
# -----------------------------

def _docx_sections(docx_path: str, include_tables: bool = True) -> List[Tuple[str, str]]:
    """
    Достаёт секции по Heading* и сохраняет порядок paragraph/table.
    Таблицы сериализуются строками через " | ", чтобы их не терять на этапе планирования.
    Если include_tables=False, таблицы полностью пропускаются.
    """
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph

    doc = Document(docx_path)
    sections: List[Tuple[str, List[str]]] = []
    cur_title = ""
    cur: List[str] = []
    table_counter = 0

    def flush():
        nonlocal cur_title, cur
        text = "\n".join([p.strip() for p in cur if p.strip()]).strip()
        if text:
            title = cur_title.strip() or "Раздел"
            sections.append((title, text.splitlines()))
        cur_title = ""
        cur = []

    def iter_block_items(parent):
        parent_elm = parent.element.body
        for child in parent_elm.iterchildren():
            if isinstance(child, CT_P):
                yield DocxParagraph(child, parent)
            elif isinstance(child, CT_Tbl):
                yield DocxTable(child, parent)

    def table_to_text(tbl: Any) -> str:
        nonlocal table_counter
        rows = _docx_table_rows(tbl)
        if not rows:
            return ""
        table_counter += 1
        return _serialize_table_rows_for_prompt(rows, table_counter)

    for block in iter_block_items(doc):
        if isinstance(block, DocxParagraph):
            t = (block.text or "").strip()
            if not t:
                continue
            style = (block.style.name or "") if block.style else ""
            if style.lower().startswith("heading"):
                flush()
                cur_title = t
            else:
                cur.append(t)
        else:
            if not include_tables:
                continue
            tbl_text = table_to_text(block)
            if tbl_text:
                cur.append(tbl_text)

    flush()

    if not sections:
        all_text = []
        for block in iter_block_items(doc):
            if isinstance(block, DocxParagraph):
                if (block.text or "").strip():
                    all_text.append((block.text or "").strip())
            else:
                if not include_tables:
                    continue
                tbl_text = table_to_text(block)
                if tbl_text:
                    all_text.append(tbl_text)
        text = "\n".join(all_text).strip()
        if text:
            sections = [("Текст", text.splitlines())]

    return [(title, "\n".join(lines).strip()) for title, lines in sections]


def _docx_table_rows(tbl: Any) -> List[List[str]]:
    rows: List[List[str]] = []
    try:
        for row in tbl.rows:
            cells: List[str] = []
            for cell in row.cells:
                txt_parts = []
                for p in getattr(cell, "paragraphs", []) or []:
                    pt = re.sub(r"\s+", " ", str(getattr(p, "text", "") or "")).strip()
                    if pt:
                        txt_parts.append(pt)
                cell_text = " ".join(txt_parts).strip()
                cells.append(cell_text)
            if any(cells):
                rows.append(cells)
    except Exception:
        rows = []
    max_cols = max((len(r) for r in rows), default=0)
    if max_cols < 2:
        return []
    out: List[List[str]] = []
    for r in rows:
        cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in r]
        if len(cells) < max_cols:
            cells.extend([""] * (max_cols - len(cells)))
        elif len(cells) > max_cols:
            cells = cells[:max_cols]
        if any(cells):
            out.append(cells)
    return out if len(out) >= 2 else []


def _looks_like_table_text_dump(text: Any, rows: Optional[List[List[str]]] = None) -> bool:
    txt = re.sub(r"\s+", " ", str(text or "")).strip()
    if not txt:
        return False
    # Машинный дубль таблицы обычно выглядит как "Содержание таблицы: A | B | C. 1 | ..."
    # и не должен попадать в обычный текстовый блок рядом с таблицей.
    pipe_count = txt.count('|')
    if pipe_count >= 3 and len(txt) >= 25:
        return True
    if rows:
        flat = [str(c).strip() for r in rows for c in r if str(c).strip()]
        if len(flat) >= 4:
            hits = sum(1 for c in flat[:16] if c and c in txt)
            return hits >= min(6, max(4, len(flat[:16]) // 2))
    return False


def _repair_false_table_flags_and_dumps(slides: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    for s in slides:
        rows = _normalize_table_rows(s.get('table_data'))
        has_images = bool(_unique_existing_image_paths(s) or _marker_nums_from_slide_payload(s))
        if not rows:
            # Если таблицы реально нет, но ИИ/маркер проставил table/gbs_table_required,
            # слайд не должен уходить в табличный GBS. Это особенно важно для слайдов
            # с картинками: там нужен image-layout, а не table-layout.
            if has_images:
                s['slide_type'] = 'text_image'
            elif str(s.get('slide_type') or '').strip().lower() == 'table':
                s['slide_type'] = 'regular'
            s['gbs_table_required'] = False
            if not rows:
                s['table_markers'] = []
            continue
        # Если таблица уже есть в table_data, текстовый дамп ячеек из content/content_blocks
        # удаляем: рядом можно оставить только table_before_text/table_after_text или подпись.
        if _looks_like_table_text_dump(s.get('content'), rows):
            replacement = "\n\n".join([str(s.get('table_before_text') or '').strip(), str(s.get('table_after_text') or '').strip()]).strip()
            s['content'] = replacement
            s['content_blocks'] = [replacement] if replacement else []
        else:
            blocks = s.get('content_blocks') if isinstance(s.get('content_blocks'), list) else []
            clean_blocks = [b for b in blocks if not _looks_like_table_text_dump(b, rows)]
            s['content_blocks'] = clean_blocks
    return slides


def _serialize_table_rows_for_prompt(rows: List[List[str]], table_num: int) -> str:
    norm_rows: List[List[str]] = []
    max_cols = max((len(r) for r in rows), default=0)
    for r in rows:
        cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in r]
        if len(cells) < max_cols:
            cells.extend([""] * (max_cols - len(cells)))
        if any(cells):
            norm_rows.append(cells)
    if len(norm_rows) < 2 or max_cols < 2:
        return f"[TABLE_{table_num}]"
    lines = [f"[TABLE_{table_num}]"]
    lines.extend(" | ".join(cells).strip() for cells in norm_rows)
    return "\n".join(lines).strip()


def _docx_rgb_to_hex(value: Any) -> str:
    try:
        raw = str(value or '').strip()
    except Exception:
        raw = ''
    raw = raw.replace('#', '').upper()
    return raw if re.fullmatch(r"[0-9A-F]{6}", raw) else ''


def _docx_alignment_name(val: Any) -> str:
    name = str(getattr(val, 'name', '') or '').upper()
    if 'CENTER' in name:
        return 'center'
    if 'RIGHT' in name:
        return 'right'
    if 'JUSTIFY' in name or 'DISTRIBUTE' in name:
        return 'justify'
    return 'left'


def _docx_vertical_align_name(val: Any) -> str:
    name = str(getattr(val, 'name', '') or '').upper()
    if 'CENTER' in name or 'MIDDLE' in name:
        return 'middle'
    if 'BOTTOM' in name:
        return 'bottom'
    return 'top'


def _docx_cell_xml_root(cell: Any) -> Any:
    if etree is None:
        return None
    try:
        xml = getattr(getattr(cell, '_tc', None), 'xml', '')
        if not xml:
            return None
        if isinstance(xml, str):
            xml = xml.encode('utf-8')
        return etree.fromstring(xml)
    except Exception:
        return None


def _docx_first_xpath_attr(root: Any, xpath: str) -> str:
    if root is None:
        return ''
    try:
        vals = root.xpath(xpath)
        if vals:
            return str(vals[0] or '').strip()
    except Exception:
        return ''
    return ''


def _docx_cell_fill_hex(cell: Any) -> str:
    root = _docx_cell_xml_root(cell)
    fill = _docx_first_xpath_attr(root, ".//*[local-name()='shd'][1]/@*[local-name()='fill']")
    return _docx_rgb_to_hex(fill)


def _docx_border_spec_from_cell(cell: Any) -> Dict[str, Any]:
    out: Dict[str, Any] = {}
    root = _docx_cell_xml_root(cell)
    if root is None:
        return out
    for side in ('top', 'left', 'bottom', 'right'):
        color = _docx_first_xpath_attr(root, f".//*[local-name()='tcBorders']/*[local-name()='{side}'][1]/@*[local-name()='color']")
        size_raw = _docx_first_xpath_attr(root, f".//*[local-name()='tcBorders']/*[local-name()='{side}'][1]/@*[local-name()='sz']")
        if not color and not size_raw:
            continue
        try:
            size_pt = max(0.5, float(size_raw or 8) / 8.0)
        except Exception:
            size_pt = 1.0
        out[side] = {
            'color': _docx_rgb_to_hex(color) or 'BFBFBF',
            'width_pt': float(size_pt),
        }
    return out



def _docx_cell_style(cell: Any) -> Dict[str, Any]:
    style: Dict[str, Any] = {}
    paras = list(getattr(cell, 'paragraphs', []) or [])
    first_para = paras[0] if paras else None
    if first_para is not None:
        try:
            style['align'] = _docx_alignment_name(first_para.alignment)
        except Exception:
            pass
    try:
        style['valign'] = _docx_vertical_align_name(getattr(cell, 'vertical_alignment', None))
    except Exception:
        pass
    fill = _docx_cell_fill_hex(cell)
    if fill:
        style['bg'] = fill
    style['borders'] = _docx_border_spec_from_cell(cell)

    font_name = ''
    font_size_pt: Optional[float] = None
    font_color = ''
    bold = None
    italic = None
    underline = None
    for para in paras:
        runs = list(getattr(para, 'runs', []) or [])
        for run in runs:
            txt = str(getattr(run, 'text', '') or '')
            if not txt.strip() and len(runs) > 1:
                continue
            font = getattr(run, 'font', None)
            if font is None:
                continue
            try:
                if not font_name and getattr(font, 'name', None):
                    font_name = str(font.name)
            except Exception:
                pass
            try:
                if font_size_pt is None and getattr(font, 'size', None) is not None:
                    font_size_pt = float(font.size.pt)
            except Exception:
                pass
            try:
                if not font_color and getattr(font.color, 'rgb', None) is not None:
                    font_color = _docx_rgb_to_hex(font.color.rgb)
            except Exception:
                pass
            try:
                if bold is None and getattr(font, 'bold', None) is not None:
                    bold = bool(font.bold)
            except Exception:
                pass
            try:
                if italic is None and getattr(font, 'italic', None) is not None:
                    italic = bool(font.italic)
            except Exception:
                pass
            try:
                if underline is None and getattr(font, 'underline', None) is not None:
                    underline = bool(font.underline)
            except Exception:
                pass
        if font_name and font_size_pt is not None and font_color:
            break

    if not font_color:
        root = _docx_cell_xml_root(cell)
        raw_font_color = _docx_first_xpath_attr(root, ".//*[local-name()='rPr']/*[local-name()='color'][1]/@*[local-name()='val']")
        font_color = _docx_rgb_to_hex(raw_font_color)
    if font_name:
        style['font_name'] = font_name
    if font_size_pt is not None:
        style['font_size_pt'] = round(float(font_size_pt), 2)
    if font_color:
        style['font_color'] = font_color
    if bold is not None:
        style['bold'] = bool(bold)
    if italic is not None:
        style['italic'] = bool(italic)
    if underline is not None:
        style['underline'] = bool(underline)
    return style


def _docx_table_style_bundle(tbl: Any, rows: List[List[str]]) -> Dict[str, Any]:
    style_bundle: Dict[str, Any] = {}
    max_cols = max((len(r) for r in rows), default=0)
    if max_cols <= 0:
        return style_bundle

    cell_styles: List[List[Dict[str, Any]]] = []
    for row in getattr(tbl, 'rows', []) or []:
        srow: List[Dict[str, Any]] = []
        for cell in getattr(row, 'cells', []) or []:
            srow.append(_docx_cell_style(cell))
        if len(srow) < max_cols:
            srow.extend({} for _ in range(max_cols - len(srow)))
        elif len(srow) > max_cols:
            srow = srow[:max_cols]
        cell_styles.append(srow)
    while len(cell_styles) < len(rows):
        cell_styles.append([{} for _ in range(max_cols)])
    if cell_styles:
        style_bundle['cell_styles'] = cell_styles[:len(rows)]

    col_widths: List[float] = []
    try:
        grid = list(getattr(tbl._tbl, 'tblGrid').gridCol_lst)
    except Exception:
        grid = []
    for gc in grid[:max_cols]:
        try:
            w = float(gc.w or 0)
        except Exception:
            w = 0.0
        col_widths.append(max(1.0, w))
    if len(col_widths) < max_cols:
        col_widths.extend([1.0] * (max_cols - len(col_widths)))
    if col_widths:
        style_bundle['col_widths'] = col_widths[:max_cols]

    row_heights: List[float] = []
    for row in (getattr(tbl, 'rows', []) or [])[:len(rows)]:
        try:
            rh = getattr(row, 'height', None)
            row_heights.append(float(rh.pt) if rh is not None else 0.0)
        except Exception:
            row_heights.append(0.0)
    if row_heights:
        style_bundle['row_heights_pt'] = row_heights

    try:
        style_bundle['table_style_name'] = str(getattr(getattr(tbl, 'style', None), 'name', '') or '')
    except Exception:
        pass
    return style_bundle


def extract_tables_from_docx(docx_path: str) -> List[Dict[str, Any]]:
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph

    doc = Document(docx_path)
    table_infos: List[Dict[str, Any]] = []

    def iter_block_items(parent):
        parent_elm = parent.element.body
        for child in parent_elm.iterchildren():
            if isinstance(child, CT_P):
                yield DocxParagraph(child, parent)
            elif isinstance(child, CT_Tbl):
                yield DocxTable(child, parent)

    table_num = 0
    for block in iter_block_items(doc):
        if isinstance(block, DocxParagraph):
            continue
        table_num += 1
        rows = _normalize_table_rows(_docx_table_rows(block))
        if not rows:
            continue
        table_infos.append({
            'table_num': table_num,
            'rows': rows,
            'marker': f'TABLE_{table_num}',
            'style_data': _docx_table_style_bundle(block, rows),
        })
    return table_infos


def _local_section_summary(text: str, max_sentences: int = 2) -> str:
    """Дешёвое локальное «резюме» секции: первые 1–2 предложения без LLM."""
    t = re.sub(r"\s+", " ", (text or "").strip())
    if not t:
        return ""
    parts = re.split(r"(?<=[\.!\?])\s+", t)
    parts = [p.strip() for p in parts if p and p.strip()]
    return " ".join(parts[:max_sentences])


_IMG_MARKER_RE = re.compile(r"\[IMG(?:[\s_-]+)?(\d+)\]", re.I)
_TABLE_MARKER_RE = re.compile(r"\[TABLE(?:[\s_-]+)?(\d+)\]", re.I)


_IMAGE_MATCH_STOPWORDS = {
    "и", "в", "во", "на", "по", "для", "с", "со", "к", "ко", "от", "до", "из", "у", "о", "об", "про",
    "а", "но", "или", "ли", "же", "бы", "это", "этот", "эта", "эти", "того", "так", "как", "при",
    "the", "and", "for", "with", "from", "that", "this", "into", "then", "than", "are", "was", "were",
}


def _strip_image_markers_text(text: str) -> str:
    cleaned = re.sub(r"\s*\[IMG(?:[\s_-]+)?\d+\]\s*", " ", str(text or ""), flags=re.I)
    return re.sub(r"\s+", " ", cleaned).strip()


def _strip_table_markers_text(text: str) -> str:
    cleaned = re.sub(r"\s*\[TABLE(?:[\s_-]+)?\d+\]\s*", " ", str(text or ""), flags=re.I)
    return re.sub(r"\s+", " ", cleaned).strip()


def _strip_media_markers_text(text: str) -> str:
    cleaned = _strip_image_markers_text(text)
    cleaned = _strip_table_markers_text(cleaned)
    return re.sub(r"\s+", " ", cleaned).strip()


def _image_match_tokens(text: str) -> set[str]:
    blob = _strip_media_markers_text(text).lower()
    words = re.findall(r"[a-zа-яё0-9]{3,}", blob, flags=re.I)
    return {w for w in words if w not in _IMAGE_MATCH_STOPWORDS}


def _tail_sentences(text: str, count: int = 2) -> str:
    raw = _strip_media_markers_text(text)
    parts = [p.strip() for p in re.split(r"(?<=[\.!?])\s+", raw) if p and p.strip()]
    return " ".join(parts[-count:]).strip()


def _head_sentences(text: str, count: int = 1) -> str:
    raw = _strip_media_markers_text(text)
    parts = [p.strip() for p in re.split(r"(?<=[\.!?])\s+", raw) if p and p.strip()]
    return " ".join(parts[:count]).strip()


def _build_image_anchor_infos_from_sections(sections: List[Tuple[str, str]]) -> List[Dict[str, Any]]:
    anchors: List[Dict[str, Any]] = []
    global_pos = 0
    for sec_idx, (sec_title, sec_text) in enumerate(sections):
        sec_blob = str(sec_text or "")
        for order_in_sec, m in enumerate(_IMG_MARKER_RE.finditer(sec_blob), start=1):
            num = int(m.group(1))
            start, end = m.span()
            before_raw = sec_blob[max(0, start - 420):start]
            after_raw = sec_blob[end:min(len(sec_blob), end + 220)]
            before_text = _tail_sentences(before_raw, 2) or _strip_image_markers_text(before_raw)[-220:].strip()
            after_text = _head_sentences(after_raw, 1) or _strip_image_markers_text(after_raw)[:120].strip()
            anchor_text = " ".join(x for x in [sec_title, before_text, after_text] if x).strip()
            anchors.append({
                "img_num": num,
                "section_title": str(sec_title or "").strip(),
                "before_text": before_text,
                "after_text": after_text,
                "anchor_text": anchor_text,
                "position": global_pos + start,
                "section_index": sec_idx,
                "order_in_section": order_in_sec,
            })
        global_pos += len(sec_blob) + 2
    anchors.sort(key=lambda x: (int(x.get("position", 0)), int(x.get("img_num", 0))))
    return anchors


def _build_table_anchor_infos_from_sections(sections: List[Tuple[str, str]]) -> List[Dict[str, Any]]:
    anchors: List[Dict[str, Any]] = []
    global_pos = 0
    for sec_idx, (sec_title, sec_text) in enumerate(sections):
        sec_blob = str(sec_text or "")
        for order_in_sec, m in enumerate(_TABLE_MARKER_RE.finditer(sec_blob), start=1):
            num = int(m.group(1))
            start, end = m.span()
            before_raw = sec_blob[max(0, start - 320):start]
            after_raw = sec_blob[end:min(len(sec_blob), end + 900)]
            before_text = _strip_table_markers_text(before_raw)[-220:].strip()
            after_text = _strip_table_markers_text(after_raw)[:520].strip()
            anchor_text = " ".join(x for x in [sec_title, before_text, after_text] if x).strip()
            anchors.append({
                "table_num": num,
                "section_title": str(sec_title or "").strip(),
                "before_text": before_text,
                "after_text": after_text,
                "anchor_text": anchor_text,
                "position": global_pos + start,
                "section_index": sec_idx,
                "order_in_section": order_in_sec,
            })
        global_pos += len(sec_blob) + 2
    anchors.sort(key=lambda x: (int(x.get("position", 0)), int(x.get("table_num", 0))))
    return anchors


def _slide_text_for_image_match(slide: Dict[str, Any]) -> str:
    parts: List[str] = []
    for key in ("title", "content", "notes"):
        val = slide.get(key)
        if isinstance(val, str) and val.strip():
            parts.append(val)
    for key in ("bullets", "structured_content", "content_blocks"):
        val = slide.get(key)
        if isinstance(val, list):
            parts.extend(str(x) for x in val if str(x).strip())
    return _strip_image_markers_text(" ".join(parts))


def _attach_image_to_slide_payload(slide: Dict[str, Any], img_num: int, img_path: str) -> None:
    if not img_path:
        return
    cur_paths = [str(x).strip() for x in (slide.get("image_paths") or []) if str(x).strip()]
    cur_markers = []
    seen_markers = set()
    for raw in (slide.get("image_markers") or []):
        try:
            n = int(str(raw).strip())
        except Exception:
            continue
        if n not in seen_markers:
            seen_markers.add(n)
            cur_markers.append(n)
    if img_path not in cur_paths:
        cur_paths.append(img_path)
    if img_num not in seen_markers:
        cur_markers.append(img_num)
    slide["image_paths"] = cur_paths
    slide["image_path"] = cur_paths[0] if cur_paths else slide.get("image_path")
    slide["image_markers"] = cur_markers
    slide["image_count"] = len(cur_paths)
    slide["gbs_image_required"] = True
    slide["image_mode"] = "gbs" if len(cur_paths) >= 2 else slide.get("image_mode") or "inline"
    if str(slide.get("slide_type") or "").lower() not in {"title", "quote", "table"}:
        slide["slide_type"] = "text_image"


def _select_best_slide_for_image(
    slides: List[Dict[str, Any]],
    candidate_indices: List[int],
    anchor: Dict[str, Any],
    seq_idx: int,
    seq_total: int,
    assigned_counts: Dict[int, int],
    last_slide_idx: Optional[int] = None,
    prefer_same: bool = False,
) -> Optional[int]:
    if not candidate_indices:
        return None

    anchor_text = str(anchor.get("anchor_text") or "").strip()
    section_title = str(anchor.get("section_title") or "").strip()
    anchor_tokens = _image_match_tokens(anchor_text)
    section_tokens = _image_match_tokens(section_title)

    if seq_total <= 1:
        expected_ratio = 0.5
    else:
        expected_ratio = seq_idx / max(1, seq_total - 1)

    best_idx: Optional[int] = None
    best_score = -10**9
    for order_pos, slide_idx in enumerate(candidate_indices):
        if last_slide_idx is not None:
            if prefer_same:
                if slide_idx < last_slide_idx:
                    continue
            else:
                if slide_idx <= last_slide_idx:
                    continue
        slide = slides[slide_idx]
        blob = _slide_text_for_image_match(slide)
        slide_tokens = _image_match_tokens(blob)
        overlap = len(anchor_tokens & slide_tokens)
        union = len(anchor_tokens | slide_tokens) or 1
        jaccard = overlap / union
        coverage = overlap / max(1, min(len(anchor_tokens) or 1, len(slide_tokens) or 1))
        section_overlap = len(section_tokens & slide_tokens)
        pos_ratio = order_pos / max(1, len(candidate_indices) - 1)
        proximity = 1.0 - abs(pos_ratio - expected_ratio)
        assigned_here = int(assigned_counts.get(slide_idx, 0))
        too_many_penalty = 2.5 if assigned_here >= 3 else assigned_here * 0.55
        same_bonus = 0.95 if prefer_same and last_slide_idx is not None and slide_idx == last_slide_idx and assigned_here < 3 else 0.0
        title_bonus = 0.35 if section_title and section_title.lower() in blob.lower() else 0.0
        score = jaccard * 6.0 + coverage * 4.0 + section_overlap * 0.8 + proximity * 1.45 + same_bonus + title_bonus - too_many_penalty
        if score > best_score:
            best_score = score
            best_idx = slide_idx

    if best_idx is not None:
        return best_idx

    fallback_pos = round(expected_ratio * (len(candidate_indices) - 1))
    fallback_pos = max(0, min(len(candidate_indices) - 1, fallback_pos))
    return candidate_indices[fallback_pos]


def _marker_nums_from_slide_payload(slide: Dict[str, Any]) -> List[int]:
    nums: List[int] = []
    seen = set()

    def _push(raw: Any) -> None:
        try:
            n = int(str(raw).strip())
        except Exception:
            return
        if n not in seen:
            seen.add(n)
            nums.append(n)

    def _scan(val: Any) -> None:
        if isinstance(val, str):
            for m in _IMG_MARKER_RE.finditer(val):
                _push(m.group(1))
        elif isinstance(val, list):
            for item in val:
                _scan(item)

    if isinstance(slide.get("image_markers"), list):
        for x in slide.get("image_markers"):
            if isinstance(x, str):
                m = _IMG_MARKER_RE.search(x)
                if m:
                    _push(m.group(1))
                    continue
                m2 = re.search(r"(\d+)", x)
                if m2:
                    _push(m2.group(1))
                    continue
            _push(x)
    _scan(slide.get("content") or "")
    _scan(slide.get("bullets") if isinstance(slide.get("bullets"), list) else [])
    _scan(slide.get("structured_content") if isinstance(slide.get("structured_content"), list) else [])
    return nums


def _table_cells_from_line(line: str) -> List[str]:
    raw = (line or "").strip()
    if not raw:
        return []
    if "	" in raw:
        parts = raw.split("	")
    elif "|" in raw:
        parts = raw.split("|")
    else:
        return []
    parts = [re.sub(r"\s+", " ", p).strip() for p in parts]
    while parts and not parts[0]:
        parts.pop(0)
    while parts and not parts[-1]:
        parts.pop()
    return [p for p in parts]


def _is_table_separator_cells(cells: List[str]) -> bool:
    if not cells:
        return False
    compact = [c.replace(" ", "") for c in cells if c is not None]
    if not compact:
        return False
    return all(c and set(c) <= set("-–—=:+") for c in compact)


def _extract_table_group_from_text(text: str) -> Optional[Dict[str, Any]]:
    lines = [(ln or "").rstrip() for ln in str(text or "").splitlines()]
    best = None
    cur: List[Tuple[int, List[str]]] = []

    def flush() -> None:
        nonlocal best, cur
        if len(cur) < 2:
            cur = []
            return
        counts: Dict[int, int] = {}
        for _, cells in cur:
            n = len(cells)
            if n >= 2:
                counts[n] = counts.get(n, 0) + 1
        if not counts:
            cur = []
            return
        target_cols = max(counts.items(), key=lambda kv: (kv[1], kv[0]))[0]
        rows = []
        idxs = []
        for idx, cells in cur:
            if len(cells) != target_cols:
                if len(cells) < 2:
                    continue
                if len(cells) < target_cols:
                    cells = cells + [""] * (target_cols - len(cells))
                else:
                    cells = cells[:target_cols]
            if _is_table_separator_cells(cells):
                continue
            rows.append(cells)
            idxs.append(idx)
        if len(rows) < 2 or target_cols < 2:
            cur = []
            return
        start = idxs[0]
        end = idxs[-1]
        score = len(rows) * target_cols
        candidate = {
            "rows": rows,
            "start": start,
            "end": end,
            "score": score,
            "before": "\n".join([ln.strip() for ln in lines[:start] if ln.strip()]).strip(),
            "after": "\n".join([ln.strip() for ln in lines[end + 1:] if ln.strip()]).strip(),
        }
        if best is None or candidate["score"] > best["score"]:
            best = candidate
        cur = []

    for idx, line in enumerate(lines):
        cells = _table_cells_from_line(line)
        if len(cells) >= 2:
            cur.append((idx, cells))
        else:
            flush()
    flush()
    return best


def _normalize_table_rows(rows: Any) -> List[List[str]]:
    if not isinstance(rows, list):
        return []
    norm: List[List[str]] = []
    for row in rows:
        if not isinstance(row, list):
            continue
        cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
        if any(cells):
            norm.append(cells)
    if len(norm) < 2:
        return []
    max_cols = max((len(r) for r in norm), default=0)
    if max_cols < 2:
        return []
    out: List[List[str]] = []
    for r in norm:
        if len(r) < max_cols:
            r = r + [""] * (max_cols - len(r))
        elif len(r) > max_cols:
            r = r[:max_cols]
        if not _is_table_separator_cells(r):
            out.append(r)
    return out if len(out) >= 2 else []


def _infer_table_payload_from_slide(slide: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    explicit = _normalize_table_rows(slide.get("table_data"))
    if explicit:
        return {
            "rows": explicit,
            "before": str(slide.get("table_before_text") or "").strip(),
            "after": str(slide.get("table_after_text") or "").strip(),
            "source": "table_data",
        }

    content = str(slide.get("content") or "").strip()
    from_content = _extract_table_group_from_text(content) if content else None
    if from_content is not None:
        return {**from_content, "source": "content"}

    slide_type = str(slide.get("slide_type") or "").strip().lower()
    for key in ("structured_content", "bullets"):
        # Не превращаем обычные bullet_list в таблицы только потому, что внутри
        # пункта есть вертикальные черты: '✔ | 清华大学 | - университет'.
        if key == "bullets" and slide_type in {"bullet_list", "list", "checklist"}:
            continue
        val = slide.get(key)
        if not isinstance(val, list) or not val:
            continue
        text = "\n".join(str(x or "") for x in val)
        hit = _extract_table_group_from_text(text)
        if hit is not None:
            return {**hit, "source": key}
    return None


def _attach_table_metadata(slides: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    for s in slides:
        hit = _infer_table_payload_from_slide(s)
        if not hit:
            continue
        rows = _normalize_table_rows(hit.get("rows"))
        if not rows:
            continue
        s["table_data"] = rows
        s["table_before_text"] = str(hit.get("before") or "").strip()
        s["table_after_text"] = str(hit.get("after") or "").strip()
        s["gbs_table_required"] = True
        src = str(hit.get("source") or "")
        if src == "content":
            remainder = "\n\n".join([x for x in [s["table_before_text"], s["table_after_text"]] if x]).strip()
            s["content"] = remainder
        elif src == "structured_content":
            s["structured_content"] = []
            remainder = "\n\n".join([x for x in [s["table_before_text"], s["table_after_text"]] if x]).strip()
            if remainder and not str(s.get("content") or "").strip():
                s["content"] = remainder
        elif src == "bullets":
            s["bullets"] = []
            remainder = "\n\n".join([x for x in [s["table_before_text"], s["table_after_text"]] if x]).strip()
            if remainder and not str(s.get("content") or "").strip():
                s["content"] = remainder
        if str(s.get("slide_type") or "").lower() not in {"title", "quote"}:
            s["slide_type"] = "table"
    return slides


def _is_strict_gbs_image_slide(info: Dict[str, Any]) -> bool:
    if bool(info.get("gbs_image_required")):
        return True
    if bool(info.get("gbs_table_required")):
        return True
    if _normalize_table_rows(info.get("table_data")):
        return True
    if isinstance(info.get("image_markers"), list) and info.get("image_markers"):
        return True
    if isinstance(info.get("image_paths"), list) and info.get("image_paths"):
        return True
    return False


def _word_count(text: str) -> int:
    return len(re.findall(r"\S+", text or ""))


def _content_paragraphs_for_layout(text: str) -> List[str]:
    raw = str(text or "").strip()
    if not raw:
        return []
    parts = [x.strip() for x in re.split(r"\n\s*\n|\r\n\s*\r\n", raw) if x and x.strip()]
    if len(parts) > 1:
        return parts
    lines = [x.strip() for x in raw.splitlines() if x and x.strip()]
    if len(lines) > 1:
        return lines
    return [raw]


def _desired_text_block_count(info: Dict[str, Any]) -> int:
    st = str(info.get("slide_type") or "").strip().lower()
    has_table_payload = bool(_normalize_table_rows(info.get("table_data")))
    if has_table_payload:
        return 0
    if st == "table":
        # Пустой table-слайд от ИИ считаем обычным текстом.
        st = "regular"
    structured = info.get("structured_content") if isinstance(info.get("structured_content"), list) else []
    structured = [_normalize_text_block(x) for x in structured if _normalize_text_block(x)]
    if structured:
        return max(1, min(4, len(structured)))
    blocks = info.get("content_blocks") if isinstance(info.get("content_blocks"), list) else []
    blocks = [str(x).strip() for x in blocks if str(x).strip()]
    if len(blocks) >= 2:
        return max(1, min(4, len(blocks)))
    bullets = info.get("bullets") if isinstance(info.get("bullets"), list) else []
    bullets = [str(x).strip() for x in bullets if str(x).strip()]
    if bullets:
        return 1
    content_blocks = _content_paragraphs_for_layout(info.get("content") or "")
    if st == "title":
        return 1 if content_blocks else 0

    # Новый принцип: текст не переносим на следующий слайд. Если рядом нет картинок
    # и таблиц, длинный текст просим разложить в 2/3/4 блока, а не давить в один
    # абзац. Если картинки есть — оставляем 1 блок и ужимаем текст до 20/16 pt.
    has_images = _desired_image_count(info) > 0
    if not has_images:
        flat = " ".join([str(x) for x in content_blocks]) or str(info.get("content") or "")
        text_len = len(flat)
        if len(content_blocks) >= 4 or text_len >= 1050:
            return 4
        if len(content_blocks) >= 3 or text_len >= 760:
            return 3
        if len(content_blocks) >= 2 or text_len >= 460:
            return 2
    return max(1, min(4, len(content_blocks) or 1))


def _desired_image_count(info: Dict[str, Any]) -> int:
    vals: List[str] = []
    if isinstance(info.get("image_paths"), list):
        vals.extend(str(x).strip() for x in info.get("image_paths") if str(x).strip())
    if str(info.get("image_path") or "").strip():
        vals.append(str(info.get("image_path")).strip())
    uniq: List[str] = []
    seen = set()
    for v in vals:
        if v not in seen:
            seen.add(v)
            uniq.append(v)
    if uniq:
        return len(uniq)
    return len(_marker_nums_from_slide_payload(info))


def _has_explicit_json_slide_count_limit(raw_text: str) -> bool:
    t = str(raw_text or '').lower()
    return any(tok in t for tok in ('n_слайд', 'n-слайд', 'n_slide', 'n-slide', 'n slides', 'число слайдов'))


def _preferred_and_hard_slide_caps(max_total_slides: int, has_slide_n: bool, raw_text: str = '') -> Tuple[int, Optional[int]]:
    """Возвращает (preferred_cap, hard_cap).

    preferred_cap — мягкая цель по количеству слайдов.
    hard_cap — реальный потолок защиты от перегрузки; None для режима с явной слайдовой разметкой.
    """
    try:
        preferred = max(1, int(max_total_slides or 30))
    except Exception:
        preferred = 30
    preferred = min(preferred, 60)
    if has_slide_n:
        return preferred, None
    explicit_count_mode = _has_explicit_json_slide_count_limit(raw_text)
    # Не режем слишком жёстко: 30 — это целевой ориентир, а не гильотина.
    if explicit_count_mode:
        hard = max(preferred, 60)
    else:
        hard = max(preferred, min(60, int(round(preferred * 1.5))))
        hard = max(hard, 45 if preferred <= 30 else preferred)
    return preferred, hard


def _split_regular_into_structured_blocks(text: str, max_blocks: int = 4) -> List[str]:
    txt = _normalize_text_block(text)
    if not txt:
        return []
    paras = [p.strip() for p in re.split(r"\n{2,}", txt) if p.strip()]
    if 2 <= len(paras) <= max_blocks:
        return paras
    if len(paras) > max_blocks:
        return paras[:max_blocks]
    sentences = [s.strip() for s in re.split(r"(?<=[\.!?])\s+", re.sub(r"\s+", " ", txt)) if s.strip()]
    if len(sentences) < 4:
        return []
    words = txt.split()
    if len(words) < 55:
        return []
    desired = 2
    if len(words) >= 95 and len(sentences) >= 6:
        desired = 3
    if len(words) >= 145 and len(sentences) >= 8:
        desired = 4
    desired = max(2, min(max_blocks, desired, len(sentences)))
    chunks = _split_text_to_n_parts(txt, desired)
    chunks = [_normalize_text_block(c) for c in chunks if _normalize_text_block(c)]
    if len(chunks) >= 2:
        return chunks[:max_blocks]
    return []


def _encourage_slide_variety(slides: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    out: List[Dict[str, Any]] = []
    regular_like_total = 0
    candidate_count = 0
    for src in list(slides or []):
        s = dict(src or {})
        st = str(s.get('slide_type') or '').strip().lower()
        if st in {'title', 'thanks', 'thankyou', 'thank_you', 'quote', 'table'}:
            out.append(s)
            continue
        has_img = bool(_unique_existing_image_paths(s) or _marker_nums_from_slide_payload(s))
        has_table = bool(_normalize_table_rows(s.get('table_data')))
        if has_table:
            out.append(s)
            continue
        candidate_count += 1
        structured = s.get('structured_content') if isinstance(s.get('structured_content'), list) else []
        structured = [_normalize_text_block(x) for x in structured if _normalize_text_block(x)]
        bullets = s.get('bullets') if isinstance(s.get('bullets'), list) else []
        bullets = [str(x).strip() for x in bullets if str(x).strip()]
        content_blocks = s.get('content_blocks') if isinstance(s.get('content_blocks'), list) else []
        content_blocks = [_normalize_text_block(x) for x in content_blocks if _normalize_text_block(x)]
        content_txt = _normalize_text_block(s.get('content') or '')

        if not structured and len(content_blocks) >= 2 and not has_img:
            structured = content_blocks[:4]
        if not structured and not bullets and not has_img and content_txt:
            structured = _split_regular_into_structured_blocks(content_txt, 4)

        if structured and len(structured) >= 2 and not has_img:
            s['structured_content'] = structured[:4]
            s['content_blocks'] = structured[:4]
            s['content'] = structured[0]
            s['slide_type'] = {2: 'two_texts', 3: 'three_texts', 4: 'four_texts'}.get(min(4, len(structured)), 'regular')
        elif bullets and len(bullets) >= 3 and st == 'regular':
            s['slide_type'] = 'bullet_list'
        elif has_img:
            s['slide_type'] = 'text_image'
        if str(s.get('slide_type') or '').strip().lower() == 'regular':
            regular_like_total += 1
        out.append(s)

    # Если regular всё равно слишком много, мягко разнообразим самые длинные текстовые слайды без картинок.
    if candidate_count >= 4 and regular_like_total > max(2, int(candidate_count * 0.55)):
        changed = 0
        for s in out:
            st = str(s.get('slide_type') or '').strip().lower()
            if st != 'regular':
                continue
            if _unique_existing_image_paths(s) or _marker_nums_from_slide_payload(s):
                continue
            txt = _normalize_text_block(s.get('content') or '')
            if len(txt.split()) < 65:
                continue
            parts = _split_regular_into_structured_blocks(txt, 3)
            if len(parts) >= 2:
                s['structured_content'] = parts
                s['content_blocks'] = parts
                s['content'] = parts[0]
                s['slide_type'] = {2: 'two_texts', 3: 'three_texts', 4: 'four_texts'}.get(min(4, len(parts)), 'regular')
                changed += 1
            if changed >= 2:
                break
    return out


def _template_layout_prompt_note(template_path: Optional[str]) -> str:
    path = str(template_path or "").strip()
    if not path or not os.path.exists(path):
        return (
            "ВАРИАТИВНОСТЬ СЛАЙДОВ\n"
            "- Не делай почти все слайды одинаковыми regular.\n"
            "- По возможности используй mix из regular, bullet_list, two_texts/three_texts/four_texts, text_image и table, если это действительно соответствует исходному тексту.\n"
            "- Если внутри одного блока есть 2–4 естественные подтемы, лучше выбери two_texts/three_texts/four_texts, а не один длинный regular.\n"
        )
    try:
        prs = Presentation(path)
        sigs = [_layout_signature(prs, i) for i in range(len(prs.slide_layouts))]
        title_only = sum(1 for s in sigs if s.has_title and (s.body_count + s.subtitle_count) == 0)
        one_text = sum(1 for s in sigs if (s.body_count + s.subtitle_count) == 1)
        two_text = sum(1 for s in sigs if (s.body_count + s.subtitle_count) == 2)
        three_plus = sum(1 for s in sigs if (s.body_count + s.subtitle_count) >= 3)
        img_one = sum(1 for s in sigs if s.picture_count == 1)
        img_multi = sum(1 for s in sigs if s.picture_count >= 2)
        return (
            "ВАРИАТИВНОСТЬ СЛАЙДОВ\n"
            f"Доступные группы макетов в шаблоне: title_only={title_only}, one_text={one_text}, two_text={two_text}, three_plus_text={three_plus}, one_image={img_one}, multi_image={img_multi}.\n"
            "Старайся чаще использовать разные подходящие типы слайдов под смысл текста, а не собирать почти всё в regular.\n"
            "Если есть естественное деление на 2–4 связанных блока, предпочитай two_texts/three_texts/four_texts.\n"
        )
    except Exception:
        return (
            "ВАРИАТИВНОСТЬ СЛАЙДОВ\n"
            "- По возможности используй не только regular, но и bullet_list, two_texts/three_texts/four_texts, text_image и table, когда это соответствует содержанию.\n"
        )


def _looks_like_file_slide_marker(title: str) -> bool:
    return bool(re.fullmatch(r"(?i)\s*(?:слайд|slide)\s*[_-]?\d+\s*", (title or "").strip()))


_SLIDE_MARKER_RE = re.compile(
    r"""(?imx)
    ^
    \s*
    (?:
        (?:\*{0,2}\[?\[?\s*)?
        (?:слайд|slide|слад)
        \s*[_-]?\s*\d+
        (?:-?й)?
        (?:\s*\]?\]?\*{0,2})?
        [\.:]?
        |
        (?:\*{0,2}\[?\[?\s*)?
        \d+
        (?:-?й)?
        \s*(?:слайд|slide|слад)
        (?:\s*\]?\]?\*{0,2})?
        [\.:]?
        |
        \d+\s*-\s*й[\.:]?
    )
    .*?$
    """
)


def _has_explicit_slide_markers(raw_text: str) -> bool:
    return bool(_SLIDE_MARKER_RE.search(raw_text or ""))






_LIST_MARKER_RE = re.compile(
    r"""(?ux)
    ^\s*
    (?:
        [•◦▪▫●○◉‣⁃∙·✓✔✅☑]
        | \d{1,2}[\.)]
        | [A-Za-zА-Яа-яЁё][\.)]
        | [-–—*]
    )
    \s+
    """
)
_INLINE_LIST_MARKER_RE = re.compile(
    r"""(?ux)
    (?<!\S)
    (?:
        [•◦▪▫●○◉‣⁃∙·✓✔✅☑]
    )
    \s+
    """
)


def _strip_list_marker(text: Any) -> str:
    """Убирает визуальный маркер списка в начале строки, не трогая дефисы внутри фраз."""
    s = _LIST_MARKER_RE.sub("", str(text or "").strip(), count=1).strip()
    return re.sub(r"^\|\s*", "", s).strip()


def _split_inline_list_markers(text: Any) -> List[str]:
    """Разбивает строки вида '• a • b • c' на отдельные пункты.

    DOCX/LLM часто отдают маркированный список одной строкой. Раньше такая строка
    попадала в PowerPoint как один paragraph, потому что нормализация схлопывала
    whitespace. Здесь мы восстанавливаем пункты до рендера.
    """
    raw = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    raw = re.sub(r"\n{3,}", "\n\n", raw).strip()
    if not raw:
        return []
    out: List[str] = []
    for src_line in raw.splitlines():
        line = src_line.strip()
        if not line:
            continue
        # Вставляем перенос перед явными inline-маркерами. Дефис сюда сознательно
        # не включаем: в китайских словарных строках он используется как разделитель
        # транскрипции и перевода, а не как bullet marker.
        line = re.sub(r"\s+(?=[•◦▪▫●○◉‣⁃∙·✓✔✅☑]\s+)", "\n", line)
        for part in line.splitlines():
            item = _strip_list_marker(part)
            item = re.sub(r"\s+", " ", item).strip()
            if item:
                out.append(item)
    return out


def _looks_like_marked_list_text(text: Any) -> bool:
    raw = str(text or "")
    if not raw.strip():
        return False
    if len(_INLINE_LIST_MARKER_RE.findall(raw)) >= 2:
        return True
    return any(_LIST_MARKER_RE.match(ln or "") for ln in raw.replace("\r", "\n").split("\n"))


def _normalize_list_items(items: Any) -> List[str]:
    if isinstance(items, str):
        return _split_inline_list_markers(items)
    out: List[str] = []
    for item in (items or []):
        parts = _split_inline_list_markers(item)
        if parts:
            out.extend(parts)
    # Уникализируем только подряд/точные повторы, порядок сохраняем.
    clean: List[str] = []
    seen = set()
    for x in out:
        key = re.sub(r"\s+", " ", x).strip().lower()
        if not key or key in seen:
            continue
        seen.add(key)
        clean.append(x)
    return clean


def _normalize_slide_content_blocks(slide: Dict[str, Any]) -> Dict[str, Any]:
    if not isinstance(slide, dict):
        return slide

    slide["title"] = _normalize_text_block(slide.get("title") or "")
    raw_content = slide.get("content")
    blocks: List[str] = []
    if isinstance(raw_content, list):
        for x in raw_content:
            t = _normalize_text_block(x)
            if t:
                blocks.append(t)
    else:
        txt = _normalize_text_block(raw_content)
        if txt:
            blocks = [txt]

    sc = slide.get("structured_content") if isinstance(slide.get("structured_content"), list) else []
    sc = [_normalize_text_block(x) for x in sc if _normalize_text_block(x)]

    bullets = _normalize_list_items(slide.get("bullets") if isinstance(slide.get("bullets"), list) else [])

    # Если ИИ/DOCX положили маркированный список в content одной строкой
    # ('• a • b • c'), восстанавливаем нормальный bullets[].
    inline_bullets: List[str] = []
    non_list_blocks: List[str] = []
    for block in blocks:
        if _looks_like_marked_list_text(block):
            inline_bullets.extend(_split_inline_list_markers(block))
        else:
            non_list_blocks.append(block)
    if inline_bullets:
        merged = bullets + [x for x in inline_bullets if x not in bullets]
        bullets = _normalize_list_items(merged)
        blocks = non_list_blocks
        if str(slide.get("slide_type") or "").strip().lower() in {"", "regular", "text"}:
            slide["slide_type"] = "bullet_list"

    if bullets:
        slide["bullets"] = bullets
    else:
        slide["bullets"] = []

    # slide_type="table" без table_data/table_markers — это не таблица, а обычный
    # текстовый/вводный слайд. Иначе GBS подставляет пустой демонстрационный макет таблицы.
    try:
        _st0 = str(slide.get("slide_type") or "").strip().lower()
        _has_real_table0 = bool(_normalize_table_rows(slide.get("table_data")))
        _has_img0 = bool(_unique_existing_image_paths(slide) or _marker_nums_from_slide_payload(slide))
        if _st0 == "table" and not _has_real_table0:
            slide["gbs_table_required"] = False
            slide["table_markers"] = []
            slide["slide_type"] = "text_image" if _has_img0 else ("bullet_list" if bullets else "regular")
        elif _st0 == "table" and _has_real_table0 and len(bullets) >= 2:
            # Частый сбой привязки таблиц: numeric table_data прилетает на
            # вводный/целевой bullet-slide без table_before/table_after. Тогда
            # GBS считает слайд таблицей и полностью теряет список.
            _ctx = " ".join([
                str(slide.get("title") or ""),
                str(slide.get("content") or ""),
                str(slide.get("table_before_text") or ""),
                str(slide.get("table_after_text") or ""),
            ]).lower()
            _has_table_context = any(k in _ctx for k in (
                "таблиц", "матриц", "matrix", "table", "данные", "платеж", "платёж",
                "реквизит", "сравнен", "сравнит", "показател", "коэффициент",
            ))
            _has_table_caption = bool(str(slide.get("table_before_text") or "").strip() or str(slide.get("table_after_text") or "").strip())
            if not _has_table_context and not _has_table_caption:
                slide["table_data"] = []
                slide["table_markers"] = []
                slide["table_style_data"] = {}
                slide["gbs_table_required"] = False
                slide["slide_type"] = "bullet_list"
    except Exception:
        pass

    # Для bullet_list не даём старому content с inline-маркерами перебить bullets.
    if bullets and str(slide.get("slide_type") or "").strip().lower() in {"", "regular", "text"}:
        slide["slide_type"] = "bullet_list"

    if not sc and len(blocks) >= 2 and not bullets:
        sc = blocks[:4]
        slide_type = str(slide.get("slide_type") or "").strip().lower()
        if slide_type in {"", "regular"}:
            slide["slide_type"] = {2: "two_texts", 3: "three_texts", 4: "four_texts"}.get(min(4, len(sc)), "regular")

    if sc and not bullets:
        slide["structured_content"] = sc
        slide["content"] = sc[0]
    else:
        slide["structured_content"] = sc
        slide["content"] = blocks[0] if blocks else ""

    if bullets:
        # content_blocks — это текстовые абзацы, не повторный дамп списка.
        slide["content_blocks"] = blocks
    else:
        slide["content_blocks"] = blocks or ([slide["content"]] if slide.get("content") else [])
    return slide


def _normalize_plan_content_blocks(slides: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    return [_normalize_slide_content_blocks(dict(s)) for s in (slides or []) if isinstance(s, dict)]


def enrich_existing_plan_from_docx(
    plan_or_slides: Any,
    docx_path: Optional[str] = None,
    *,
    extract_images: bool = True,
    use_markers: bool = True,
    include_tables: bool = True,
    template_path: Optional[str] = None,
) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
    """
    Подготавливает уже готовый JSON-план к рендерингу так же, как DOCX->AI пайплайн
    подготавливает ответ ИИ после parse_ai_response_to_slides().

    Важно для режима «пересоздание»:
    - JSON считается уже полученным ответом ИИ;
    - если рядом выбран исходный DOCX, мы заново временно маркируем его [IMG_n],
      извлекаем изображения/таблицы и привязываем их к слайдам;
    - временные image_path/image_paths всегда указывают на свежие файлы текущего запуска,
      а не на старые пути из прошлого JSON.
    """
    image_infos: List[Dict[str, Any]] = []

    if isinstance(plan_or_slides, dict):
        plan: Dict[str, Any] = dict(plan_or_slides)
        slides_src = plan.get("slides") or []
    elif isinstance(plan_or_slides, list):
        plan = {"slides": plan_or_slides}
        slides_src = plan_or_slides
    else:
        plan = {"slides": []}
        slides_src = []

    # Нормализуем существующий JSON тем же нормализатором, что и ответ ИИ.
    slides: List[Dict[str, Any]] = []
    try:
        parsed = parse_ai_response_to_slides(json.dumps({"slides": slides_src}, ensure_ascii=False), allow_ai_repair=False)
        if parsed:
            slides = parsed
    except Exception:
        slides = []
    if not slides:
        slides = _normalize_plan_content_blocks(slides_src if isinstance(slides_src, list) else [])

    docx = str(docx_path or "").strip()
    marked_docx = docx
    marked_tmp_dir: Optional[str] = None
    sections: List[Tuple[str, str]] = []
    table_infos: List[Dict[str, Any]] = []
    table_anchor_infos: List[Dict[str, Any]] = []
    has_slide_N = False

    if docx and os.path.exists(docx):
        try:
            if use_markers:
                marked_tmp_dir = tempfile.mkdtemp(prefix="prezai_repeat_marked_")
                marked_out = os.path.join(marked_tmp_dir, f"{Path(docx).stem}_marked.docx")
                marked_docx, _marker_count = mark_images_in_docx(docx, marked_out)
        except Exception:
            marked_docx = docx

        try:
            sections = _docx_sections(marked_docx, include_tables=include_tables)
        except Exception:
            sections = []
        raw_text = "\n\n".join([f"{t}\n{c}" for t, c in sections])
        has_slide_N = _has_explicit_slide_markers(raw_text)

        if extract_images:
            try:
                img_paths = extract_images_from_docx(docx)
                image_infos = [{"img_num": i, "path": p} for i, p in enumerate(img_paths, start=1)]
            except Exception:
                image_infos = []

        if include_tables:
            try:
                table_infos = extract_tables_from_docx(marked_docx)
            except Exception:
                table_infos = []
            try:
                table_anchor_infos = _build_table_anchor_infos_from_sections(sections)
            except Exception:
                table_anchor_infos = []

        try:
            image_anchor_infos = _build_image_anchor_infos_from_sections(sections)
        except Exception:
            image_anchor_infos = []
        slides = distribute_images_by_markers(slides, image_infos, image_anchor_infos=image_anchor_infos)
        if include_tables:
            slides = distribute_tables_by_markers(slides, table_infos, table_anchor_infos=table_anchor_infos)

        # Убираем временный marked DOCX; изображения должны жить до завершения рендера.
        if marked_tmp_dir:
            try:
                shutil.rmtree(marked_tmp_dir, ignore_errors=True)
            except Exception:
                pass

    # Тот же downstream-постпроцессинг, что после ответа ИИ.
    slides = postprocess_overflow(slides)
    if include_tables:
        slides = _attach_table_metadata(slides)
        slides = _repair_false_table_flags_and_dumps(slides)
    slides = _encourage_slide_variety(slides)

    if docx and os.path.exists(docx) and (not has_slide_N) and slides and not _is_title_info(slides[0], position=0, total=len(slides)):
        doc_title = _extract_doc_title(docx)
        slides.insert(0, {"title": doc_title, "slide_type": "title", "content": "", "content_blocks": [], "bullets": [], "structured_content": []})

    if slides and slides[0].get("slide_type") == "title" and len(slides) >= 2:
        t0 = (slides[0].get("title") or "").strip()
        t1 = (slides[1].get("title") or "").strip()
        if _looks_like_category(t0) and t1 and len(t1) > len(t0) + 6:
            slides[0]["title"] = t1
            slides[0]["content"] = t0

    slides = _normalize_thanks_slides(slides)

    for s in slides:
        has_img = bool(_unique_existing_image_paths(s) or _marker_nums_from_slide_payload(s) or s.get("image_path") or s.get("image_paths"))
        s["slide_type"] = s.get("slide_type") or determine_slide_type(s.get("content", ""), s.get("title", ""), has_img)
        if s.get("bullets") and (not s.get("content")):
            s["content"] = "\n".join(f"• {b}" for b in s["bullets"] if str(b).strip())
        if not (s.get("title") or "").strip():
            src = (s.get("content") or "").strip()
            s["title"] = " ".join(src.split()[:6]) or "Слайд"

    plan["slides"] = [_serialize_slide_for_plan(s) for s in slides]
    return plan, image_infos


def _serialize_slide_for_plan(slide: Dict[str, Any]) -> Dict[str, Any]:
    s = dict(slide or {})
    sc = s.get("structured_content") if isinstance(s.get("structured_content"), list) else []
    sc = [str(x).strip() for x in sc if str(x).strip()]
    content = str(s.get("content") or "").strip()
    blocks = s.get("content_blocks") if isinstance(s.get("content_blocks"), list) else []
    blocks = [str(x).strip() for x in blocks if str(x).strip()]
    if not blocks:
        blocks = sc[:] if sc else ([content] if content else [])
    s["content"] = blocks
    if not sc and len(blocks) >= 2:
        s["structured_content"] = blocks[:4]
    return s


def _choose_template_background_foundation(prs: Presentation, source_slide_count: int) -> Optional[Any]:
    best_idx = None
    best_score = -10**9
    sw = int(prs.slide_width)
    sh = int(prs.slide_height)
    for idx in range(max(0, source_slide_count)):
        try:
            slide = prs.slides[idx]
        except Exception:
            continue
        bg_like = 0
        risky_text = 0
        for shx in list(getattr(slide, 'shapes', []) or []):
            try:
                if is_primary_text_container(shx):
                    risky_text += 1
                if is_background_preservable_shape(shx, sw, sh):
                    bg_like += 1
            except Exception:
                continue
        score = bg_like * 3 - risky_text * 4
        if score > best_score:
            best_score = score
            best_idx = idx
    if best_idx is None and source_slide_count > 0:
        best_idx = 0
    if best_idx is None:
        return None
    try:
        return duplicate_slide_in_same_prs(prs, prs.slides[int(best_idx)])
    except Exception:
        return None


def _build_prompt_from_sections(
    raw_text: str,
    sections: List[Tuple[str, str]],
    has_markers: bool,
    has_slide_N: bool,
    template_path: Optional[str] = None,
) -> str:
    """
    Промпт: если включён строгий анализ или в тексте есть явные маркеры слайдов,
    ИИ должен быть строгим парсером и не пересобирать структуру.
    Иначе — обычный режим свободной компоновки.
    """

    sec_block = "\n\n".join([f"## {t}\n{c}" for t, c in sections])
    layout_note = _template_layout_prompt_note(template_path)

    if has_slide_N:
        return f"""Ты — редактор презентации, строгий парсер слайдовой разметки.

ТВОЯ ЗАДАЧА
Преобразовать уже размеченный по слайдам текст в JSON, сохранив структуру максимально точно.

КРИТИЧЕСКИЙ ПРИНЦИП
Ты НЕ создаешь новую презентацию.
Ты НЕ улучшаешь структуру.
Ты НЕ пересобираешь материал.
Ты только переносишь уже существующие слайды в JSON.

СЧИТАЙ МАРКЕРАМИ СЛАЙДА ВСЕ ВАРИАНТЫ:
- Слайд 1
- СЛАЙД 1
- Slide 1
- SLIDE 1
- 1 слайд.
- 2 слайд.
- 2-й слайд.
- 3й слайд
- 3-й слайд
- [1-й слайд]
- **[1-й слайд]**
- **[[1-й слайд]]**
- 24-й.
- любые похожие формы, где есть номер и указание на слайд
- опечатку "слад" тоже считать маркером слайда

ПРАВИЛА РАЗБИЕНИЯ
1. Каждый найденный маркер = один отдельный слайд.
2. Весь текст после маркера и до следующего маркера относится к этому слайду.
3. Маркер может быть:
   - на отдельной строке
   - в той же строке, что и заголовок или текст
4. Если до первого маркера есть осмысленный текст, сохрани его как первый слайд.
5. Если номер слайда повторяется, не исправляй нумерацию и не объединяй блоки — сохраняй порядок появления.
6. Если слайд пустой, короткий или состоит только из заголовка раздела, его все равно нужно сохранить.
7. Если слайд содержит только название раздела вроде “Китай”, “ЯПОНИЯ”, “Южная Корея”, это полноценный слайд, не удаляй его.
8. Все, что не вписывается в контекст содержания, игнорируется.

ЧТО ЗАПРЕЩЕНО
- объединять два размеченных слайда в один
- делить один размеченный слайд на несколько
- менять порядок слайдов
- удалять размеченные слайды
- добавлять новые слайды между размеченными
- переписывать содержание в более “красивый” вид
- переводить
- дописывать факты
- создавать логическую структуру поверх исходной

ЧТО РАЗРЕШЕНО
Разрешены только минимальные операции:
1. определить title по первой содержательной строке слайда
2. если внутри слайда есть явный список, вынести его в bullets
3. если внутри одного большого абзаца есть 2 чётко различимые подтемы, можно разделить content на 2 связанных абзаца
4. если явного заголовка нет, дать нейтральный короткий title на том же языке, что и сам слайд
4. если слайд очень длинный (больше 75 слов), то НЕ дели его; просто сохрани основное ужатое содержимое (примерно 40–60 слов) в content
5. Обычный слайд НЕ должен автоматически становиться regular. Если внутри одного большого абзаца есть 2–4 связанные подтемы, лучше вернуть two_texts/three_texts/four_texts с короткими связанными блоками.

РАЗРЕШЕННЫЕ ТИПЫ СЛАЙДОВ
Используй только:
- title (если слайд фактически является титульным или разделительным)
- regular (если у нас есть 1 цельный абзац)
- two_texts|three_texts|four_texts (structured_content длиной 2/3/4)
- bullet_list (если содержание явно оформлено как список)
- quote (только если в исходном тексте есть явная цитата с автором)
- text_image (только если в тексте явно просится визуализация)
- table

ЯЗЫК
- Заголовок делай на том же языке, что и сам слайд
- content и bullets не переводить

{layout_note}

ПРИОРИТЕТЫ
При конфликте правил всегда выбирай:
1. сохранить границы слайда
2. сохранить порядок
3. сохранить текст
4. минимально оформить JSON

ЕСЛИ В ТЕКСТЕ встречаются маркеры изображений вида [IMG_1]:
НЕ ТЕРЯЙ маркеры и не выдумывай новые. Один слайд может содержать 1–3 маркера.
Если 2 или 3 маркера стоят рядом по смыслу, оставляй их на ОДНОМ слайде.
Маркер(ы) ставь ПОСЛЕ текста, к которому относится изображение.
Каждый найденный [IMG_n] ОБЯЗАН попасть в image_markers именно того слайда, где находится связанный с ним текст.
НЕЛЬЗЯ создавать отдельный служебный слайд «Иллюстрации», если в исходном тексте маркер привязан к обычному содержательному слайду.

ЕСЛИ В ТЕКСТЕ встречаются маркеры таблиц вида [TABLE_1]:
НЕ ТЕРЯЙ маркеры и не выдумывай новые.
Каждый найденный [TABLE_n] ОБЯЗАН попасть в table_markers именно того слайда, где должна стоять таблица.
Если таблица относится к содержательному слайду, НЕ выноси её на отдельный служебный слайд.
Для таких слайдов предпочитай slide_type=table.


ФОРМАТ ОТВЕТА
Верни только валидный JSON без пояснений и без markdown.

Схема:
{{
  "slides": [
    {{
      "title": "Заголовок",
      "slide_type": "title|regular|two_texts|three_texts|four_texts|bullet_list|quote|text_image|table",
      "content": ["Абзац 1", "Абзац 2"],
      "bullets": [],
      "structured_content": [],
      "image_markers": [],
      "table_markers": [],
      "notes": ""
    }}
  ]
}}

ТЕКСТ:
{sec_block}
"""

    return f"""Ты — редактор и архитектор презентаций.

ТВОЯ ЗАДАЧА
На основе обычного текста без готовой слайдовой разметки создай НОВЫЙ, логичный план презентации в JSON.

ВАЖНО
- Это режим свободной компоновки.
- Ты МОЖЕШЬ сокращать, перефразировать, перестраивать и группировать материал.
- Ты ОБЯЗАН сохранять порядок абзацев 1:1.
- Ты НЕ должен выдумывать факты, цифры, цитаты, примеры или выводы, которых нет в исходном тексте.

ЦЕЛЬ
Сделать содержательную презентацию с умеренным количеством текста.
Каждый слайд должен содержать в себе Самую важную часть Текста.

СТРУКТУРА
Построй презентацию по логике:
Первый слайд - ТИТУЛЬНИК (Название, описывающие все содержание текста|Авторы)
Последний Слайд - Спасибо за внимание!
Все остальные - Заголовок (должен в пару слов описать содержание слайда)| Текст

КОЛИЧЕСТВО СЛАЙДОВ
- от 8 слайдов МИНИМУМ , включая титульный.
- После того, как ты сгруппируешь текст в умеренный конспект, раздели все по принципу "1 слайд - МИНИМУМ 40 слов конкретной информации из текста".
- Не делай слишком мелкое дробление.
- Не объединяй в один слайд слишком много разных мыслей.

ЯЗЫК
- Заголовки делай на основном языке исходного текста.
- Тело слайдов не переводи.
- Не смешивай языки без необходимости.

ОГРАНИЧЕНИЯ ПО СОДЕРЖАНИЮ
- Для обычного текстового слайда: 40–60 слов. Не превращай большинство смысловых слайдов в single regular, если материал естественно делится на 2–4 блока.
- Для bullet_list: 4–6 пунктов.
- Каждый пункт bullet_list должен быть коротким и самостоятельным.
- Не делай слайды-повторы.
- Не делай “продолжение предыдущего слайда”, если можно нормально упаковать мысль.

РАЗРЕШЕННЫЕ ТИПЫ СЛАЙДОВ
Используй только эти типы:
- title
- regular
- two_texts|three_texts|four_texts
- bullet_list
- quote
- text_image
- table

ПРАВИЛА ДЛЯ ТИПОВ
1. title
- короткий заголовок до 8 слов
- content: подзаголовок / тема / автор, если автор указан в исходнике

2. regular
- один цельный солидный абзац (40-60 слов)
- без воды
- без пересказа всего документа

3. two_texts|three_texts|four_texts
- 2, 3 или 4 коротких, явно разделенных по смыслу, но связанных между собой абзаца. Даже один большой абзац можно разделить на 2–4 связанных блока, если внутри есть несколько подтем.
- structured_content длиной 2/3/4 соответственно
- аналог regular

4. bullet_list
- 4–6 пунктов
- не превращай весь документ в списки

5. quote
- использовать только если есть прямая цитата и указан автор
- не придумывать цитаты
- названия статей/книг в кавычках не считать цитатой

6. text_image
- content: краткий тезис
- notes: 1–2 строки, какой визуал здесь уместен

7. table
- слайд для чистой вставки таблиц

{layout_note}

ЧЕГО НЕЛЬЗЯ ДЕЛАТЬ
- Нельзя выдумывать новые факты.
- Нельзя вставлять фальшивые цитаты.
- Нельзя искусственно “украшать” слайды ради разнообразия.
- Нельзя добавлять image_markers, если они не нужны твоему пайплайну.
- Нельзя терять table_markers, если в тексте уже есть [TABLE_n].

ПЕРЕД ОТВЕТОМ
Мысленно:
1. выдели главные смысловые блоки
2. собери из них логичную историю
3. убери повторы
4. проверь, что каждый слайд нужен
5. проверь, что текст не перегружен

ЕСЛИ В ТЕКСТЕ встречаются маркеры изображений вида [IMG_1]:
НЕ ТЕРЯЙ маркеры и не выдумывай новые. Один слайд может содержать 1–3 маркера.
Если 2 или 3 маркера стоят рядом по смыслу, оставляй их на ОДНОМ слайде.
Маркер(ы) ставь ПОСЛЕ текста, к которому относится изображение.
Каждый найденный [IMG_n] ОБЯЗАН попасть в image_markers именно того слайда, где находится связанный с ним текст.
НЕЛЬЗЯ создавать отдельный служебный слайд «Иллюстрации», если в исходном тексте маркер привязан к обычному содержательному слайду.

ЕСЛИ В ТЕКСТЕ встречаются маркеры таблиц вида [TABLE_1]:
НЕ ТЕРЯЙ маркеры и не выдумывай новые.
Каждый найденный [TABLE_n] ОБЯЗАН попасть в table_markers именно того слайда, где должна стоять таблица.
Если таблица относится к содержательному слайду, НЕ выноси её на отдельный служебный слайд.
Для таких слайдов предпочитай slide_type=table.


ФОРМАТ ОТВЕТА
Верни только валидный JSON без пояснений и без markdown.

Схема:
{{
  "slides": [
    {{
      "title": "Заголовок",
      "slide_type": "title|regular|two_texts|three_texts|four_texts|bullet_list|quote|text_image|table",
      "content": ["Абзац 1", "Абзац 2"],
      "bullets": [],
      "structured_content": [],
      "image_markers": [],
      "table_markers": [],
      "notes": ""
    }}
  ]
}}

ТЕКСТ:
{sec_block}
"""


def _build_prompt_for_single_section(
    outline: List[Tuple[str, str]],
    section_title: str,
    section_text: str,
    has_markers: bool,
    max_slides_for_section: int,
    template_path: Optional[str] = None,
) -> str:
    """Экономия токенов: в prompt уходит только выбранная секция + короткий outline."""
    markers_note = ""
    if has_markers:
        markers_note = (
            "В тексте могут встречаться маркеры [IMG_n] и/или [TABLE_n]. "
            "Не теряй маркеры и не выдумывай новые. Один слайд может содержать 1–3 маркера. "
            "Если 2 или 3 маркера стоят рядом по смыслу, оставляй их на ОДНОМ слайде. "
            "Маркер(ы) ставь ПОСЛЕ текста, к которому относится изображение. "
            "Каждый найденный [IMG_n] обязан попасть в image_markers именно того слайда, где находится связанный с ним текст. Каждый найденный [TABLE_n] обязан попасть в table_markers именно того слайда, где должна стоять таблица. "
            "Нельзя создавать отдельный служебный слайд Иллюстрации, если маркер привязан к обычному содержательному слайду.\n"
        )

    layout_note = _template_layout_prompt_note(template_path)

    outline_lines = []
    for t, s in outline[:24]:
        s = (s or "").strip()
        outline_lines.append(f"- {t}: {s}")

    return f"""Ты — эксперт по созданию презентаций.

Сгенерируй слайды ТОЛЬКО по выбранному разделу «{section_title}».

ТРЕБОВАНИЯ:
- Верни 1–{max_slides_for_section} слайда(ов) по этому разделу.
{layout_note}
- Заголовок: до 10 слов, без точки в конце.
- Обычный слайд: держи мысль на одном слайде.
- bullet_list: 4–7 пунктов, без потери ключевых элементов списка.
- quote: цельная цитата + атрибуция «— Автор».
- Если текста явно больше ~100 слов и это не список/цитата/таблица — сожми до 4–5 тезисов или до 60–80 слов.
- Не делай «(продолжение)» и не переноси мысль на следующий слайд.

{markers_note}

ФОРМАТ ОТВЕТА: верни ТОЛЬКО валидный JSON (без ```), строго по схеме:

{{
  "slides": [
    {{
      "title": "Короткий заголовок",
      "slide_type": "regular|bullet_list|quote|text_image|two_texts|three_texts|four_texts",
      "content": ["Абзац 1", "Абзац 2"],
      "bullets": ["Опционально..."],
      "structured_content": ["Опционально блок 1", "Опционально блок 2"],
      "notes": "Опционально"
    }}
  ]
}}

РАЗДЕЛ «{section_title}»:
{section_text}
"""

# -----------------------------
# План презентации из DOCX
# -----------------------------

def create_presentation_from_docx(
    docx_path: str,
    plan_json_path: str,
    extract_images: bool = True,
    use_markers: bool = True,
    by_sections: bool = False,
    section_filter: str = "",
    max_total_slides: int = 30,
    max_section_slides_cap: int = 5,
    include_tables: bool = True,
    strict_analysis: bool = False,
    template_path: Optional[str] = None,
) -> Tuple[Optional[List[Dict[str, Any]]], List[Dict[str, Any]]]:
    """
    1) (опц.) делает копию docx с маркерами [IMG_n]
    2) извлекает изображения
    3) строит промпт, просит ИИ сделать JSON со слайдами
    4) распределяет картинки по маркерам (и чистит маркеры из текста)
    5) сохраняет plan_json_path
    """
    marked_docx = docx_path
    marker_count = 0
    try:
        max_total_slides = max(1, min(int(max_total_slides or 30), 60))
    except Exception:
        max_total_slides = 30
    try:
        max_section_slides_cap = max(1, min(int(max_section_slides_cap or 5), max(1, max_total_slides)))
    except Exception:
        max_section_slides_cap = min(5, max_total_slides)

    # 1) markers
    if use_markers:
        try:
            marked_docx, marker_count = mark_images_in_docx(docx_path)
        except Exception:
            marked_docx = docx_path
            marker_count = 0

    # 2) read text/sections
    sections = _docx_sections(marked_docx, include_tables=include_tables)
    table_infos: List[Dict[str, Any]] = extract_tables_from_docx(marked_docx) if include_tables else []
    table_anchor_infos = _build_table_anchor_infos_from_sections(sections) if include_tables else []
    raw_text = "\n\n".join([f"{t}\n{c}" for t, c in sections])
    has_slide_N = strict_analysis or _has_explicit_slide_markers(raw_text)
    preferred_total_slides, hard_total_slides = _preferred_and_hard_slide_caps(max_total_slides, has_slide_N, raw_text)
    if has_slide_N:
        by_sections = False

    # 3) extract images
    image_infos: List[Dict[str, Any]] = []
    if extract_images:
        img_paths = extract_images_from_docx(docx_path)
        for i, p in enumerate(img_paths, start=1):
            image_infos.append({"img_num": i, "path": p})

    # 4) prompt -> ai
    print("\n🤖 ПОДГОТОВКА ЗАПРОСА К ИИ")
    print("----------------------------------------")
    print("📑 Режим: РАБОТА С ЗАГОЛОВКАМИ")

    # экономия токенов: генерация по разделам (глава -> глава)
    if by_sections:
        outline = [(t, _local_section_summary(c, 2)) for t, c in sections]
        filt = (section_filter or "").strip().lower()
        chosen = [(t, c) for t, c in sections if (not filt) or (filt in (t or "").lower())]
        if not chosen:
            chosen = sections[:1]

        all_slides: List[Dict[str, Any]] = []
        for t, c in chosen:
            # динамика: чем длиннее секция, тем больше слайдов, но с потолком
            clen = len((c or "").strip())
            max_s = 1
            if clen > 1400:
                max_s = 2
            if clen > 2800:
                max_s = 3
            if clen > 4200:
                max_s = max_section_slides_cap

            prompt = _build_prompt_for_single_section(
                outline=outline,
                section_title=t,
                section_text=c,
                has_markers=((marker_count > 0) or bool(table_infos)),
                max_slides_for_section=max_s,
                template_path=template_path,
            )

            print(f"📤 Раздел: {t} | шаг 1/2: аналитический JSON-черновик...")
            ai_bundle = generate_normalized_json_two_stage(prompt)
            print(f"🧩 Раздел: {t} | шаг 2/2: нормализация и ремонт JSON...")
            slides_part = parse_ai_response_to_slides(ai_bundle.get("normalized_json", ""), allow_ai_repair=False) or []
            for s in slides_part:
                s.setdefault("notes", "")
                # удобно для дебага
                s.setdefault("section", t)
            all_slides.extend(slides_part)

            # мягкий стоп, чтобы не разгонять деку слишком сильно
            if hard_total_slides is not None and len(all_slides) >= hard_total_slides:
                break

        slides = all_slides[:hard_total_slides] if hard_total_slides is not None else all_slides
    else:
        prompt = _build_prompt_from_sections(
            raw_text,
            sections,
            has_markers=((marker_count > 0) or bool(table_infos)),
            has_slide_N=has_slide_N,
            template_path=template_path,
        )
        print("📤 Шаг 1/2: отправляю аналитический запрос к ИИ...")
        ai_bundle = generate_normalized_json_two_stage(prompt)
        print("🧩 Шаг 2/2: нормализация и ремонт JSON...")
        print("🔄 Парсинг нормализованного JSON ответа...")
        slides = parse_ai_response_to_slides(ai_bundle.get("normalized_json", ""), allow_ai_repair=False)
        if not slides:
            return None, image_infos

    # 5) распределение картинок по маркерам [IMG_n] и по контексту вокруг них
    image_anchor_infos = _build_image_anchor_infos_from_sections(sections)
    slides = distribute_images_by_markers(slides, image_infos, image_anchor_infos=image_anchor_infos)
    if include_tables:
        slides = distribute_tables_by_markers(slides, table_infos, table_anchor_infos=table_anchor_infos)
    slides = postprocess_overflow(slides)
    if include_tables:
        slides = _attach_table_metadata(slides)
        slides = _repair_false_table_flags_and_dumps(slides)
    slides = _encourage_slide_variety(slides)

    # 5.1) Титульный: если модель не дала — добавим (НЕ из имени файла)
    doc_title = _extract_doc_title(docx_path)
    if (not has_slide_N) and slides and (slides[0].get("slide_type") != "title"):
        slides.insert(0, {"title": doc_title, "slide_type": "title", "content": "", "content_blocks": [], "bullets": [], "structured_content": []})

    # 5.2) Если модель дала «категорию» в титульнике — сделаем нормальный заголовок
    if slides and slides[0].get("slide_type") == "title" and len(slides) >= 2:
        t0 = (slides[0].get("title") or "").strip()
        t1 = (slides[1].get("title") or "").strip()
        if _looks_like_category(t0) and t1 and len(t1) > len(t0) + 6:
            # переносим короткую «категорию» в подзаголовок (content титульника)
            slides[0]["title"] = t1
            slides[0]["content"] = t0

    # 5.3) Thank-you слайд НЕ добавляем программно.
    # Если модель/пользователь указали его в тексте — просто нормализуем дубликаты.
    slides = _normalize_thanks_slides(slides)

    # лимит по общему числу слайдов: 30 — это мягкая цель, а не жёсткая гильотина.
    if (not has_slide_N) and hard_total_slides is not None and len(slides) > hard_total_slides:
        slides = slides[:hard_total_slides]
    elif (not has_slide_N) and len(slides) > preferred_total_slides:
        try:
            print(f"ℹ️  Слайдов получилось {len(slides)} при целевом лимите {preferred_total_slides}; мягко сохраняю расширенную деку без жёсткой обрезки.")
        except Exception:
            pass

    # 6) типы слайдов (переопределяем безопасно)
    for s in slides:
        has_img = bool(s.get("image_path"))
        s["slide_type"] = s.get("slide_type") or determine_slide_type(s.get("content",""), s.get("title",""), has_img)
        # если модель вернула "content" + "bullets" — контент на слайд собираем из bullets
        if s.get("bullets") and (not s.get("content")):
            s["content"] = "\n".join(f"• {b}" for b in s["bullets"] if str(b).strip())

        # если title пустой — уже нормализовано, но на всякий случай
        if not (s.get("title") or "").strip():
            src = (s.get("content") or "").strip()
            s["title"] = " ".join(src.split()[:6]) or "Слайд"

    # 7) save plan
    data = {"slides": [_serialize_slide_for_plan(s) for s in slides]}
    with open(plan_json_path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

    print(f"✅ План презентации сохранен в: {plan_json_path}")
    return slides, image_infos


def distribute_images_by_markers(
    slides: List[Dict[str, Any]],
    image_infos: List[Dict[str, Any]],
    image_anchor_infos: Optional[List[Dict[str, Any]]] = None,
) -> List[Dict[str, Any]]:
    """
    Строгая привязка изображений к слайдам.

    Правила:
    1. Если ИИ сохранил [IMG_n] / image_markers — это источник истины.
    2. Если ИИ потерял marker в JSON, картинка ищет свой слайд по текстовому
       контексту вокруг маркера в исходном DOCX.
    3. Отдельные слайды «Иллюстрации» автоматически НЕ создаются. Сначала
       распределяем изображения по существующим смысловым слайдам.
    """
    if not slides or not image_infos:
        return slides

    images_by_num: Dict[int, Dict[str, Any]] = {}
    for info in image_infos:
        try:
            num = int(info.get("img_num"))
        except Exception:
            continue
        images_by_num[num] = info

    used_nums: set[int] = set()

    for s in slides:
        marker_nums = _marker_nums_from_slide_payload(s)
        if not marker_nums:
            continue
        for num in marker_nums:
            info = images_by_num.get(num)
            if not info:
                continue
            path = str(info.get("path") or "").strip()
            if not path:
                continue
            _attach_image_to_slide_payload(s, num, path)
            used_nums.add(num)

    anchor_map: Dict[int, Dict[str, Any]] = {}
    for anchor in list(image_anchor_infos or []):
        try:
            n = int(anchor.get("img_num"))
        except Exception:
            continue
        anchor_map[n] = anchor

    total = len(slides)
    candidate_indices = [
        i for i, s in enumerate(slides)
        if not _is_title_info(s, position=i, total=total) and not _is_thanks_info(s, position=i, total=total)
    ]
    if not candidate_indices:
        candidate_indices = list(range(len(slides)))

    assigned_counts: Dict[int, int] = {}
    for idx in candidate_indices:
        assigned_counts[idx] = len([str(x).strip() for x in (slides[idx].get("image_paths") or []) if str(x).strip()])

    remaining_nums = [n for n in sorted(images_by_num) if n not in used_nums]
    remaining_nums.sort(key=lambda n: (int(anchor_map.get(n, {}).get("position", 10**9)), n))

    last_slide_idx: Optional[int] = None
    prev_anchor: Optional[Dict[str, Any]] = None

    for seq_idx, num in enumerate(remaining_nums):
        info = images_by_num.get(num) or {}
        path = str(info.get("path") or "").strip()
        if not path:
            continue

        anchor = anchor_map.get(num, {"img_num": num, "position": seq_idx, "anchor_text": "", "section_title": ""})
        prefer_same = False
        if prev_anchor is not None:
            try:
                same_section = str(prev_anchor.get("section_title") or "") == str(anchor.get("section_title") or "")
                close_pos = abs(int(anchor.get("position", 0)) - int(prev_anchor.get("position", 0))) <= 380
                prefer_same = bool(same_section and close_pos and last_slide_idx is not None and assigned_counts.get(last_slide_idx, 0) < 3)
            except Exception:
                prefer_same = False

        target_idx = _select_best_slide_for_image(
            slides,
            candidate_indices,
            anchor,
            seq_idx=seq_idx,
            seq_total=max(1, len(remaining_nums)),
            assigned_counts=assigned_counts,
            last_slide_idx=last_slide_idx,
            prefer_same=prefer_same,
        )
        if target_idx is None:
            target_idx = candidate_indices[min(seq_idx, len(candidate_indices) - 1)]

        _attach_image_to_slide_payload(slides[target_idx], num, path)
        assigned_counts[target_idx] = assigned_counts.get(target_idx, 0) + 1
        used_nums.add(num)
        last_slide_idx = target_idx
        prev_anchor = anchor

    for s in slides:
        s["content"] = _strip_image_markers_text(s.get("content", "") or "")
        if isinstance(s.get("bullets"), list):
            s["bullets"] = [_strip_image_markers_text(str(b)) for b in s.get("bullets") or []]
            s["bullets"] = [b for b in s["bullets"] if b]
        if isinstance(s.get("structured_content"), list):
            s["structured_content"] = [_strip_image_markers_text(str(b)) for b in s.get("structured_content") or []]
            s["structured_content"] = [b for b in s["structured_content"] if b]
        if isinstance(s.get("content_blocks"), list):
            s["content_blocks"] = [_strip_image_markers_text(str(b)) for b in s.get("content_blocks") or []]
            s["content_blocks"] = [b for b in s["content_blocks"] if b]

    return slides


def _table_marker_nums_from_slide_payload(slide: Dict[str, Any]) -> List[int]:
    nums: List[int] = []
    seen = set()

    def _push(raw: Any) -> None:
        try:
            n = int(str(raw).strip())
        except Exception:
            return
        if n not in seen:
            seen.add(n)
            nums.append(n)

    def _scan(val: Any) -> None:
        if isinstance(val, str):
            for m in _TABLE_MARKER_RE.finditer(val):
                _push(m.group(1))
        elif isinstance(val, list):
            for item in val:
                _scan(item)

    if isinstance(slide.get("table_markers"), list):
        for x in slide.get("table_markers"):
            if isinstance(x, str):
                m = _TABLE_MARKER_RE.search(x)
                if m:
                    _push(m.group(1))
                    continue
                m2 = re.search(r"(\d+)", x)
                if m2:
                    _push(m2.group(1))
                    continue
            _push(x)
    _scan(slide.get("content") or "")
    _scan(slide.get("bullets") if isinstance(slide.get("bullets"), list) else [])
    _scan(slide.get("structured_content") if isinstance(slide.get("structured_content"), list) else [])
    return nums


def _attach_table_to_slide_payload(slide: Dict[str, Any], table_num: int, rows: List[List[str]], style_data: Optional[Dict[str, Any]] = None) -> None:
    rows = _normalize_table_rows(rows)
    if not rows:
        return
    cur_markers: List[int] = []
    seen = set()
    for raw in (slide.get("table_markers") or []):
        try:
            n = int(str(raw).strip())
        except Exception:
            continue
        if n not in seen:
            seen.add(n)
            cur_markers.append(n)
    if table_num not in seen:
        cur_markers.append(table_num)
    slide["table_markers"] = cur_markers
    slide["table_data"] = rows
    if isinstance(style_data, dict) and style_data:
        slide["table_style_data"] = style_data
    slide["gbs_table_required"] = True
    if str(slide.get("slide_type") or "").lower() not in {"title", "quote"}:
        slide["slide_type"] = "table"


def distribute_tables_by_markers(
    slides: List[Dict[str, Any]],
    table_infos: List[Dict[str, Any]],
    table_anchor_infos: Optional[List[Dict[str, Any]]] = None,
) -> List[Dict[str, Any]]:
    """
    Привязка таблиц к слайдам.

    Правила:
    1. Если ИИ сохранил [TABLE_n] / table_markers — это источник истины.
    2. Если marker потерян, ищем лучший существующий слайд по контексту
       вокруг таблицы в исходном DOCX.
    3. После привязки на слайд кладётся исходная структурированная table_data,
       а сами маркеры удаляются из видимого текста.
    """
    if not slides or not table_infos:
        return slides

    tables_by_num: Dict[int, Dict[str, Any]] = {}
    for info in table_infos:
        try:
            num = int(info.get("table_num"))
        except Exception:
            continue
        rows = _normalize_table_rows(info.get("rows"))
        if not rows:
            continue
        tables_by_num[num] = {**info, "rows": rows}

    used_nums: set[int] = set()

    for s in slides:
        marker_nums = _table_marker_nums_from_slide_payload(s)
        if not marker_nums:
            continue
        attached_here = False
        for num in marker_nums:
            if attached_here:
                break
            info = tables_by_num.get(num)
            if not info:
                continue
            _attach_table_to_slide_payload(s, num, info.get("rows") or [], info.get("style_data") if isinstance(info, dict) else None)
            used_nums.add(num)
            attached_here = True

    anchor_map: Dict[int, Dict[str, Any]] = {}
    for anchor in list(table_anchor_infos or []):
        try:
            n = int(anchor.get("table_num"))
        except Exception:
            continue
        anchor_map[n] = anchor

    total = len(slides)
    candidate_indices = [
        i for i, s in enumerate(slides)
        if not _is_title_info(s, position=i, total=total) and not _is_thanks_info(s, position=i, total=total)
    ]
    if not candidate_indices:
        candidate_indices = list(range(len(slides)))

    assigned_counts: Dict[int, int] = {}
    for idx in candidate_indices:
        assigned_counts[idx] = 1 if _normalize_table_rows(slides[idx].get("table_data")) else 0

    remaining_nums = [n for n in sorted(tables_by_num) if n not in used_nums]
    remaining_nums.sort(key=lambda n: (int(anchor_map.get(n, {}).get("position", 10**9)), n))

    last_slide_idx: Optional[int] = None
    for seq_idx, num in enumerate(remaining_nums):
        info = tables_by_num.get(num) or {}
        rows = info.get("rows") or []
        if not rows:
            continue
        anchor = anchor_map.get(num, {"table_num": num, "position": seq_idx, "anchor_text": "", "section_title": ""})
        free_candidate_indices = [i for i in candidate_indices if not _normalize_table_rows(slides[i].get("table_data"))]
        target_idx = _select_best_slide_for_image(
            slides,
            free_candidate_indices or candidate_indices,
            anchor,
            seq_idx=seq_idx,
            seq_total=max(1, len(remaining_nums)),
            assigned_counts=assigned_counts,
            last_slide_idx=last_slide_idx if (free_candidate_indices or candidate_indices) else None,
            prefer_same=False,
        )
        if target_idx is None:
            target_idx = candidate_indices[min(seq_idx, len(candidate_indices) - 1)]
        _attach_table_to_slide_payload(slides[target_idx], num, rows, info.get("style_data") if isinstance(info, dict) else None)
        assigned_counts[target_idx] = assigned_counts.get(target_idx, 0) + 1
        used_nums.add(num)
        last_slide_idx = target_idx

    for s in slides:
        s["content"] = _strip_table_markers_text(s.get("content", "") or "")
        if isinstance(s.get("bullets"), list):
            s["bullets"] = [_strip_table_markers_text(str(b)) for b in s.get("bullets") or []]
            s["bullets"] = [b for b in s["bullets"] if b]
        if isinstance(s.get("structured_content"), list):
            s["structured_content"] = [_strip_table_markers_text(str(b)) for b in s.get("structured_content") or []]
            s["structured_content"] = [b for b in s["structured_content"] if b]
        if isinstance(s.get("content_blocks"), list):
            s["content_blocks"] = [_strip_table_markers_text(str(b)) for b in s.get("content_blocks") or []]
            s["content_blocks"] = [b for b in s["content_blocks"] if b]

    return slides


def postprocess_overflow(slides: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    Консервативная пост-обработка:
    - ничего не режем и не переносим на следующий слайд
    - списки, цитаты, таблицеобразные блоки и structured_content не трогаем
    - только очень длинный обычный текст при необходимости сжимаем до 4–5 тезисов
    """
    if not slides:
        return slides

    def to_sentences(text: str) -> List[str]:
        t = re.sub(r"\s+", " ", (text or "").strip())
        if not t:
            return []
        parts = re.split(r"(?<=[\.!\?])\s+|\s*;\s*", t)
        parts = [p.strip(" \t\n•-—") for p in parts if p and p.strip()]
        out: List[str] = []
        seen = set()
        for p in parts:
            if len(p) < 12:
                continue
            key = p.lower()
            if key in seen:
                continue
            seen.add(key)
            out.append(p)
        return out

    def mk_bullets_from_text(text: str, min_items: int = 4, max_items: int = 5) -> List[str]:
        sents = to_sentences(text)
        if not sents:
            return []
        first = sents[:2]
        rest = sorted(sents[2:], key=len, reverse=True)
        picked: List[str] = []
        seen = set()
        for s in first + rest:
            k = s.lower()
            if k in seen:
                continue
            seen.add(k)
            picked.append(s)
            if len(picked) >= max_items:
                break
        if len(picked) < min_items and len(sents) >= min_items:
            picked = sents[:min_items]
        return picked

    out: List[Dict[str, Any]] = []
    for s in slides:
        st = str(s.get("slide_type") or "regular")
        if st in {"title", "quote"}:
            out.append(s)
            continue

        structured = s.get("structured_content") if isinstance(s.get("structured_content"), list) else []
        bullets = s.get("bullets") if isinstance(s.get("bullets"), list) else []
        content = (s.get("content") or "").strip()

        if structured or bullets:
            out.append(s)
            continue

        if not content:
            out.append(s)
            continue

        is_slide_n = _looks_like_file_slide_marker(str(s.get("title") or ""))
        word_count = _word_count(content)
        looks_like_list = bool(re.search(r"(?m)^\s*(?:[•\-*]|\d+[\.)])\s+", content))
        looks_like_table = ("|" in content) or ("\t" in content)

        if not looks_like_list and not looks_like_table and ((is_slide_n and word_count > 100) or len(content) > 1100):
            compact = mk_bullets_from_text(content, min_items=4, max_items=5)
            if compact:
                s = dict(s)
                s["bullets"] = compact
                s["content"] = ""
                if st not in ("text_image", "quote"):
                    s["slide_type"] = "bullet_list"

        out.append(s)

    return out


# -----------------------------
# Шаблон: quick summary
# -----------------------------

@dataclass
class LayoutSig:
    idx: int
    has_title: bool
    body_count: int
    subtitle_count: int
    picture_count: int
    total_placeholders: int
    body_total_area: int
    body_area_ratio: float
    is_title_only: bool
    has_rotated_or_vertical_text: bool


_VERT_RE = re.compile(r'vert="([^"]+)"', re.I)


def _shape_has_rotated_or_vertical_text(sh: Any) -> bool:
    """True если у шейпа с текстом rotation != 0 или вертикальная ориентация текста."""
    if not getattr(sh, "has_text_frame", False):
        return False
    # rotation
    try:
        if hasattr(sh, "rotation") and abs(float(sh.rotation)) > 1e-3:
            return True
    except Exception:
        pass
    # vertical text (через XML)
    try:
        xml = sh._element.xml  # type: ignore
        m = _VERT_RE.search(xml)
        if m and m.group(1).lower() != "horz":
            return True
    except Exception:
        pass
    return False


def _layout_has_bad_text(prs: Presentation, idx: int) -> bool:
    """Проверяем layout на повернутые/вертикальные текстовые контейнеры (включая группы)."""
    layout = prs.slide_layouts[idx]

    def walk(shapes):
        for sh in shapes:
            yield sh
            try:
                if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                    for sub in walk(sh.shapes):
                        yield sub
            except Exception:
                continue

    for sh in walk(layout.shapes):
        if _shape_has_rotated_or_vertical_text(sh):
            return True
    return False


def _layout_signature(prs: Presentation, idx: int) -> LayoutSig:
    layout = prs.slide_layouts[idx]
    has_title = False
    body = 0
    sub = 0
    pic = 0
    total = 0
    body_area = 0
    sw = int(prs.slide_width)
    sh = int(prs.slide_height)
    slide_area = max(1, sw * sh)
    for ph in layout.placeholders:
        total += 1
        pt = ph.placeholder_format.type  # PP_PLACEHOLDER_TYPE
        if int(pt) in (1, 3):  # TITLE / CENTER_TITLE
            has_title = True
        elif int(pt) in (2, 7):  # BODY / OBJECT
            body += 1
            body_area += int(ph.width) * int(ph.height)
        elif int(pt) == 4:  # SUBTITLE
            sub += 1
            body_area += int(ph.width) * int(ph.height)
        elif int(pt) == 18:  # PICTURE
            pic += 1
    body_ratio = float(body_area) / float(slide_area)
    is_title_only = bool(has_title and (body + sub) == 0)
    has_bad_text = _layout_has_bad_text(prs, idx)
    return LayoutSig(
        idx=idx,
        has_title=has_title,
        body_count=body,
        subtitle_count=sub,
        picture_count=pic,
        total_placeholders=total,
        body_total_area=body_area,
        body_area_ratio=body_ratio,
        is_title_only=is_title_only,
        has_rotated_or_vertical_text=has_bad_text,
    )


def quick_template_summary(template_path: str) -> str:
    prs = Presentation(template_path)
    sigs = [_layout_signature(prs, i) for i in range(len(prs.slide_layouts))]
    sigs_sorted = sorted(sigs, key=lambda s: (s.picture_count, s.body_count + s.subtitle_count, s.total_placeholders), reverse=True)

    lines = []
    lines.append(f"Файл: {Path(template_path).name}")
    lines.append(f"Слайдов в файле: {len(prs.slides)}")
    lines.append(f"Макетов (slide_layouts): {len(prs.slide_layouts)}")
    lines.append("")
    lines.append("Топ-8 макетов по полезности (картинка/текст):")
    for s in sigs_sorted[:8]:
        lines.append(
            f"- layout #{s.idx}: title={int(s.has_title)} body={s.body_count} subtitle={s.subtitle_count} picture={s.picture_count} placeholders={s.total_placeholders} body_area={s.body_area_ratio:.2f} title_only={int(s.is_title_only)}"
        )
    return "\n".join(lines)


# -----------------------------
# Авто-подбор шаблона
# -----------------------------

def pick_best_template_for_plan(plan_file_path: str, templates_dir: str) -> Optional[str]:
    """Очень практичный (неидеальный) скоринг шаблонов: ищем разнообразие layout под типы слайдов."""
    try:
        with open(plan_file_path, "r", encoding="utf-8") as f:
            plan = json.load(f)
        if isinstance(plan, dict) and isinstance(plan.get("slides"), list):
            plan["slides"] = _normalize_plan_content_blocks(plan.get("slides") or [])
        slides = plan["slides"] if isinstance(plan, dict) else plan
    except Exception:
        return None

    need_img = sum(1 for s in slides if (s.get("slide_type") == "text_image") and s.get("image_path"))
    need_bul = sum(1 for s in slides if s.get("slide_type") == "bullet_list")
    need_quote = sum(1 for s in slides if s.get("slide_type") == "quote")

    best_score = -1.0
    best_path = None

    tdir = Path(templates_dir)
    if not tdir.exists():
        return None

    for p in sorted(tdir.glob("*.pptx")):
        try:
            prs = Presentation(str(p))
            sigs = [_layout_signature(prs, i) for i in range(len(prs.slide_layouts))]
            layouts_with_pic = sum(1 for s in sigs if s.picture_count > 0)
            layouts_with_body = sum(1 for s in sigs if (s.body_count + s.subtitle_count) > 0)
            layouts_with_title = sum(1 for s in sigs if s.has_title)

            # базовый скоринг: совпадение потребностей + разнообразие
            score = 0.0
            score += min(layouts_with_pic, max(1, need_img)) * 3.0
            score += min(layouts_with_body, max(1, need_bul)) * 2.0
            score += min(layouts_with_title, 2) * 1.0
            score += (len(set((s.body_count, s.subtitle_count, s.picture_count) for s in sigs)) / max(1, len(sigs))) * 4.0
            score -= (len(prs.slides) / 60.0)  # лёгкий штраф за огромные шаблоны

            if score > best_score:
                best_score = score
                best_path = str(p)
        except Exception:
            continue

    return best_path


# -----------------------------
# Генерация презентации
# -----------------------------

def _derive_dual_output_paths(output_pptx_path: str) -> Dict[str, str]:
    p = Path(output_pptx_path)
    stem = p.stem
    suffix = p.suffix or '.pptx'
    return {
        'basic_minimum': str(p.with_name(f"{stem}_BM{suffix}")),
        'virtuoso': str(p.with_name(f"{stem}_V{suffix}")),
    }


def create_presentations_dual(
    plan_file_path: str,
    template_path: Optional[str] = None,
    output_pptx_path: str = "presentation.pptx",
    templates_dir: Optional[str] = None,
    auto_pick_template: bool = False,
    font_family: Optional[str] = None
) -> Dict[str, Any]:
    outputs = _derive_dual_output_paths(output_pptx_path)
    results: Dict[str, Any] = {'outputs': outputs, 'ok': False, 'modes': {}}
    prev_workflow = os.getenv('PREZAI_WORKFLOW_MODE')
    prev_fill = os.getenv('PREZAI_TEMPLATE_FILL_MODE')
    prev_font = os.getenv('PREZAI_FONT_FAMILY')
    for workflow in ('basic_minimum', 'virtuoso'):
        os.environ['PREZAI_WORKFLOW_MODE'] = workflow
        os.environ['PREZAI_TEMPLATE_FILL_MODE'] = workflow
        if font_family is not None:
            os.environ['PREZAI_FONT_FAMILY'] = str(font_family)
        out = outputs[workflow]
        ok = create_presentation(
            plan_file_path=plan_file_path,
            template_path=template_path,
            output_pptx_path=out,
            templates_dir=templates_dir,
            auto_pick_template=auto_pick_template,
            workflow_mode=workflow,
            font_family=font_family,
        )
        results['modes'][workflow] = {'ok': bool(ok), 'output': out}
    if prev_workflow is None:
        os.environ.pop('PREZAI_WORKFLOW_MODE', None)
    else:
        os.environ['PREZAI_WORKFLOW_MODE'] = prev_workflow
    if prev_fill is None:
        os.environ.pop('PREZAI_TEMPLATE_FILL_MODE', None)
    else:
        os.environ['PREZAI_TEMPLATE_FILL_MODE'] = prev_fill
    if prev_font is None:
        os.environ.pop('PREZAI_FONT_FAMILY', None)
    else:
        os.environ['PREZAI_FONT_FAMILY'] = prev_font
    results['ok'] = all(v.get('ok') for v in results['modes'].values())
    return results


def create_presentation(
    plan_file_path: str,
    template_path: Optional[str] = None,
    output_pptx_path: str = "presentation.pptx",
    templates_dir: Optional[str] = None,
    auto_pick_template: bool = False,
    mode: Optional[str] = None,
    template_fill_mode: Optional[str] = None,
    workflow_mode: Optional[str] = None,
    font_family: Optional[str] = None
) -> bool:
    """    Генерация презентации.

    Режимы:
    - standard: по slide_layouts (быстро, стабильно, но НЕ сохраняет элементы,
      которые лежат прямо на прототипных слайдах)
    - adaptive: по ПРОТОТИПНЫМ слайдам (сохраняет smartart/фигуры/нестандартные сетки)

    Движок:
    - по умолчанию python-pptx
    - COM включается только явно через PREZAI_ENGINE=com или PREZAI_PREFER_COM=1
    """

    if template_fill_mode:
        os.environ["PREZAI_TEMPLATE_FILL_MODE"] = str(template_fill_mode)
    if workflow_mode:
        os.environ["PREZAI_WORKFLOW_MODE"] = str(workflow_mode)
    if font_family:
        os.environ["PREZAI_FONT_FAMILY"] = str(font_family)

    if auto_pick_template:
        print("ℹ️ Автоподбор шаблона отключён: используем только явно выбранный шаблон.")

    # engine routing (единственный пользовательский pipeline)
    engine = os.getenv("PREZAI_ENGINE", "python").strip().lower()
    prefer_com = os.getenv("PREZAI_PREFER_COM", "0").strip().lower() in ("1", "true", "yes")

    if engine in ("python", "python-pptx", "pptx"):
        return _create_presentation_python_pptx(plan_file_path, template_path, output_pptx_path)

    if engine in ("com", "powerpoint"):
        try:
            import win32com.client  # type: ignore
            return _create_presentation_com(plan_file_path, template_path, output_pptx_path)
        except Exception as e:
            print(f"⚠️  COM режим недоступен/сломался ({e}). Перехожу на python-pptx.")
            return _create_presentation_python_pptx(plan_file_path, template_path, output_pptx_path)

    # engine == auto (или неизвестное)
    if prefer_com:
        try:
            import win32com.client  # type: ignore
            return _create_presentation_com(plan_file_path, template_path, output_pptx_path)
        except Exception as e:
            print(f"⚠️  COM режим недоступен/сломался ({e}). Перехожу на python-pptx.")

    return _create_presentation_python_pptx(plan_file_path, template_path, output_pptx_path)


# -----------------------------
# Python-pptx реализация (надёжная)
# -----------------------------

def _delete_slide(prs: Presentation, index: int) -> None:
    """Удаляет слайд (надёжно, без "залипания" старых слайдов)."""
    slide_id_list = prs.slides._sldIdLst  # type: ignore
    if index < 0 or index >= len(slide_id_list):
        return
    sldId = slide_id_list[index]
    rId = sldId.rId
    # сначала дропаем relationship, затем удаляем XML-элемент
    try:
        prs.part.drop_rel(rId)
    except Exception:
        pass
    try:
        slide_id_list.remove(sldId)
    except Exception:
        # fallback
        del slide_id_list[index]


def _build_layout_catalog(prs: Presentation) -> List[LayoutSig]:
    return [_layout_signature(prs, i) for i in range(len(prs.slide_layouts))]


def _pick_first_layout(
    catalog: List[LayoutSig],
    *,
    want_title: bool,
    want_body: bool,
    want_picture: bool,
) -> int:
    """Детерминированный выбор макета без скоринга.

    Это используется в "консервативном" режиме (PREZAI_SMART_LAYOUTS=0),
    чтобы исключить авто-подбор и сделать вывод предсказуемым.
    """
    for sig in catalog:
        if want_title and not sig.has_title:
            continue
        if want_body and sig.body_count <= 0:
            continue
        if (not want_body) and sig.body_count > 0 and (not want_picture):
            # Для титульного/секционного слайда предпочтём макеты без body,
            # если не просили картинку.
            pass
        if want_picture and sig.picture_count <= 0:
            continue
        return sig.idx
    # fallback: первый макет
    return 0


def _fixed_layout_indices(catalog: List[LayoutSig]) -> Dict[str, int]:
    """Набор фиксированных макетов для консервативного режима."""
    title_only = _pick_first_layout(catalog, want_title=True, want_body=False, want_picture=False)
    title_body = _pick_first_layout(catalog, want_title=True, want_body=True, want_picture=False)
    title_body_pic = _pick_first_layout(catalog, want_title=True, want_body=True, want_picture=True)
    return {
        "title_only": title_only,
        "title_body": title_body,
        "title_body_pic": title_body_pic,
    }


def _select_layout_idx(
    catalog: List[LayoutSig],
    slide_type: str,
    need_image: bool,
    used_recent: List[int],
    desired_blocks: int = 1,
    text_len: int = 0,
    used_all: Optional[set] = None,
    strategy: str = "balanced",
) -> int:
    """Скоринг layout по типу и "влезаемости".

    desired_blocks: сколько независимых текстовых блоков нужно (1..4).
    text_len: примерная длина текста (content+bullets+structured) для подбора более "просторного" макета.

    Цель:
    - не брать титульные/секционные макеты под длинный текст
    - не брать макеты с повернутым/вертикальным текстом (если есть альтернатива)
    - избегать "оглавлений" с множеством текстбоксов, когда нужен 1 блок
    """

    # жёсткие отсечки: не брать макеты без места под текст
    MIN_BODY_RATIO_FOR_TEXT = 0.18

    # сперва пытаемся обойтись макетами без bad-text (rotation/vertical)
    candidates = [s for s in catalog if not s.has_rotated_or_vertical_text]
    if not candidates:
        candidates = list(catalog)

    best = (None, -1e18)

    # эвристика "ёмкости": 900 символов соответствует ~30% площади под текст
    def est_capacity(sig: LayoutSig) -> int:
        if sig.body_area_ratio <= 0.01:
            return 0
        scale = sig.body_area_ratio / 0.30
        return int(900 * max(0.55, min(scale, 2.2)))

    for sig in candidates:
        # базовые запреты
        if slide_type != "title":
            if sig.is_title_only:
                continue
            if _layout_is_probably_toc(sig):
                continue
            if (sig.body_count + sig.subtitle_count) > 0 and sig.body_area_ratio < MIN_BODY_RATIO_FOR_TEXT:
                continue
            # секционные/титульные макеты часто имеют только SUBTITLE
            if sig.body_count == 0 and sig.subtitle_count <= 1 and slide_type in ("regular", "bullet_list"):
                continue

        score = 0.0

        # title presence almost always good
        score += 2.0 if sig.has_title else -1.0

        text_blocks = sig.body_count + sig.subtitle_count

        # избегаем layouts без BODY под нормальный текст
        if slide_type in ("regular", "bullet_list", "quote") and sig.body_count == 0:
            score -= 5.0

        # match blocks: когда нужен 1 блок — штрафуем многоколонку/оглавление
        db = max(1, min(int(desired_blocks or 1), 4))
        if db == 1:
            score -= 0.7 * max(0, text_blocks - 1)
        else:
            if text_blocks >= db:
                score += 2.2 - 0.4 * max(0, text_blocks - db)
            else:
                score -= 3.0 * (db - text_blocks)

        # типовые предпочтения
        if slide_type == "title":
            score += 6.0 if sig.subtitle_count > 0 else 0.5
            score -= 2.0 if sig.picture_count > 0 else 0.0

        elif slide_type == "text_image":
            score += 6.0 if sig.picture_count > 0 else -2.0
            score += 2.0 if text_blocks > 0 else -4.0

        elif slide_type == "bullet_list":
            score += 6.0 if text_blocks > 0 else -3.0
            score += 1.0 if sig.body_count > 0 else 0.0
            score -= 2.0 if sig.picture_count > 0 else 0.0

        elif slide_type == "quote":
            score += 4.0 if text_blocks > 0 else -2.0
            score += 1.0 if sig.subtitle_count > 0 else 0.0

        else:  # regular
            score += 4.0 if text_blocks > 0 else -2.0
            score += 1.0 if sig.body_count == 1 else 0.0

        # need_image soft constraint
        if need_image and sig.picture_count > 0:
            score += 2.0
        elif need_image and sig.picture_count == 0:
            score -= 1.5

        # влезаемость: если текст большой — поднимаем макеты с большей площадью
        if slide_type != "title" and text_len:
            cap = est_capacity(sig)
            if cap > 0:
                ratio = float(text_len) / float(cap)
                if ratio <= 1.0:
                    score += 1.5 - abs(1.0 - ratio) * 1.2
                else:
                    score -= 3.0 * (ratio - 1.0)

        # предпочитаем макеты с большим body_area_ratio
        if slide_type != "title":
            score += sig.body_area_ratio * 4.0

        # diversity penalty
        if sig.idx in used_recent:
            score -= 3.0

        # v4.3 coverage strategy: поощряем ещё не использованные пригодные макеты
        try:
            if strategy == 'coverage' and isinstance(used_all, set):
                if sig.idx not in used_all:
                    score += 2.4
                else:
                    score -= 0.2
        except Exception:
            pass

        # prefer not-too-many placeholders
        score -= max(0, sig.total_placeholders - 4) * 0.55

        if score > best[1]:
            best = (sig.idx, score)

    return int(best[0] if best[0] is not None else 0)


def _iter_text_shapes(slide) -> List[Any]:
    """Все shape с текстом (включая placeholders и текстбоксы)."""
    out = []
    for sh in _walk_shapes(slide.shapes):
        if getattr(sh, "has_text_frame", False):
            out.append(sh)
    return out


def _walk_shapes(shapes) -> Any:
    """Рекурсивный обход shapes, включая GROUP."""
    for sh in shapes:
        yield sh
        try:
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                for sub in _walk_shapes(sh.shapes):
                    yield sub
        except Exception:
            continue


def _title_shape(slide) -> Optional[Any]:
    # стандартный способ
    try:
        if slide.shapes.title and is_primary_text_container(slide.shapes.title):
            return slide.shapes.title
    except Exception:
        pass

    # иначе ищем placeholder Title/CenterTitle
    for sh in _walk_shapes(slide.shapes):
        if getattr(sh, "is_placeholder", False):
            try:
                pt = int(sh.placeholder_format.type)
            except Exception:
                pt = -1
            if pt in (1, 3) and is_primary_text_container(sh):
                return sh

    # иначе — самый верхний БЕЗОПАСНЫЙ текстовый контейнер
    texts = [s for s in _iter_text_shapes(slide) if is_primary_text_container(s)]
    if not texts:
        return None
    texts.sort(key=lambda s: (int(getattr(s, "top", 0) or 0), int(getattr(s, "left", 0) or 0)))
    return texts[0]




def _shape_is_decorative_text_target(sh: Any, slide: Any = None) -> bool:
    """Возвращает True для текстовых фигур, в которые НЕЛЬЗЯ писать основной контент.

    Главная цель — не записывать текст в декоративные звёзды, бейджи, freeform-фигуры,
    маркеры 1/2/3, Phase 01 и прочие небольшие акцентные элементы.
    """
    if sh is None or not getattr(sh, "has_text_frame", False):
        return True

    try:
        txt = (sh.text_frame.text or '').strip()
    except Exception:
        txt = ''

    if _is_image_slot_label_text(txt):
        return True

    try:
        st = sh.shape_type
    except Exception:
        st = None

    try:
        w = int(getattr(sh, 'width', 0) or 0)
        h = int(getattr(sh, 'height', 0) or 0)
    except Exception:
        w = h = 0
    area = max(0, w * h)

    try:
        if slide is not None:
            prs0 = slide.part.package.presentation_part.presentation
            sw = int(prs0.slide_width)
            shh = int(prs0.slide_height)
        else:
            sw = 13 * EMU_PER_INCH
            shh = int(7.5 * EMU_PER_INCH)
    except Exception:
        sw = 13 * EMU_PER_INCH
        shh = int(7.5 * EMU_PER_INCH)

    # placeholders безопаснее всего, кроме мелких маркеров/номеров
    if getattr(sh, 'is_placeholder', False):
        try:
            pt = int(sh.placeholder_format.type)
        except Exception:
            pt = -1
        if pt in (2, 4, 7):
            if _is_contract_marker_text(txt) and w <= int(sw * 0.16) and h <= int(shh * 0.12):
                return True
            return False
        return True

    # Явные текстбоксы обычно допустимы, но фильтруем слишком мелкие/маркерные
    if st == MSO_SHAPE_TYPE.TEXT_BOX:
        if _is_contract_marker_text(txt):
            return True
        if txt and len(txt) <= 6 and area <= int(sw * shh * 0.012):
            return True
        return False

    # FREEFORM и AUTO_SHAPE по умолчанию считаем декоративными.
    # Основной текст пишем только в placeholders и обычные TEXT_BOX.
    if st == MSO_SHAPE_TYPE.FREEFORM:
        return True

    if st == MSO_SHAPE_TYPE.AUTO_SHAPE:
        return True

    # Всё прочее с текстом считаем слишком рискованным как основной body-target
    return True


def _prioritize_empty_body_shapes(shapes: List[Any]) -> List[Any]:
    def _key(s: Any):
        try:
            txt = (s.text_frame.text or '').strip()
        except Exception:
            txt = ''
        empty_rank = 0 if not txt else 1
        return (empty_rank, -_shape_area(s), int(getattr(s, 'top', 0) or 0), int(getattr(s, 'left', 0) or 0))
    return sorted(list(shapes or []), key=_key)



def _force_shape_text_rgb(shape: Any, rgb: Tuple[int, int, int] = (0, 0, 0)) -> None:
    if shape is None or not getattr(shape, "has_text_frame", False):
        return
    try:
        rr, gg, bb = rgb
        color = RGBColor(int(rr), int(gg), int(bb))
    except Exception:
        return
    try:
        for p in list(shape.text_frame.paragraphs or []):
            try:
                p.font.color.rgb = color
            except Exception:
                pass
            for r in list(getattr(p, "runs", []) or []):
                try:
                    r.font.color.rgb = color
                except Exception:
                    pass
    except Exception:
        pass


def _body_shapes(slide) -> List[Any]:
    placeholders: List[Any] = []
    safe_textboxes: List[Any] = []
    risky_textboxes: List[Any] = []

    for sh in _walk_shapes(slide.shapes):
        if not getattr(sh, "has_text_frame", False):
            continue
        if getattr(sh, "is_placeholder", False):
            try:
                pt = int(sh.placeholder_format.type)
            except Exception:
                pt = -1
            try:
                txt = (sh.text_frame.text or "").strip()
            except Exception:
                txt = ""
            if pt in (2, 7, 4) and not _is_image_slot_label_text(txt):
                placeholders.append(sh)
        else:
            if _shape_is_decorative_text_target(sh, slide):
                risky_textboxes.append(sh)
            else:
                safe_textboxes.append(sh)

    t = _title_shape(slide)
    placeholders = [s for s in placeholders if s is not t]
    safe_textboxes = [s for s in safe_textboxes if s is not t]
    risky_textboxes = [s for s in risky_textboxes if s is not t]

    def area(s):
        try:
            return int(s.width) * int(s.height)
        except Exception:
            return 0

    placeholders.sort(key=area, reverse=True)
    safe_textboxes.sort(key=area, reverse=True)
    risky_textboxes.sort(key=area, reverse=True)

    # сначала placeholders, потом безопасные text boxes.
    # Рискованные фигуры (AUTO_SHAPE/FREEFORM и др.) больше не используем как аварийный fallback.
    combined = placeholders + safe_textboxes
    return combined



def _ordered_fill_targets_for_slide(slide: Any, text_shapes: List[Any], card_groups: Optional[List[Any]] = None) -> List[Any]:
    """Приоритетный список body-целей для РАВНОМЕРНОГО заполнения.

    Для карточных/numbered layouts сначала берём body_shape карточек, чтобы не заполнять
    маленькие title/caption контейнеры и не трогать marker-блоки типа 1/2/3 или Phase 01.
    """
    cands: List[Any] = []
    if card_groups:
        for cg in card_groups:
            sh = getattr(cg, 'body_shape', None) or getattr(cg, 'title_shape', None)
            if sh is None:
                continue
            if _shape_is_decorative_text_target(sh, slide):
                continue
            cands.append(sh)
    else:
        cands.extend(list(text_shapes or []))

    uniq: List[Any] = []
    seen = set()
    for sh in cands:
        try:
            key = id(sh._element)
        except Exception:
            key = id(sh)
        if key in seen:
            continue
        seen.add(key)
        uniq.append(sh)

    try:
        uniq = _prioritize_empty_body_shapes(uniq)
    except Exception:
        pass
    return uniq


def _picture_placeholders(slide) -> List[Any]:
    phs = []
    for sh in _walk_shapes(slide.shapes):
        if getattr(sh, "is_placeholder", False):
            if int(sh.placeholder_format.type) == 18:  # PICTURE
                phs.append(sh)
    return phs

def _remove_shape(shape: Any) -> None:
    """Удаление shape из слайда (внутренний API python-pptx)."""
    try:
        el = shape._element  # type: ignore
        el.getparent().remove(el)
    except Exception:
        pass


def _picture_shapes(slide) -> List[Any]:
    """Все картинки-шейпы (не placeholders)."""
    pics = []
    for sh in _walk_shapes(slide.shapes):
        try:
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE and not getattr(sh, "is_placeholder", False):
                pics.append(sh)
        except Exception:
            continue
    return pics


def _shape_area(sh: Any) -> int:
    try:
        return int(sh.width) * int(sh.height)
    except Exception:
        return 0


def _normalize_text_block(text: Any) -> str:
    raw = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    raw = re.sub(r"\n{3,}", "\n\n", raw)
    parts = [ln.strip() for ln in raw.split("\n")]
    while parts and not parts[0]:
        parts.pop(0)
    while parts and not parts[-1]:
        parts.pop()
    return "\n".join(parts).strip()


def _normalize_body_lines(lines: Any) -> List[str]:
    if isinstance(lines, str):
        raw_lines = _normalize_text_block(lines).splitlines()
    else:
        raw_lines = []
        for item in (lines or []):
            txt = _normalize_text_block(item)
            if txt:
                raw_lines.extend(txt.splitlines())
    cleaned: List[str] = []
    prev_blank = True
    for ln in raw_lines:
        val = str(ln).strip()
        if not val:
            if not prev_blank:
                cleaned.append("")
            prev_blank = True
            continue
        cleaned.append(val)
        prev_blank = False
    while cleaned and not cleaned[0]:
        cleaned.pop(0)
    while cleaned and not cleaned[-1]:
        cleaned.pop()
    return cleaned or [""]


def _remove_extra_tf_paragraphs(tf: Any, keep_count: int) -> None:
    keep_count = max(1, int(keep_count or 1))
    try:
        while len(list(getattr(tf, "paragraphs", []) or [])) > keep_count:
            paras = list(getattr(tf, "paragraphs", []) or [])
            p = paras[-1]
            pel = getattr(p, "_element", None) or getattr(p, "_p", None)
            if pel is None or pel.getparent() is None:
                break
            pel.getparent().remove(pel)
    except Exception:
        pass


def _image_px_size(path: str) -> Optional[Tuple[int, int]]:
    if Image is None or not path or not os.path.exists(path):
        return None
    try:
        with Image.open(path) as im:
            w, h = im.size
        if w > 0 and h > 0:
            return int(w), int(h)
    except Exception:
        return None
    return None


def _contain_rect_for_image(img_path: str, left: int, top: int, width: int, height: int) -> Tuple[int, int, int, int]:
    width = int(width or 0)
    height = int(height or 0)
    left = int(left or 0)
    top = int(top or 0)
    if width <= 0 or height <= 0:
        return left, top, max(1, width), max(1, height)
    size = _image_px_size(img_path)
    if not size:
        return left, top, width, height
    iw, ih = size
    scale = min(float(width) / float(max(1, iw)), float(height) / float(max(1, ih)))
    new_w = max(1, int(round(iw * scale)))
    new_h = max(1, int(round(ih * scale)))
    new_left = left + max(0, (width - new_w) // 2)
    new_top = top + max(0, (height - new_h) // 2)
    return int(new_left), int(new_top), int(new_w), int(new_h)


def _add_picture_contained(slide: Any, img_path: str, left: int, top: int, width: int, height: int):
    if not img_path or not os.path.exists(img_path):
        return None
    try:
        l2, t2, w2, h2 = _contain_rect_for_image(img_path, left, top, width, height)
        return slide.shapes.add_picture(img_path, l2, t2, width=w2, height=h2)
    except Exception:
        return None


def _unique_existing_image_paths(info: Dict[str, Any]) -> List[str]:
    vals: List[str] = []
    if isinstance(info.get("image_paths"), list):
        vals.extend(str(x).strip() for x in info.get("image_paths") if str(x).strip())
    if str(info.get("image_path") or "").strip():
        vals.append(str(info.get("image_path")).strip())
    uniq: List[str] = []
    seen = set()
    for path in vals:
        if not path or path in seen:
            continue
        seen.add(path)
        if os.path.exists(path):
            uniq.append(path)
    return uniq


def _shape_rect(shape: Any) -> Tuple[int, int, int, int]:
    return int(getattr(shape, "left", 0) or 0), int(getattr(shape, "top", 0) or 0), max(1, int(getattr(shape, "width", 0) or 1)), max(1, int(getattr(shape, "height", 0) or 1))


def _grid_rects(left: int, top: int, width: int, height: int, count: int) -> List[Tuple[int, int, int, int]]:
    count = max(0, int(count or 0))
    if count <= 0:
        return []
    left = int(left or 0)
    top = int(top or 0)
    width = max(1, int(width or 1))
    height = max(1, int(height or 1))
    if count == 1:
        return [(left, top, width, height)]
    gap_x = max(1, int(width * 0.06))
    gap_y = max(1, int(height * 0.06))
    if count == 2:
        if height >= width:
            box_h = max(1, (height - gap_y) // 2)
            return [
                (left, top, width, box_h),
                (left, top + box_h + gap_y, width, max(1, height - box_h - gap_y)),
            ]
        box_w = max(1, (width - gap_x) // 2)
        return [
            (left, top, box_w, height),
            (left + box_w + gap_x, top, max(1, width - box_w - gap_x), height),
        ]
    if count == 3:
        if height >= width:
            top_h = max(1, int(round(height * 0.47)))
            bottom_h = max(1, height - top_h - gap_y)
            bot_w = max(1, (width - gap_x) // 2)
            return [
                (left, top, width, top_h),
                (left, top + top_h + gap_y, bot_w, bottom_h),
                (left + bot_w + gap_x, top + top_h + gap_y, max(1, width - bot_w - gap_x), bottom_h),
            ]
        left_w = max(1, int(round(width * 0.47)))
        right_w = max(1, width - left_w - gap_x)
        bot_h = max(1, (height - gap_y) // 2)
        return [
            (left, top, left_w, height),
            (left + left_w + gap_x, top, right_w, bot_h),
            (left + left_w + gap_x, top + bot_h + gap_y, right_w, max(1, height - bot_h - gap_y)),
        ]
    cols = 2 if count <= 4 else 3
    rows = int(math.ceil(count / float(cols)))
    cell_w = max(1, (width - gap_x * (cols - 1)) // cols)
    cell_h = max(1, (height - gap_y * (rows - 1)) // rows)
    rects: List[Tuple[int, int, int, int]] = []
    for idx in range(count):
        r = idx // cols
        c = idx % cols
        rects.append((left + c * (cell_w + gap_x), top + r * (cell_h + gap_y), cell_w, cell_h))
    return rects


def _fallback_image_region(slide: Any, text_shapes: List[Any], alternation_left: bool, desired_count: int) -> Tuple[int, int, int, int]:
    prs = slide.part.package.presentation_part.presentation
    sw = int(prs.slide_width)
    sh = int(prs.slide_height)
    pad_x = int(sw * 0.06)
    pad_y = int(sh * 0.22)
    gap = int(sw * 0.03)
    if text_shapes:
        try:
            min_left = min(int(getattr(s, "left", 0) or 0) for s in text_shapes)
            max_right = max(int(getattr(s, "left", 0) or 0) + int(getattr(s, "width", 0) or 0) for s in text_shapes)
        except Exception:
            min_left = int(sw * 0.44)
            max_right = int(sw * 0.56)
    else:
        min_left = int(sw * 0.44)
        max_right = int(sw * 0.56)

    if alternation_left:
        left = pad_x
        width = max(1, min(int(sw * 0.38), max(1, min_left - gap - left)))
    else:
        left = min(max_right + gap, int(sw * 0.60))
        width = max(1, min(int(sw * 0.38), max(1, sw - pad_x - left)))
    if width < int(sw * 0.18):
        left = pad_x if alternation_left else int(sw * 0.56)
        width = int(sw * 0.34)
    top = pad_y
    height = int(sh * 0.58)
    if desired_count >= 3:
        height = int(sh * 0.62)
        top = int(sh * 0.20)
    return int(left), int(top), int(width), int(height)


def _place_images_on_slide(
    slide: Any,
    image_paths: List[str],
    *,
    body_shapes: List[Any],
    text_shapes: List[Any],
    pic_ph: List[Any],
    existing_pics: List[Any],
    img_box_shapes: List[Any],
    alternation_left: bool,
) -> List[Any]:
    valid_paths = [str(p).strip() for p in (image_paths or []) if str(p).strip() and os.path.exists(str(p).strip())]
    if not valid_paths:
        return []
    desired_count = len(valid_paths)

    rects: List[Tuple[int, int, int, int]] = []
    removable: List[Any] = []
    seen_rects = set()

    def add_rect(shape: Any):
        try:
            rect = _shape_rect(shape)
        except Exception:
            return
        if rect in seen_rects:
            return
        seen_rects.add(rect)
        rects.append(rect)
        removable.append(shape)

    for sh in list(img_box_shapes or []):
        add_rect(sh)
        if len(rects) >= desired_count:
            break

    pic_candidates = sorted(list(pic_ph or []), key=_shape_area, reverse=True)
    for sh in pic_candidates:
        add_rect(sh)
        if len(rects) >= desired_count:
            break

    pic_shapes = sorted(list(existing_pics or []), key=_shape_area, reverse=True)
    for sh in pic_shapes:
        add_rect(sh)
        if len(rects) >= desired_count:
            break

    if len(rects) < desired_count:
        region = _fallback_image_region(slide, text_shapes or body_shapes, alternation_left, desired_count)
        for rect in _grid_rects(*region, desired_count - len(rects)):
            if rect in seen_rects:
                continue
            seen_rects.add(rect)
            rects.append(rect)

    inserted: List[Any] = []
    for path, rect in zip(valid_paths, rects[:desired_count]):
        left, top, width, height = rect
        pic = _add_picture_contained(slide, path, left, top, width, height)
        if pic is not None:
            inserted.append(pic)

    for sh in removable:
        try:
            _remove_shape(sh)
        except Exception:
            pass

    return inserted


def _cleanup_unused_text(slide, keep_el_ids: set[int]) -> None:
    """
    Очищает лишние текстовые элементы на слайде, которые часто несут "старый контекст".
    Служебные placeholders (дата/номер/футер) оставляем.
    """
    for sh in _walk_shapes(slide.shapes):
        if not getattr(sh, "has_text_frame", False):
            continue
        # ВАЖНО: python-pptx создаёт новые wrapper-объекты при обходе коллекций shapes,
        # поэтому нельзя сравнивать id(shape) (они нестабильны).
        # Сравниваем по id XML-элемента (стабильно в пределах слайда).
        try:
            if id(sh._element) in keep_el_ids:
                continue
        except Exception:
            pass
        if getattr(sh, "is_placeholder", False):
            try:
                pt = int(sh.placeholder_format.type)
                if pt in (12, 13, 14, 15, 16):  # DATE/SLIDE_NUMBER/HEADER/FOOTER variants
                    continue
                if pt == 18:  # PICTURE placeholder — текст в нём не нужен
                    continue
            except Exception:
                pass
        try:
            tf = sh.text_frame
            _old_text = (tf.text or "").strip()
            if _old_text:
                if _is_contract_marker_text(_old_text):
                    continue
                tf.clear()
                tf.text = ""
        except Exception:
            pass

def _replace_largest_picture(slide, img_path: str):
    """
    Заменяет самую крупную картинку на слайде новой картинкой без обрезки
    и с сохранением исходных пропорций.
    Возвращает новый shape или None.
    """
    pics = _picture_shapes(slide)
    if not pics:
        return None
    pics.sort(key=_shape_area, reverse=True)
    target = pics[0]
    try:
        left, top, width, height = target.left, target.top, target.width, target.height
        _remove_shape(target)
        return _add_picture_contained(slide, img_path, left, top, width, height)
    except Exception:
        return None


def _remove_large_pictures_if_not_needed(slide, min_frac: float = 0.10) -> None:
    """
    Если картинка не нужна, но на слайде/лейауте оказались примеры (фото/скриншоты) — убираем КРУПНЫЕ.
    При этом:
    - не трогаем почти-полноэкранные картинки (часто это фон фирстиля);
    - не трогаем мелкие логотипы/иконки.
    """
    prs = slide.part.package.presentation_part.presentation
    sw = int(prs.slide_width)
    sh = int(prs.slide_height)
    slide_area = max(1, sw * sh)

    for pic in _picture_shapes(slide):
        area = _shape_area(pic)
        ratio = float(area) / float(slide_area)
        # мелкие иконки/логотипы
        if ratio < 0.06:
            continue
        # фоновые «почти на весь слайд»
        if ratio >= 0.80:
            continue
        if area >= int(slide_area * min_frac):
            _remove_shape(pic)


def _remove_large_pictures_except(slide, keep_shapes: List[Any], min_frac: float = 0.10) -> None:
    """
    Если картинка НУЖНА и мы её поставили, часто остаются другие «примерные» картинки (скриншоты, фото из прототипа).
    Удаляем все крупные PICTURE-шейпы, кроме тех, что мы явно оставляем.
    При этом:
    - не трогаем почти-полноэкранные картинки (часто это фон фирстиля);
    - не трогаем мелкие логотипы/иконки.
    Важно: placeholders-картинки сюда не попадают (мы их не трогаем).
    """
    prs = slide.part.package.presentation_part.presentation
    sw = int(prs.slide_width)
    sh = int(prs.slide_height)
    slide_area = max(1, sw * sh)

    keep_el_ids = set()
    for ks in keep_shapes or []:
        try:
            keep_el_ids.add(id(ks._element))
        except Exception:
            pass

    for pic in _picture_shapes(slide):
        try:
            if id(pic._element) in keep_el_ids:
                continue
            area = _shape_area(pic)
            ratio = float(area) / float(slide_area)
            if ratio < 0.06:
                continue
            if ratio >= 0.80:
                continue
            if area >= int(slide_area * min_frac):
                _remove_shape(pic)
        except Exception:
            continue


def _looks_like_footer(shape: Any, sw: int, sh: int) -> bool:
    """Грубая эвристика: текстовый футер (внизу слайда, небольшой по высоте)."""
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
    if width < int(sw * 0.20):
        return False
    # футер обычно узкий/невысокий
    try:
        if _shape_area(shape) > int(sw * sh * 0.07):
            return False
    except Exception:
        pass

    # часто футер растянут по низу
    if left <= int(sw * 0.15) and width >= int(sw * 0.55):
        return True

    # или небольшой правый блок (номер/дата/сайт)
    if left >= int(sw * 0.65) and width <= int(sw * 0.35):
        return True

    return True


def _looks_like_logo_text(shape: Any, sw: int, sh: int, text: str) -> bool:
    """Очень грубая эвристика «похоже на бренд/логотип-текст»: маленький, вверху слева."""
    try:
        if int(shape.top) > int(sh * 0.20):
            return False
        if int(shape.left) > int(sw * 0.40):
            return False
        if _shape_area(shape) > int(sw * sh * 0.045):
            return False
    except Exception:
        return False
    t = (text or "").strip()
    if len(t) > 60:
        return False
    # если много цифр/формул — это точно не логотип
    if re.search(r"\d", t):
        return False
    return True


def _sanitize_shape_text(shape: Any, sw: int, sh: int) -> None:
    """Чистит «старый контекст» в template layout/master НЕ удаляя shape."""
    if not getattr(shape, "has_text_frame", False):
        return
    if getattr(shape, "is_placeholder", False):
        # placeholders заполняются на каждом слайде — трогать layout placeholder не нужно
        return
    try:
        text = (shape.text_frame.text or "").strip()
    except Exception:
        text = ""
    if not text:
        return

    # оставляем футер/копирайт
    if _looks_like_footer(shape, sw, sh) and ("©" in text or len(text) <= 40):
        return
    # оставляем маленький брендовый текст в углу
    if _looks_like_logo_text(shape, sw, sh, text):
        return

    # в остальных случаях — чистим
    try:
        shape.text_frame.clear()
        shape.text_frame.text = ""
    except Exception:
        try:
            shape.text = ""
        except Exception:
            pass


def _sanitize_shape_picture(shape: Any, sw: int, sh: int) -> None:
    """Убирает «примерные» картинки в layout/master (осторожно: фон не трогаем)."""
    try:
        if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
            return
    except Exception:
        return
    # placeholders-картинки трогать нельзя
    if getattr(shape, "is_placeholder", False):
        return
    try:
        area = _shape_area(shape)
        slide_area = max(1, sw * sh)
        ratio = float(area) / float(slide_area)
    except Exception:
        return

    # логотипы обычно маленькие
    if ratio < 0.06:
        return
    # фоновые картинки часто занимают почти весь слайд — оставляем
    if ratio >= 0.80:
        return
    # «контентные примерные» обычно 10–70% площади
    if 0.10 <= ratio <= 0.70:
        # оставим верхний левый «герой-бренд», если это явно часть фирстиля
        try:
            if int(shape.top) < int(sh * 0.22) and int(shape.left) < int(sw * 0.40) and ratio <= 0.16:
                return
        except Exception:
            pass
        _remove_shape(shape)


def sanitize_template_text(prs: Presentation) -> None:
    """Гарантированно убирает «примерные» надписи/тексты из masters/layouts шаблона."""
    sw = int(prs.slide_width)
    sh = int(prs.slide_height)

    # master shapes наследуются везде
    for master in getattr(prs, "slide_masters", []):
        for shx in _walk_shapes(master.shapes):
            _sanitize_shape_text(shx, sw, sh)
            if os.getenv("PREZAI_SANITIZE_TEMPLATE_PICS", "1").strip().lower() not in ("0", "false", "no"):
                _sanitize_shape_picture(shx, sw, sh)

    # layout shapes тоже могут содержать примерные текстбоксы
    for layout in getattr(prs, "slide_layouts", []):
        for shx in _walk_shapes(layout.shapes):
            _sanitize_shape_text(shx, sw, sh)
            if os.getenv("PREZAI_SANITIZE_TEMPLATE_PICS", "1").strip().lower() not in ("0", "false", "no"):
                _sanitize_shape_picture(shx, sw, sh)


def debug_dump_slide(slide, slide_idx: int, max_chars: int = 30) -> None:
    """Временный dump shapes (для диагностики «старого контекста»)."""
    print(f"\n--- SLIDE {slide_idx} ---")
    for i, sh in enumerate(_walk_shapes(slide.shapes), start=1):
        st = getattr(sh, "shape_type", None)
        sid = None
        try:
            sid = int(getattr(sh, "shape_id", None) or 0)
        except Exception:
            sid = None
        elid = None
        try:
            elid = id(sh._element)
        except Exception:
            elid = None
        is_ph = getattr(sh, "is_placeholder", False)
        ph_type = None
        if is_ph:
            try:
                ph_type = int(sh.placeholder_format.type)
            except Exception:
                ph_type = "?"
        has_text = getattr(sh, "has_text_frame", False)
        txt = ""
        if has_text:
            try:
                txt = (sh.text_frame.text or "").replace("\n", " ").strip()
            except Exception:
                txt = ""
        print(f"{i:02d} | id={sid} el={elid} | {st} | ph={is_ph}({ph_type}) | text={bool(txt)} | '{txt[:max_chars]}'")


def scan_pptx_for_forbidden_terms(
    pptx_path: str,
    patterns: Optional[List[str]] = None,
    max_hits: int = 50,
) -> List[Dict[str, str]]:
    """Пост-проверка: ищет «чужие домены» в тексте слайдов/мастеров/лейаутов."""
    if patterns is None:
        patterns = [
            r"\bqt\b|qpainter",
            r"парето|arrow\s*[-–]?\s*debreu|эрроу|дебре",
            r"Для\s+(ДВУХ|ЧЕТЫРЕХ)\s+процесс",
            r"\bT\s*1\b|\bT\s*2\b|Ep\s*=|\bсек\b",
        ]
    rex = re.compile("|".join(f"({p})" for p in patterns), re.IGNORECASE)

    prs = Presentation(pptx_path)
    hits: List[Dict[str, str]] = []

    def check_text(where: str, slide_no: int, text: str):
        if not text:
            return
        t = re.sub(r"\s+", " ", text).strip()
        m = rex.search(t)
        if not m:
            return
        frag = t[max(0, m.start()-40):m.end()+40]
        hits.append({"slide": str(slide_no), "where": where, "fragment": frag})

    for si, slide in enumerate(prs.slides, start=1):
        for sh in _walk_shapes(slide.shapes):
            if getattr(sh, "has_text_frame", False):
                try:
                    check_text("slide", si, sh.text_frame.text)
                except Exception:
                    pass
            if len(hits) >= max_hits:
                return hits

        # добавим layout/master (на случай наследуемого текста)
        try:
            for sh in _walk_shapes(slide.slide_layout.shapes):
                if getattr(sh, "has_text_frame", False):
                    try:
                        check_text("layout", si, sh.text_frame.text)
                    except Exception:
                        pass
        except Exception:
            pass
        try:
            for sh in _walk_shapes(slide.slide_master.shapes):
                if getattr(sh, "has_text_frame", False):
                    try:
                        check_text("master", si, sh.text_frame.text)
                    except Exception:
                        pass
        except Exception:
            pass

        if len(hits) >= max_hits:
            return hits

    return hits


def _fit_policy_from_env():
    """Create TextFitPolicy.

    Text overflow policy is fixed to shrink-font only.
    UI/CLI no longer expose font/overflow controls.
    """
    if TextFitPolicy is None:
        return None
    pol = TextFitPolicy()
    try:
        # Force shrink-only behaviour
        if hasattr(pol, 'overflow_policy'):
            pol.overflow_policy = 'shrink'
    except Exception:
        pass
    return pol

def _set_text_keep_style(shape, title: str, body_lines: List[str], as_bullets: bool) -> None:
    """Записываем текст в existing shape, максимально сохраняя стиль контейнера.

    Критично для кросс-версий PowerPoint:
    - НЕ использовать text_frame.clear() и НЕ делать text_frame.text = ..., т.к. это сбрасывает
      оформление placeholder'ов (цвет/шрифт/тема) и на старых версиях даёт "пропал текст".
    - Пишем через style_preserving_writer (run.text) либо аккуратным фоллбеком.
    """
    # Preferred path
    if write_text_preserve_style is not None and getattr(shape, "has_text_frame", False):
        try:
            pol = _fit_policy_from_env()
            write_text_preserve_style(
                shape,
                lines=body_lines or [""],
                bullets=as_bullets,
                is_title=False,
                policy=pol,
                enable_auto_fit=False,
            )
            return
        except Exception:
            pass

    # Safe fallback: try to reuse existing runs without clearing the frame
    if not getattr(shape, "has_text_frame", False):
        return
    tf = shape.text_frame
    try:
        tf.word_wrap = True
    except Exception:
        pass
    try:
        tf.auto_size = MSO_AUTO_SIZE.NONE
    except Exception:
        pass

    lines = _normalize_body_lines(body_lines or [""])

    paras = list(getattr(tf, "paragraphs", []) or [])
    if not paras:
        try:
            paras = [tf.paragraphs[0]]
        except Exception:
            return

    # Ensure enough paragraphs
    while len(paras) < len(lines):
        try:
            paras.append(tf.add_paragraph())
        except Exception:
            break

    def ensure_run(p):
        try:
            if p.runs:
                return p.runs[0]
        except Exception:
            pass
        try:
            return p.add_run()
        except Exception:
            return None

    for i, line in enumerate(lines):
        if i >= len(paras):
            break
        p = paras[i]
        if as_bullets:
            try:
                p.level = 0
            except Exception:
                pass
        r = ensure_run(p)
        if r is not None:
            try:
                r.text = str(line)
                # clear extra runs
                for rr in p.runs[1:]:
                    rr.text = ""
            except Exception:
                try:
                    p.text = str(line)
                except Exception:
                    pass
        else:
            try:
                p.text = str(line)
            except Exception:
                pass

    # Clear leftovers; if possible, physically remove extra paragraphs to avoid visible blank lines.
    for j in range(len(lines), len(paras)):
        p = paras[j]
        try:
            r = ensure_run(p)
            if r is not None:
                r.text = ""
                for rr in p.runs[1:]:
                    rr.text = ""
            else:
                p.text = ""
        except Exception:
            pass
    _remove_extra_tf_paragraphs(tf, len(lines))


def _fill_slide_python(slide, info: Dict[str, Any], alternation_left: bool) -> None:
    """
    Заполнение слайда:
    - пишем ТОЛЬКО в существующие поля (placeholder/text shapes), сохраняя стиль
    - чистим лишние "примерные" текстбоксы на layout (старый контекст)
    - картинки: placeholder -> replace largest -> add_picture
    """
    title = _normalize_text_block(info.get("title") or "")
    content = _normalize_text_block(info.get("content") or "")
    # v4.2: если заголовок слишком длинный — переносим хвост в body/lead, чтобы не ломать title-slot
    try:
        if split_long_title_to_title_and_lead is not None:
            _pol = _fit_policy_from_env()
            _short_title, _tail = split_long_title_to_title_and_lead(title, policy=_pol)
            if _short_title:
                title = _short_title
            if _tail:
                if content:
                    content = _tail + "\n" + content
                else:
                    content = _tail
    except Exception:
        pass
    bullets = info.get("bullets") if isinstance(info.get("bullets"), list) else []
    bullets = [_normalize_text_block(b) for b in bullets if _normalize_text_block(b)]
    structured = info.get("structured_content") if isinstance(info.get("structured_content"), list) else []
    structured = [str(x).strip() for x in structured if str(x).strip()]
    slide_type = (info.get("slide_type") or "regular").strip()

    image_paths = _unique_existing_image_paths(info)
    img = image_paths[0] if image_paths else str(info.get("image_path") or "").strip()
    have_img = bool(image_paths)
    need_img = bool(image_paths or img)
    desired_img_count = len(image_paths) if image_paths else (1 if need_img else 0)

    # ВАЖНО: хранить id(shape) нельзя (нестабильно при повторном обходе slide.shapes).
    # Храним id XML-элемента shape._element.
    keep_el_ids: set[int] = set()

    # ---- title + body slots (v4.1 template-aware routing)
    mined_slots = []
    title_slot_obj = None
    body_slot_objs = []
    try:
        if mine_text_slots is not None:
            mined_slots = mine_text_slots(slide, include_empty=True)
            title_slot_obj = pick_title_slot(mined_slots) if pick_title_slot is not None else None
            if title_slot_obj is not None and not is_primary_text_container(getattr(title_slot_obj, 'shape', None)):
                title_slot_obj = None
            body_slot_objs = body_slots_sorted(mined_slots, title_slot_obj) if body_slots_sorted is not None else []
            body_slot_objs = [bs for bs in body_slot_objs if is_primary_text_container(getattr(bs, 'shape', None))]
    except Exception:
        mined_slots = []
        title_slot_obj = None
        body_slot_objs = []

    # v4.2: защитимся от ошибочного выбора body-блока как title
    try:
        if title_slot_obj is not None:
            _tt = (title_slot_obj.sample_text or '').strip()
            _chars = len(re.sub(r"\s+", " ", _tt))
            if title_slot_obj.role in ("body", "quote") or title_slot_obj.top > int(slide.part.package.presentation_part.presentation.slide_height * 0.35) or _chars > 170:
                _fallback_t = _title_shape(slide)
                if _fallback_t is not None:
                    t_sh = _fallback_t
                else:
                    t_sh = title_slot_obj.shape
            else:
                t_sh = title_slot_obj.shape
        else:
            t_sh = _title_shape(slide)
    except Exception:
        t_sh = title_slot_obj.shape if title_slot_obj is not None else _title_shape(slide)
    if t_sh and getattr(t_sh, "has_text_frame", False):
        try:
            if write_text_preserve_style is not None:
                pol = _fit_policy_from_env()
                write_text_preserve_style(t_sh, text=title, bullets=False, is_title=True, policy=pol, enable_auto_fit=False)
            else:
                # Safe fallback: do not clear placeholder styling
                tf = t_sh.text_frame
                try:
                    tf.word_wrap = True
                except Exception:
                    pass
                try:
                    tf.auto_size = MSO_AUTO_SIZE.NONE
                except Exception:
                    pass
                try:
                    p0 = tf.paragraphs[0]
                    if getattr(p0, "runs", None) and p0.runs:
                        p0.runs[0].text = title
                        for rr in p0.runs[1:]:
                            rr.text = ""
                    else:
                        # paragraph.text may reset runs, but better than losing text
                        p0.text = title
                except Exception:
                    pass
        except Exception:
            try:
                # avoid text_frame.text assignment (resets style)
                pass
            except Exception:
                pass
        try:
            keep_el_ids.add(id(t_sh._element))
        except Exception:
            pass
    elif title:
        # Безопасный fallback: если в шаблоне нет title placeholder/TEXT_BOX,
        # создаём отдельный textbox, но НЕ пишем в FREEFORM/AUTO_SHAPE.
        try:
            prs0 = slide.part.package.presentation_part.presentation
            sw0, sh0 = int(prs0.slide_width), int(prs0.slide_height)
            left = int(sw0 * 0.07)
            top = int(sh0 * 0.07)
            width = int(sw0 * 0.86)
            height = int(sh0 * 0.14)
            t_sh = slide.shapes.add_textbox(left, top, width, height)
            tf = t_sh.text_frame
            tf.word_wrap = True
            p0 = tf.paragraphs[0]
            r0 = p0.add_run()
            r0.text = title
            try:
                r0.font.size = Pt(24)
                r0.font.bold = True
            except Exception:
                pass
            _force_shape_text_rgb(t_sh, (0, 0, 0))
            keep_el_ids.add(id(t_sh._element))
        except Exception:
            t_sh = None

    body_shapes = [s.shape for s in body_slot_objs] if body_slot_objs else _body_shapes(slide)
    if t_sh is not None:
        try:
            _tid = id(t_sh._element)
            body_shapes = [bs for bs in body_shapes if id(getattr(bs, '_element', bs)) != _tid]
        except Exception:
            body_shapes = [bs for bs in body_shapes if bs is not t_sh]

    # v4.2: если body не найден — попробуем взять subtitle/quote-контейнеры из майнера
    if not body_shapes and mined_slots:
        try:
            _alts = []
            for _sl in mined_slots:
                if _sl.role not in {'subtitle','quote','body'}:
                    continue
                _sh = _sl.shape
                if _sh is t_sh:
                    continue
                if not getattr(_sh, 'has_text_frame', False):
                    continue
                _alts.append(_sh)
            # уникализация
            _uniq=[]; _seen=set()
            for _x in _alts:
                _k=id(getattr(_x,'_element',_x))
                if _k in _seen: continue
                _seen.add(_k); _uniq.append(_x)
            body_shapes = _uniq
        except Exception:
            pass

    # Если на слайде нет picture-placeholder и нет примерной большой картинки,
    # а body-контейнеров >=2 — один контейнер можно использовать под картинку.
    pic_ph = _picture_placeholders(slide)
    existing_pics = _picture_shapes(slide)
    image_label_shapes = _image_label_shapes(slide) if have_img else []
    simple_img_boxes = _simple_image_placeholder_shapes(slide) if have_img else []
    img_box_shapes: List[Any] = []
    if have_img and simple_img_boxes:
        try:
            img_box_shapes.extend(simple_img_boxes[:max(1, desired_img_count)])
        except Exception:
            pass
    if have_img and (not pic_ph) and (not existing_pics) and len(body_shapes) >= 2 and not img_box_shapes:
        try:
            by_left = sorted(body_shapes, key=lambda s: (int(getattr(s, 'left', 0)), int(getattr(s, 'top', 0))))
            desired_text_blocks = max(1, _desired_text_block_count(info))
            spare_slots = max(0, len(by_left) - desired_text_blocks)
            take = min(max(1, desired_img_count), spare_slots)
            if take > 0:
                img_box_shapes = by_left[:take] if alternation_left else by_left[-take:]
        except Exception:
            img_box_shapes = []

    img_box_shape = img_box_shapes[0] if img_box_shapes else None
    text_shapes = [s for s in body_shapes if s not in img_box_shapes]
    if image_label_shapes:
        text_shapes = [s for s in text_shapes if s not in image_label_shapes]

    # Жёстче отсекаем декоративные фигуры / freeform / маркеры, чтобы не писать текст в звёздочки и бейджи.
    try:
        safe_shapes = [ts for ts in text_shapes if not _shape_is_decorative_text_target(ts, slide)]
        if safe_shapes:
            text_shapes = safe_shapes
    except Exception:
        pass

    # v4.1: фильтруем слишком маленькие декоративные/подписные текстбоксы
    try:
        if text_shapes:
            max_area_local = max(_shape_area(ts) for ts in text_shapes)
            max_h_local = max(int(getattr(ts, 'height', 0) or 0) for ts in text_shapes)
            filtered_ts = []
            for ts in text_shapes:
                a = _shape_area(ts)
                h = int(getattr(ts, 'height', 0) or 0)
                if _shape_is_decorative_text_target(ts, slide):
                    continue
                if a < int(max_area_local * 0.06) and h < int(max_h_local * 0.55):
                    continue
                filtered_ts.append(ts)
            if filtered_ts:
                text_shapes = filtered_ts
    except Exception:
        pass

    try:
        text_shapes = _prioritize_empty_body_shapes(text_shapes)
    except Exception:
        pass

    # Для многоколонок важно заполнять слева-направо
    if len(text_shapes) > 1:
        try:
            text_shapes.sort(key=lambda s: (int(getattr(s, 'top', 0)) // max(1, int(slide.part.package.presentation_part.presentation.slide_height*0.12)), int(getattr(s, 'left', 0)), int(getattr(s, 'top', 0))))
        except Exception:
            pass

    # v4.2: крайний fallback — создаём body textbox в нижней части, но только если реально есть контент
    if (not text_shapes) and (content or bullets or structured):
        try:
            prs0 = slide.part.package.presentation_part.presentation
            sw0, sh0 = int(prs0.slide_width), int(prs0.slide_height)
            left = int(sw0 * 0.08)
            top = int(sh0 * 0.30)
            width = int(sw0 * 0.84)
            height = int(sh0 * 0.58)
            if t_sh is not None:
                try:
                    _t_bottom = int(getattr(t_sh,'top',0)) + int(getattr(t_sh,'height',0))
                    top = max(top, _t_bottom + int(sh0 * 0.03))
                    height = max(int(sh0 * 0.20), int(sh0 * 0.92) - top)
                except Exception:
                    pass
            _tb = slide.shapes.add_textbox(left, top, width, height)
            try:
                _force_shape_text_rgb(_tb, (0, 0, 0))
            except Exception:
                pass
            text_shapes = [_tb]
        except Exception:
            pass

    def fill_block(shape, text_or_lines):
        # text_or_lines: str or list[str]
        if isinstance(text_or_lines, str):
            block = _normalize_text_block(text_or_lines)
            # если буллеты в тексте
            if re.search(r"(?m)^\s*[•\-*]\s+", block):
                lines = [re.sub(r"^\s*[•\-*]\s+", "", l).strip() for l in block.splitlines() if l.strip()]
                _set_text_keep_style(shape, title, lines, as_bullets=True)
            else:
                lines = [l.strip() for l in block.splitlines() if l.strip()]
                _set_text_keep_style(shape, title, lines, as_bullets=False)
        else:
            lines = _normalize_body_lines(text_or_lines)
            _set_text_keep_style(shape, title, lines, as_bullets=True)

    # ---- content by type
    used_bodies: List[Any] = []

    # --- v4.4.x: fill ALL safe body boxes before any truncation.
    cap = 0
    try:
        if profile_existing_slide is not None:
            prof0 = profile_existing_slide(slide)
            cap = int(getattr(prof0, "multi_text_capacity", 0) or 0)
    except Exception:
        cap = 0
    if _slide_has_contract_markers(slide) and len(text_shapes) >= 2:
        cap = max(cap, min(6, len(text_shapes)))

    if cap >= 2 and len(text_shapes) >= 2 and slide_type not in ("title", "quote", "thanks"):
        try:
            prs0 = slide.part.package.presentation_part.presentation
            sw0, sh0 = int(prs0.slide_width), int(prs0.slide_height)
        except Exception:
            sw0, sh0 = 13_333_333, 7_500_000

        card_groups = []
        if group_text_shapes_into_cards is not None:
            try:
                card_groups = group_text_shapes_into_cards(text_shapes, sw0, sh0, max_cards=min(6, max(cap, len(text_shapes))))
            except Exception:
                card_groups = []

        fill_targets = _ordered_fill_targets_for_slide(slide, text_shapes, card_groups)
        target_count = min(max(2, cap), len(fill_targets), 6) if fill_targets else 0

        # ВАЖНО: не дробим обычный текст по всем попавшимся коробкам.
        # Авто-разкладка по нескольким контейнерам разрешена только для явно структурированных слайдов.
        allow_multiblock = bool(structured) or slide_type in ("two_texts", "three_texts", "four_texts")
        if allow_multiblock and target_count >= 2:
            chunks = _build_full_text_chunks(content, bullets, structured, target_count)
            if len(chunks) >= 2:
                usable = min(len(fill_targets), len(chunks))
                for i in range(usable):
                    sh = fill_targets[i]
                    block = chunks[i]
                    if bullets and "\n" in block and all(len(x.strip()) < 220 for x in block.splitlines() if x.strip()):
                        _set_text_keep_style(sh, title, [x.strip() for x in block.splitlines() if x.strip()], as_bullets=True)
                    else:
                        fill_block(sh, block)
                    used_bodies.append(sh)
                structured = chunks
                slide_type = {2: "two_texts", 3: "three_texts", 4: "four_texts"}.get(min(4, len(chunks)), slide_type)
                _debug_log(f"fill-all-boxes: targets={usable} structured={int(bool(structured))} card_groups={len(card_groups)}")

    if used_bodies:
        pass
    elif slide_type in ("two_texts", "three_texts", "four_texts") and structured:
        need_blocks = {"two_texts": 2, "three_texts": 3, "four_texts": 4}.get(slide_type, 2)
        blocks = structured[:need_blocks]
        if not text_shapes:
            pass
        else:
            # если блоков больше, чем полей — объединяем хвост в последний
            if len(text_shapes) < len(blocks):
                merged = blocks[:len(text_shapes)-1]
                tail = "\n\n".join(blocks[len(text_shapes)-1:])
                merged.append(tail)
                blocks = merged

            for i, block in enumerate(blocks):
                if i >= len(text_shapes):
                    break
                sh = text_shapes[i]
                fill_block(sh, block)
                used_bodies.append(sh)

    else:
        # bullets имеют приоритет
        if bullets:
            if text_shapes:
                # autospлит буллетов, если перегруз и есть колонки
                joined = "\n".join(bullets)
                try:
                    density = len(joined) / max(_shape_area_in2(text_shapes[0]), 0.01)
                except Exception:
                    density = 0.0
                # Списки не режем по колонкам автоматически: сначала shrink-font, потом локальное сжатие.
                do_split = False
                if do_split:
                    chunks = _split_list_contiguous(bullets, min(len(text_shapes), 4))
                    for i, chunk in enumerate(chunks):
                        if i >= len(text_shapes):
                            break
                        fill_block(text_shapes[i], chunk)
                        used_bodies.append(text_shapes[i])
                else:
                    fill_block(text_shapes[0], bullets)
                    used_bodies.append(text_shapes[0])
        else:
            if text_shapes:
                # если в content уже есть буллеты — уважаем
                if re.search(r"(?m)^\s*[•\-*]\s+", content) or (slide_type == "bullet_list" and "\n" in content):
                    lines = [re.sub(r"^\s*[•\-*]\s+", "", l).strip() for l in content.splitlines() if l.strip()]
                    # если bullet_list, но пришёл один длинный абзац — режем на предложения
                    if slide_type == "bullet_list" and len(lines) <= 1 and content.strip():
                        lines = [x.strip() for x in re.split(r"(?<=[\.!\?])\s+", re.sub(r"\s+", " ", content.strip())) if x.strip()][:7]
                    joined = "\n".join(lines)
                    try:
                        density = len(joined) / max(_shape_area_in2(text_shapes[0]), 0.01)
                    except Exception:
                        density = 0.0
                    # Не разбрасываем одну мысль по нескольким контейнерам автоматически.
                    do_split = False
                    if do_split:
                        targets = _ordered_fill_targets_for_slide(slide, text_shapes, None)
                        chunk_groups = _chunk(lines, min(len(targets), len(lines), 6))
                        for i, chunk in enumerate(chunk_groups):
                            if i >= len(targets):
                                break
                            _set_text_keep_style(targets[i], title, chunk, as_bullets=True)
                            used_bodies.append(targets[i])
                    else:
                        _set_text_keep_style(text_shapes[0], title, lines, as_bullets=True)
                        used_bodies.append(text_shapes[0])
                else:
                    # обычный текст: autospлит по колонкам при перегрузе
                    plain = re.sub(r"\s+", " ", content).strip()
                    try:
                        density = len(plain) / max(_shape_area_in2(text_shapes[0]), 0.01)
                    except Exception:
                        density = 0.0
                    # Для regular-слайда с 2 контейнерами можно мягко разделить текст по предложениям.
                    do_split = bool(len(text_shapes) >= 2 and not structured and slide_type == "regular")
                    if do_split:
                        targets = _ordered_fill_targets_for_slide(slide, text_shapes, None)
                        parts = _split_text_to_n_parts(content, 2)[:2]
                        parts = [p for p in parts if str(p).strip()]
                        if len(parts) >= 2:
                            for i, part in enumerate(parts):
                                if i >= len(targets):
                                    break
                                fill_block(targets[i], part)
                                used_bodies.append(targets[i])
                        else:
                            do_split = False
                    if not do_split:
                        lines = [l.strip() for l in content.splitlines() if l.strip()]
                        _set_text_keep_style(text_shapes[0], title, lines, as_bullets=False)
                        used_bodies.append(text_shapes[0])

    for sh in used_bodies:
        try:
            keep_el_ids.add(id(sh._element))
        except Exception:
            pass

    # ---- cleanup other text boxes (старый контекст)
    for sh in img_box_shapes:
        try:
            keep_el_ids.add(id(sh._element))
        except Exception:
            pass
    _cleanup_unused_text(slide, keep_el_ids)

    # ---- images
    # Важно: в прототипах/лейаутах могут оставаться «примерные» картинки.
    # Когда нам нужна 1 картинка — мы ставим свою и удаляем остальные крупные.
    keep_pics: List[Any] = []

    if have_img:
        inserted = False

        if desired_img_count >= 2:
            try:
                new_pics = _place_images_on_slide(
                    slide,
                    image_paths,
                    body_shapes=body_shapes,
                    text_shapes=text_shapes,
                    pic_ph=pic_ph,
                    existing_pics=existing_pics,
                    img_box_shapes=img_box_shapes,
                    alternation_left=alternation_left,
                )
                if new_pics:
                    keep_pics.extend(new_pics)
                    inserted = True
            except Exception:
                inserted = False
            _remove_large_pictures_except(slide, keep_pics, min_frac=0.12)

        # 1) если заранее выбрали body-блок под картинку — используем его bbox
        if (not inserted) and img_box_shape is not None:
            try:
                pic = _add_picture_contained(slide, img, img_box_shape.left, img_box_shape.top, img_box_shape.width, img_box_shape.height)
                if pic is not None:
                    keep_pics.append(pic)
                _remove_shape(img_box_shape)
                inserted = pic is not None
            except Exception:
                inserted = False

        # 2) приоритет: picture-placeholder
        if (not inserted) and pic_ph:
            try:
                _ph = pic_ph[0]
                pic = _add_picture_contained(slide, img, _ph.left, _ph.top, _ph.width, _ph.height)
                if pic is not None:
                    keep_pics.append(pic)
                    inserted = True
                    _remove_shape(_ph)
            except Exception:
                inserted = False
            _remove_large_pictures_except(slide, keep_pics, min_frac=0.12)

        # 3) иначе заменим самую крупную картинку-пример (PICTURE)
        if not inserted:
            _new_pic = _replace_largest_picture(slide, img)
            if _new_pic is not None:
                try:
                    keep_pics.append(_new_pic)
                except Exception:
                    pass
                _remove_large_pictures_except(slide, keep_pics, min_frac=0.12)
                inserted = True

        # 4) fallback: add_picture в угол
        if not inserted:
            prs = slide.part.package.presentation_part.presentation
            sw = prs.slide_width
            sh = prs.slide_height
            pad = int(sw * 0.05)
            w = int(sw * 0.32)
            h = int(sh * 0.45)
            left = pad if alternation_left else int(sw - pad - w)
            top = int(sh * 0.28)
            try:
                pic = _add_picture_contained(slide, img, left, top, w, h)
                if pic is not None:
                    keep_pics.append(pic)
            except Exception:
                pass
            _remove_large_pictures_except(slide, keep_pics, min_frac=0.12)

    else:
        # если картинка не нужна — убираем крупные "примерные" картинки с слайда
        # (если картинка нужна, но файла нет — лучше оставить прототипные изображения)
        if not need_img and os.getenv("PREZAI_KEEP_ART", "0").strip().lower() not in ("1", "true", "yes"):
            _remove_large_pictures_if_not_needed(slide, min_frac=0.12)


# -----------------------------
# v4.2 Template fill mode helpers
# -----------------------------

_TEMPLATE_FILLER_RE = re.compile(r"(lorem|ipsum|вставьте|введите|slide title|name of presentation|click to add|your title|your text|subtitle|text_\d+|column_\d+|block_?\d+|блок\s*\d+)", re.I)
_TEMPLATE_AD_RE = re.compile(r"(free\s+powerpoint|templates?\s+present|slidesgo|slidesmania|powered by|www\.|http[s]?://)", re.I)

def _is_contract_marker_text(txt: str) -> bool:
    t = (txt or '').strip()
    if not t:
        return False
    if re.fullmatch(r"0?([1-9]|1\d|2\d)", t):
        return True
    if re.fullmatch(r"(?i)(phase|этап)\s*0?[1-9]\d*", t):
        return True
    return False

def _is_image_slot_label_text(txt: str) -> bool:
    norm = re.sub(r"\s+", " ", str(txt or "").strip().lower())
    return bool(re.fullmatch(r"(?:img|image|photo|illustration|picture)(?:        \s*[\-_]?\s*\d+)?", norm, re.I | re.X))


def _shape_contains_rect(candidate: Any, rect: Tuple[int, int, int, int], pad: int = 0) -> bool:
    try:
        c_left, c_top, c_w, c_h = _shape_rect(candidate)
    except Exception:
        return False
    left, top, width, height = rect
    return (c_left - pad) <= left and (c_top - pad) <= top and (c_left + c_w + pad) >= (left + width) and (c_top + c_h + pad) >= (top + height)


def _resolve_image_slot_target(slide: Any, label_shape: Any) -> Any:
    try:
        label_rect = _shape_rect(label_shape)
        label_area = max(1, label_rect[2] * label_rect[3])
    except Exception:
        return label_shape
    best = label_shape
    best_area = 10 ** 18
    for cand in list(getattr(slide, 'shapes', []) or []):
        try:
            if cand is label_shape:
                continue
            area = _shape_area(cand)
            if area <= label_area * 2:
                continue
            if area >= best_area:
                continue
            if not _shape_contains_rect(cand, label_rect, pad=max(4_000, int(min(label_rect[2], label_rect[3]) * 0.35))):
                continue
            # не хватаем весь слайд целиком и не трогаем title-полосы
            try:
                prs = slide.part.package.presentation_part.presentation
                slide_area = int(prs.slide_width) * int(prs.slide_height)
            except Exception:
                slide_area = 13_333_333 * 7_500_000
            if area >= int(slide_area * 0.72):
                continue
            best = cand
            best_area = area
        except Exception:
            continue
    return best


def _image_label_shapes(slide) -> List[Any]:
    """Возвращает только сами text-label вида img/image/photo.

    Важно: больше НЕ пытаемся автоматически резолвить сложные композиции
    "большая фигура + маленькая подпись" в единый контейнер. Такой режим
    оказался хрупким в Virtuoso. Метки используются только для очистки и
    исключения из текстовых целей.
    """
    labels = []
    for sh in _walk_shapes(slide.shapes):
        if not getattr(sh, "has_text_frame", False):
            continue
        try:
            txt = (sh.text_frame.text or "").strip()
        except Exception:
            txt = ""
        if _is_image_slot_label_text(txt):
            labels.append(sh)
    labels.sort(key=lambda s: (int(getattr(s, "top", 0) or 0), int(getattr(s, "left", 0) or 0), -_shape_area(s)))
    out = []
    seen = set()
    for sh in labels:
        try:
            key = id(getattr(sh, '_element', sh))
        except Exception:
            key = id(sh)
        if key in seen:
            continue
        seen.add(key)
        out.append(sh)
    return out


def _simple_image_placeholder_shapes(slide) -> List[Any]:
    """Простые кандидаты под фото: одиночные крупные пустые фигуры.

    Используем только явные и простые контейнеры: без вложенной текстовой
    логики, без составных наборов. Это безопаснее для Virtuoso.
    """
    try:
        prs = slide.part.package.presentation_part.presentation
        sw = int(prs.slide_width)
        sh = int(prs.slide_height)
        slide_area = max(1, sw * sh)
    except Exception:
        sw, sh = 13_333_333, 7_500_000
        slide_area = sw * sh

    out = []
    seen = set()
    for shp in list(getattr(slide, 'shapes', []) or []):
        try:
            if getattr(shp, 'is_placeholder', False):
                continue
            if getattr(shp, 'shape_type', None) == MSO_SHAPE_TYPE.PICTURE:
                continue
            if getattr(shp, 'shape_type', None) != MSO_SHAPE_TYPE.AUTO_SHAPE:
                continue
            txt = ''
            if getattr(shp, 'has_text_frame', False):
                try:
                    txt = (shp.text_frame.text or '').strip()
                except Exception:
                    txt = ''
            if txt:
                continue
            left, top, width, height = _shape_rect(shp)
            area = max(1, width * height)
            if area < int(slide_area * 0.035):
                continue
            if area >= int(slide_area * 0.72):
                continue
            if width < int(sw * 0.14) or height < int(sh * 0.16):
                continue
            # не берём длинные полоски/подложки
            if height < int(sh * 0.10) or width / max(1.0, float(height)) > 3.8:
                continue
            key = id(getattr(shp, '_element', shp))
            if key in seen:
                continue
            seen.add(key)
            out.append(shp)
        except Exception:
            continue
    out.sort(key=lambda s: (_shape_area(s) * -1, int(getattr(s, 'top', 0) or 0), int(getattr(s, 'left', 0) or 0)))
    return out


def _slide_has_contract_markers(slide) -> bool:
    for sh in _walk_shapes(slide.shapes):
        if not getattr(sh, 'has_text_frame', False):
            continue
        try:
            txt = (sh.text_frame.text or '').strip()
        except Exception:
            txt = ''
        if _is_contract_marker_text(txt):
            return True
    return False

def _workflow_mode() -> str:
    raw = (os.getenv('PREZAI_WORKFLOW_MODE', '') or '').strip().lower()
    if raw in {'virtuoso', 'fill_existing'}:
        return 'virtuoso'
    if raw in {'basic_minimum', 'replace_template', 'append'}:
        return 'basic_minimum'
    return 'virtuoso'

def _template_fill_mode() -> str:
    m = (os.getenv('PREZAI_TEMPLATE_FILL_MODE', 'virtuoso') or 'virtuoso').strip().lower()
    if m in {'virtuoso', 'fill_existing'}:
        return 'fill_existing'
    if m in {'basic_minimum', 'replace_template', 'append'}:
        return 'replace_template'
    return 'fill_existing'

def _layout_strategy_mode() -> str:
    m = (os.getenv('PREZAI_LAYOUT_STRATEGY', 'balanced') or 'balanced').strip().lower()
    return m if m in {'balanced', 'coverage'} else 'balanced'


def _thanks_dedupe_policy() -> str:
    # Policy is fixed: keep the first thank-you slide (if duplicates exist).
    return 'first'


def _layout_is_probably_toc(sig: LayoutSig) -> bool:
    text_blocks = int(sig.body_count) + int(sig.subtitle_count)
    if text_blocks < 3:
        return False
    if not sig.has_title:
        return False
    if sig.body_area_ratio <= 0.38:
        return True
    if sig.total_placeholders >= 6 and sig.picture_count == 0:
        return True
    return False

def _slide_text_blocks(slide) -> List[str]:
    vals=[]
    for sh in _walk_shapes(slide.shapes):
        if not getattr(sh,'has_text_frame',False):
            continue
        try: t=(sh.text_frame.text or '').strip()
        except Exception: t=''
        if t: vals.append(t)
    return vals

def _cleanup_obvious_filler_texts_on_slide(slide) -> None:
    for sh in _walk_shapes(slide.shapes):
        if not getattr(sh,'has_text_frame',False):
            continue
        try:
            txt = (sh.text_frame.text or '').strip()
        except Exception:
            txt = ''
        if not txt:
            continue
        # сервисные placeholders не трогаем
        if getattr(sh, 'is_placeholder', False):
            try:
                if int(sh.placeholder_format.type) in (12,13,14,15,16):
                    continue
            except Exception:
                pass
        if _TEMPLATE_FILLER_RE.search(txt) or (_is_contract_marker_text(txt) and not is_primary_text_container(sh)):
            try:
                sh.text_frame.clear(); sh.text_frame.text = ''
            except Exception:
                try: sh.text = ''
                except Exception: pass

def _score_template_slide_for_info(slide, info: Dict[str, Any]) -> float:
    if bool(info.get('gbs_table_required')) or _normalize_table_rows(info.get('table_data')):
        return -1e6
    want_img = _desired_image_count(info) > 0
    desired_blocks = _desired_text_block_count(info)
    title = (info.get('title') or '').strip()
    content = (info.get('content') or '').strip()
    bullets = info.get('bullets') if isinstance(info.get('bullets'), list) else []
    structured = info.get('structured_content') if isinstance(info.get('structured_content'), list) else []
    text_mix = ' '.join([title, content] + [str(x) for x in (structured or bullets)])
    low_mix = text_mix.lower()
    is_reference = any(k in low_mix for k in ('источ', 'литератур', 'reference', 'bibliography', 'doi', 'url'))
    is_comparison = any(k in low_mix for k in ('vs', 'против', 'до', 'после', 'сравн', 'плюсы', 'минусы'))
    is_process = any(k in low_mix for k in ('этап', 'шаг', 'phase', 'step', 'process'))
    is_narrative = (not bullets) and len(content) >= 220 and desired_blocks <= 2

    _eff_slide_type = str(info.get('slide_type') or 'regular')
    try:
        _ttl = str(info.get('title') or '').lower()
        if ('спасибо за внимание' in _ttl) or ('thank you' in _ttl):
            _eff_slide_type = 'thanks'
    except Exception:
        pass
    try:
        if profile_existing_slide is not None:
            prof = profile_existing_slide(slide)
            if should_skip_template_slide_for_content is not None and should_skip_template_slide_for_content(prof, _eff_slide_type):
                return -1e6
    except Exception:
        prof = None

    texts = _slide_text_blocks(slide)
    filler_hits = sum(1 for t in texts if _TEMPLATE_FILLER_RE.search(t))
    ad_hits = sum(1 for t in texts if _TEMPLATE_AD_RE.search(t))

    slots = []
    tslot = None
    bslots = []
    if mine_text_slots is not None:
        try:
            slots = mine_text_slots(slide, include_empty=True)
            if pick_title_slot is not None:
                tslot = pick_title_slot(slots)
            if body_slots_sorted is not None:
                bslots = body_slots_sorted(slots, tslot)
        except Exception:
            slots = []; tslot = None; bslots = []

    body_count = len(bslots) if bslots else len(_body_shapes(slide))
    pic_count = len(_picture_placeholders(slide)) + len(_picture_shapes(slide)) + len(_simple_image_placeholder_shapes(slide))

    if want_img and pic_count <= 0 and body_count < 2:
        return -1e6
    if _eff_slide_type not in {'title', 'thanks'} and body_count <= 0:
        return -1e6

    score = 0.0
    if _eff_slide_type in {'title', 'thanks'}:
        score += 7.5 if (tslot is not None or _title_shape(slide) is not None) else -4.0
        score += 1.2 if body_count in (0, 1) else -0.8 * max(0, body_count - 1)
    else:
        diff = abs(body_count - desired_blocks)
        if desired_blocks > 0 and body_count == desired_blocks:
            score += 7.0
        elif desired_blocks > 0 and diff == 1:
            score += 2.5
        else:
            score -= diff * 2.6
        if body_count < desired_blocks:
            score -= (desired_blocks - body_count) * 1.4
        if desired_blocks == 1 and body_count >= 4:
            score -= 1.5
        if desired_blocks >= 3 and body_count >= desired_blocks:
            score += 1.6

    if want_img:
        soft_img_capacity = int(pic_count) + max(0, int(body_count) - max(1, desired_blocks))
        if pic_count >= desired_img_count:
            score += 3.4
        elif soft_img_capacity >= desired_img_count:
            score += 2.6
        elif soft_img_capacity > 0:
            score += 0.8 - 1.2 * max(0, desired_img_count - soft_img_capacity)
        else:
            score -= 3.5
    else:
        if pic_count > 0 and desired_blocks <= 1:
            score -= 0.6

    score += 1.2 if (tslot is not None or _title_shape(slide) is not None) else -0.8
    score -= filler_hits * 1.25
    score -= ad_hits * 1.15

    layout_name = _slide_layout_name(slide).lower()
    if is_reference and any(k in layout_name for k in ('agenda', 'contents', 'index')):
        score -= 1.4
    if is_process and body_count >= 3:
        score += 0.7
    if is_comparison and body_count >= 2:
        score += 0.7
    if is_narrative and body_count == 1:
        score += 0.7

    return score


def _select_template_target_entries(prs: Presentation, plan_slides: List[Dict[str, Any]]) -> List[Optional[Dict[str, Any]]]:
    available = list(range(len(prs.slides)))
    selected: List[Optional[Dict[str, Any]]] = []
    last_idx = -1
    recent_layouts: List[str] = []
    total = len(plan_slides)

    for pos, info in enumerate(plan_slides):
        if _is_title_info(info, position=pos, total=total) or _is_thanks_info(info, position=pos, total=total):
            if len(prs.slides) > 0:
                selected.append({'idx': 0, 'score': 999.0})
            else:
                selected.append(None)
            continue

        candidates: List[Tuple[int, float, str]] = []
        search_pool = [idx for idx in available if idx != 0 and idx > last_idx]
        # Если шаблон закончился раньше плана, разрешаем повторное использование,
        # но с жёстким штрафом за недавние layout'ы. Так шаблон не превращается
        # в один и тот же слайд, но и не падает в ГБС без причины.
        reuse_mode = False
        if not search_pool:
            search_pool = [idx for idx in range(len(prs.slides)) if idx != 0]
            reuse_mode = True
        for idx in search_pool:
            try:
                sc = _score_template_slide_for_info(prs.slides[idx], info)
            except Exception:
                sc = -9999.0
            lname = _slide_layout_name(prs.slides[idx])
            if lname and lname in recent_layouts[-2:]:
                sc -= 3.0
            elif lname and lname in recent_layouts[-5:]:
                sc -= 1.2
            if reuse_mode:
                sc -= 0.65
            candidates.append((idx, sc, lname))

        if not candidates:
            selected.append(None)
            continue

        non_recent = [x for x in candidates if x[2] not in recent_layouts[-2:]]
        pool = non_recent if non_recent else candidates
        pool.sort(key=lambda x: x[1], reverse=True)
        best_idx, best_score, best_name = pool[0]
        selected.append({'idx': best_idx, 'score': best_score})
        if not reuse_mode:
            available = [i for i in available if i > best_idx]
            last_idx = best_idx
        if best_name:
            recent_layouts.append(best_name)
            recent_layouts = recent_layouts[-8:]

    return selected


def _select_template_target_indices(prs: Presentation, plan_slides: List[Dict[str, Any]]) -> List[int]:
    """Возвращает только индексы template-слайдов, выбранных под план.

    Нужен для режима fill_existing: сначала подбираем подходящие template slides,
    затем удаляем все остальные.
    """
    entries = _select_template_target_entries(prs, plan_slides)
    out: List[int] = []
    seen = set()
    for entry in entries:
        if not isinstance(entry, dict):
            continue
        try:
            idx = int(entry.get('idx'))
        except Exception:
            continue
        if idx < 0 or idx >= len(prs.slides):
            continue
        if idx in seen:
            continue
        seen.add(idx)
        out.append(idx)
    return out


def _delete_all_slides_except(prs: Presentation, keep_indices: List[int]) -> None:
    keep = {int(x) for x in (keep_indices or []) if isinstance(x, int) or str(x).lstrip('-').isdigit()}
    for idx in range(len(prs.slides) - 1, -1, -1):
        if idx not in keep:
            try:
                _delete_slide(prs, idx)
            except Exception:
                pass


def _filled_slide_quality_details(slide, info: Dict[str, Any]) -> Dict[str, Any]:
    desired_blocks = _desired_text_block_count(info)
    desired_images = _desired_image_count(info)
    desired_markers = _marker_nums_from_slide_payload(info)
    title_txt = ''
    try:
        tsh = _title_shape(slide)
        if tsh is not None and getattr(tsh, 'has_text_frame', False):
            title_txt = (tsh.text_frame.text or '').strip()
    except Exception:
        title_txt = ''

    body_shapes = _body_shapes(slide)
    filled_body = 0
    nonempty_body_texts: List[str] = []
    for sh in body_shapes:
        try:
            txt = (sh.text_frame.text or '').strip()
        except Exception:
            txt = ''
        if txt:
            filled_body += 1
            nonempty_body_texts.append(txt)

    pic_count = len(_picture_placeholders(slide)) + len(_picture_shapes(slide))
    all_texts = _slide_text_blocks(slide)
    filler_hits = sum(1 for t in all_texts if _TEMPLATE_FILLER_RE.search(t))
    marker_hits = sum(1 for t in all_texts if _IMG_MARKER_RE.search(t))
    table_expected = bool(info.get('gbs_table_required')) or bool(_normalize_table_rows(info.get('table_data')))

    return {
        'title_present': bool(title_txt),
        'title_len': len(title_txt),
        'desired_blocks': int(desired_blocks),
        'filled_body_blocks': int(filled_body),
        'desired_images': int(desired_images),
        'actual_images': int(pic_count),
        'desired_marker_count': len(desired_markers),
        'leftover_marker_hits': int(marker_hits),
        'filler_hits': int(filler_hits),
        'table_expected': bool(table_expected),
        'body_preview': nonempty_body_texts[:4],
    }


def _filled_slide_quality_score(slide, info: Dict[str, Any]) -> float:
    """Оценивает, насколько удачно конкретный макет/слайд заполнился.

    Используется как post-check после _fill_slide_python():
    - проверяет, что заголовок реально встал;
    - сверяет количество заполненных text-blocks с ожидаемым;
    - учитывает наличие картинок;
    - штрафует остаточные filler/IMG-маркеры.
    """
    details = _filled_slide_quality_details(slide, info)
    st = str(info.get('slide_type') or '').strip().lower()
    score = 0.0

    if details['title_present']:
        score += 2.0
    else:
        score -= 2.2

    desired_blocks = int(details['desired_blocks'])
    actual_blocks = int(details['filled_body_blocks'])

    if st in {'title', 'cover', 'thanks', 'thankyou', 'thank_you'} or _is_title_info(info) or _is_thanks_info(info):
        if actual_blocks <= 1:
            score += 1.3
        else:
            score -= 0.45 * max(0, actual_blocks - 1)
    else:
        if desired_blocks <= 0:
            score += 0.4
        else:
            diff = abs(actual_blocks - desired_blocks)
            if actual_blocks == desired_blocks:
                score += 3.0
            elif diff == 1:
                score += 1.15
            else:
                score -= diff * 1.35
            if actual_blocks < desired_blocks:
                score -= (desired_blocks - actual_blocks) * 0.9

    desired_images = int(details['desired_images'])
    actual_images = int(details['actual_images'])
    if desired_images > 0:
        if actual_images >= desired_images:
            score += 2.3
        elif actual_images > 0:
            score += 0.7
        else:
            score -= 2.6
    else:
        if actual_images > 0 and desired_blocks <= 1:
            score -= 0.25

    if details['table_expected']:
        # Для таблиц template/layout post-check не должен агрессивно валить слайд,
        # но и не должен считать его отличным без реальной таблицы.
        score += 0.5

    score -= 1.2 * int(details['filler_hits'])
    score -= 1.0 * int(details['leftover_marker_hits'])

    # Небольшой бонус за фактическое наличие какого-то контента.
    if details['title_present'] or actual_blocks > 0 or actual_images > 0:
        score += 0.35

    return float(score)


def _template_postcheck_threshold(info: Dict[str, Any], workflow: str = 'virtuoso') -> float:
    """Минимальный post-check score после заполнения слайда."""
    st = str(info.get('slide_type') or '').strip().lower()
    desired_blocks = _desired_text_block_count(info)
    desired_images = _desired_image_count(info)

    if st in {'title', 'cover', 'thanks', 'thankyou', 'thank_you'} or _is_title_info(info) or _is_thanks_info(info):
        return 0.4
    if bool(info.get('gbs_table_required')) or _normalize_table_rows(info.get('table_data')):
        return 1.2

    thr = 2.15
    if desired_blocks >= 3:
        thr += 0.45
    elif desired_blocks == 1:
        thr -= 0.1
    if desired_images > 0:
        thr += 0.35
    if str(workflow).strip().lower() == 'basic_minimum':
        thr -= 0.15
    return float(thr)


def _virtuoso_min_score(info: Dict[str, Any]) -> float:
    """Минимальная «сырая» оценка template-слайда до заполнения."""
    st = str(info.get('slide_type') or '').strip().lower()
    desired_blocks = _desired_text_block_count(info)
    desired_images = _desired_image_count(info)
    if st in {'title', 'cover', 'thanks', 'thankyou', 'thank_you'} or _is_title_info(info) or _is_thanks_info(info):
        return 2.0
    base = 3.2
    if desired_blocks >= 3:
        base += 0.8
    elif desired_blocks == 1:
        base -= 0.15
    if desired_images > 0:
        base += 0.4
    return float(base)

def _rank_layout_candidates_for_info(prs: Presentation, info: Dict[str, Any], used_recent: Optional[List[int]] = None, limit: int = 4) -> List[Tuple[int, float]]:
    used_recent = list(used_recent or [])
    if bool(info.get('gbs_table_required')) or _normalize_table_rows(info.get('table_data')):
        return []
    catalog = _build_layout_catalog(prs)
    desired_img_count = _desired_image_count(info)
    st = info.get("slide_type") or determine_slide_type(info.get("content",""), info.get("title",""), bool(info.get("image_path") or info.get("image_paths")))
    need_img = desired_img_count > 0
    desired_blocks = _desired_text_block_count(info)
    desired_img_count = _desired_image_count(info)
    bullets = info.get("bullets") if isinstance(info.get("bullets"), list) else []
    sc = info.get("structured_content") if isinstance(info.get("structured_content"), list) else []
    text_len = len((info.get("content") or "")) + sum(len(str(b)) for b in bullets) + sum(len(str(x)) for x in sc)

    exact: List[Tuple[int, float]] = []
    near: List[Tuple[int, float]] = []
    fallback: List[Tuple[int, float]] = []

    for sig in catalog:
        if sig.has_rotated_or_vertical_text:
            continue
        if st != 'title' and sig.is_title_only:
            continue
        if st != 'title' and _layout_is_probably_toc(sig):
            continue
        text_blocks = sig.body_count + sig.subtitle_count
        score = 0.0

        if st == 'title':
            if not sig.has_title:
                continue
            score += 8.0
            score += 1.3 if sig.subtitle_count in (0, 1) else -0.8 * max(0, sig.subtitle_count - 1)
        else:
            if text_blocks <= 0:
                continue
            diff = abs(text_blocks - desired_blocks)
            if text_blocks == desired_blocks:
                score += 7.5
            elif diff == 1:
                score += 2.4
            else:
                score -= diff * 2.5
            if text_blocks < desired_blocks:
                score -= (desired_blocks - text_blocks) * 1.25
            if desired_blocks == 1 and text_blocks >= 4:
                score -= 1.35
            if desired_blocks >= 3 and text_blocks >= desired_blocks:
                score += 1.4
            score += 1.2 if sig.has_title else -0.6

        if need_img:
            soft_img_capacity = int(sig.picture_count) + max(0, int(text_blocks) - max(1, desired_blocks))
            if sig.picture_count >= desired_img_count:
                score += 3.5
            elif soft_img_capacity >= desired_img_count:
                score += 2.7
            elif soft_img_capacity > 0:
                score += 0.7 - 1.1 * max(0, desired_img_count - soft_img_capacity)
            else:
                score -= 3.0
        else:
            if sig.picture_count > 0 and desired_blocks <= 1:
                score -= 0.5

        if bullets and text_blocks == 1:
            score += 0.45
        if text_len > 700:
            score += sig.body_area_ratio * 3.2
        if sig.idx in used_recent[-2:]:
            score -= 3.0
        elif sig.idx in used_recent:
            score -= 1.4

        rec = (sig.idx, score)
        if st == 'title' or text_blocks == desired_blocks:
            exact.append(rec)
        elif abs(text_blocks - desired_blocks) == 1:
            near.append(rec)
        else:
            fallback.append(rec)

    pool = exact or near or fallback
    pool.sort(key=lambda x: x[1], reverse=True)
    return pool[:max(1, limit)]


def _best_effort_export_pdf_and_normalize(output_pptx_path: str) -> None:
    """Best-effort postprocess: export PDF and resave PPTX через LibreOffice/PowerPoint.

    Полноценный pdf->pptx roundtrip ненадёжен, поэтому делаем безопасный вариант:
    сохраняем PDF-слепок и выполняем дополнительный re-save PPTX через office engine.
    """
    if os.getenv('PREZAI_POSTPROCESS', '1').strip().lower() in ('0', 'false', 'no'):
        return
    pptx_path = Path(output_pptx_path)
    if not pptx_path.exists():
        return
    pdf_path = pptx_path.with_suffix('.pdf')

    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if soffice:
        try:
            subprocess.run([soffice, '--headless', '--convert-to', 'pdf', '--outdir', str(pptx_path.parent), str(pptx_path)], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
            _debug_log(f'postprocess: pdf exported -> {pdf_path}')
        except Exception as e:
            _debug_log(f'postprocess: pdf export failed: {e}')
        try:
            tmpdir = Path(tempfile.mkdtemp(prefix='prezai_norm_'))
            subprocess.run([soffice, '--headless', '--convert-to', 'pptx', '--outdir', str(tmpdir), str(pptx_path)], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
            normalized = tmpdir / pptx_path.name
            if normalized.exists() and normalized.stat().st_size > 0:
                shutil.copy2(normalized, pptx_path)
                _debug_log(f'postprocess: pptx resaved via soffice -> {pptx_path}')
        except Exception as e:
            _debug_log(f'postprocess: soffice resave failed: {e}')
        return

    try:
        import win32com.client  # type: ignore
        app = win32com.client.DispatchEx('PowerPoint.Application')
        app.Visible = 1
        pres = app.Presentations.Open(str(pptx_path.resolve()), WithWindow=False)
        try:
            pres.SaveCopyAs(str(pdf_path), 32)
        except Exception:
            pass
        pres.Save()
        pres.Close()
        app.Quit()
        _debug_log(f'postprocess: powerpoint resave ok -> {pptx_path}')
    except Exception as e:
        _debug_log(f'postprocess: no office resave available: {e}')



def _shape_text_any_for_cleanup(shape: Any) -> str:
    try:
        if getattr(shape, "has_text_frame", False):
            return str(shape.text_frame.text or "").strip()
    except Exception:
        pass
    try:
        return str(getattr(shape, "text", "") or "").strip()
    except Exception:
        return ""


def _bbox_for_cleanup(shape: Any) -> Tuple[int, int, int, int]:
    return (
        int(getattr(shape, "left", 0) or 0),
        int(getattr(shape, "top", 0) or 0),
        int(getattr(shape, "width", 0) or 0),
        int(getattr(shape, "height", 0) or 0),
    )


def _bbox_intersection_for_cleanup(a: Tuple[int, int, int, int], b: Tuple[int, int, int, int]) -> int:
    ax1, ay1, aw, ah = a
    bx1, by1, bw, bh = b
    ax2, ay2 = ax1 + aw, ay1 + ah
    bx2, by2 = bx1 + bw, by1 + bh
    ix = max(0, min(ax2, bx2) - max(ax1, bx1))
    iy = max(0, min(ay2, by2) - max(ay1, by1))
    return int(ix * iy)


def _post_save_cleanup_gbs_table_artifacts(output_pptx_path: str) -> None:
    """Повторно открывает PPTX и удаляет мусор reference-GBS вокруг отрисованной таблицы.

    Нужна именно post-save стадия: некоторые freeform-надписи после overlay становятся
    видны для python-pptx только после повторного открытия файла.
    """
    try:
        prs2 = Presentation(output_pptx_path)
    except Exception as e:
        _debug_log(f"post-save table cleanup: open failed: {e}")
        return

    changed = False
    sw = int(prs2.slide_width)
    sh = int(prs2.slide_height)

    for slide in prs2.slides:
        try:
            pics = []
            for shp in list(getattr(slide, "shapes", []) or []):
                try:
                    if getattr(shp, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE:
                        bb = _bbox_for_cleanup(shp)
                        # Наш table renderer вставляет широкую невысокую картинку-таблицу.
                        if bb[2] >= int(sw * 0.35) and bb[3] <= int(sh * 0.65) and bb[1] >= int(sh * 0.16):
                            pics.append(shp)
                except Exception:
                    continue
            if not pics:
                continue
            table_pic = max(pics, key=lambda p: int(getattr(p, "width", 0) or 0) * int(getattr(p, "height", 0) or 0))
            table_bb = _bbox_for_cleanup(table_pic)

            # Не применяем к обычным image-слайдам: нужна именно широкая таблица.
            if table_bb[2] < int(sw * 0.55):
                continue

            text_shapes = []
            for shp in list(getattr(slide, "shapes", []) or []):
                txt = _shape_text_any_for_cleanup(shp)
                if not txt:
                    continue
                bb = _bbox_for_cleanup(shp)
                text_shapes.append((shp, txt, bb))
            if not text_shapes:
                continue

            # Заголовок ищем среди верхних видимых текстовых объектов. Нельзя брать
            # просто минимальный top: у декоративных/freeform-фигур из GBS бывают
            # отрицательные координаты, и тогда мусорная сводка ошибочно сохраняется
            # вместо настоящего заголовка.
            visible_title_candidates = [
                item for item in text_shapes
                if item[2][1] >= 0 and item[2][1] <= int(sh * 0.18)
                and "таблица содержит следующие данные" not in item[1].lower()
                and "таблица ниже показывает" not in item[1].lower()
            ]
            if visible_title_candidates:
                title_shape = min(visible_title_candidates, key=lambda item: (item[2][1], item[2][0]))[0]
            else:
                title_shape = min(text_shapes, key=lambda item: (max(0, item[2][1]), item[2][0]))[0]
            keep_ids = set()
            for shp in (title_shape, table_pic):
                try:
                    keep_ids.add(id(getattr(shp, "_element", shp)))
                except Exception:
                    keep_ids.add(id(shp))

            title_bb = _bbox_for_cleanup(title_shape)
            title_bottom = title_bb[1] + title_bb[3]
            content_zone = (0, max(title_bottom, int(sh * 0.10)), sw, int(sh * 0.90) - max(title_bottom, int(sh * 0.10)))

            for shp in list(getattr(slide, "shapes", []) or []):
                try:
                    sid = id(getattr(shp, "_element", shp))
                except Exception:
                    sid = id(shp)
                if sid in keep_ids:
                    continue

                bb = _bbox_for_cleanup(shp)
                if bb[2] <= 0 or bb[3] <= 0:
                    continue
                st = getattr(shp, "shape_type", None)
                txt = _shape_text_any_for_cleanup(shp)
                inter_table = _bbox_intersection_for_cleanup(bb, table_bb)
                inter_content = _bbox_intersection_for_cleanup(bb, content_zone)

                # Удаляем демо-текст/AI-сводку, которая раньше лежала под таблицей,
                # но не трогаем короткий вводный текст над таблицей.
                if txt:
                    low = txt.lower()
                    is_known_demo = (
                        "таблица ниже показывает" in low
                        or "таблица содержит следующие данные" in low
                        or txt in {"Год", "Направленность", "Смысл или маркер"}
                        or low in {"xvii век", "xviii век", "xix век", "география", "школа", "кодекс", "семантика и контекст"}
                    )
                    above_table = (bb[1] >= title_bottom and (bb[1] + bb[3]) <= table_bb[1] and len(txt) <= 220 and not is_known_demo)
                    if above_table:
                        continue
                    _remove_shape(shp)
                    changed = True
                    continue

                if st in {MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.TABLE, MSO_SHAPE_TYPE.GROUP} and inter_content > 0:
                    _remove_shape(shp)
                    changed = True
                    continue

                if st == MSO_SHAPE_TYPE.FREEFORM and inter_table > 0 and not is_background_preservable_shape(shp, sw, sh):
                    _remove_shape(shp)
                    changed = True
                    continue
        except Exception as e:
            _debug_log(f"post-save table cleanup: slide failed: {e}")

    if changed:
        try:
            prs2.save(output_pptx_path)
            _debug_log(f"post-save table cleanup: saved -> {output_pptx_path}")
        except Exception as e:
            _debug_log(f"post-save table cleanup: save failed: {e}")



def _finalize_and_save_prs(prs: Presentation, output_pptx_path: str) -> bool:
    try:
        if os.getenv("PREZAI_DEBUG_DUMP", "").strip() in ("1", "true", "yes"):
            for si, sld in enumerate(prs.slides, start=1):
                debug_dump_slide(sld, si)

        try:
            if _dedupe_thanks_slides_in_prs_v44 is not None:
                _dedupe_thanks_slides_in_prs_v44(prs)
        except Exception:
            pass

        try:
            _apply_default_text_style_to_presentation(prs)
        except Exception as _style_e:
            _debug_log(f"default-style-apply failed: {_style_e}")
        Path(output_pptx_path).parent.mkdir(parents=True, exist_ok=True)
        prs.save(output_pptx_path)
        try:
            _post_save_cleanup_gbs_table_artifacts(output_pptx_path)
        except Exception as _cleanup_e:
            _debug_log(f"post-save table cleanup failed: {_cleanup_e}")
        print(f"✅ (python-pptx) Презентация сохранена: {output_pptx_path}")
        _debug_log(f"saved={output_pptx_path} slides={len(prs.slides)}")
        try:
            _best_effort_export_pdf_and_normalize(output_pptx_path)
        except Exception as _pp_e:
            _debug_log(f'postprocess failed: {_pp_e}')

        if os.getenv("PREZAI_SCAN_FORBIDDEN", "1").strip().lower() not in ("0", "false", "no"):
            hits = scan_pptx_for_forbidden_terms(output_pptx_path)
            if hits:
                print("\n🚨 Найдены потенциально нерелевантные фрагменты (проверьте очистку/контент):")
                for h in hits[:20]:
                    print(f"- slide {h['slide']} ({h['where']}): …{h['fragment']}…")
                if os.getenv("PREZAI_STRICT", "").strip() in ("1", "true", "yes"):
                    return False

        try:
            if os.getenv("PREZAI_QA_VALIDATE", "1").strip().lower() not in ("0", "false", "no"):
                from project_specs.spec_06_quality_assurance.qa_validator_v2 import print_validation_report
                print_validation_report(output_pptx_path, max_issues=80)
        except Exception as _e:
            print(f"⚠️ QA validator недоступен: {_e}")

        return True
    except Exception as e:
        print(f"❌ Ошибка сохранения презентации: {e}")
        return False


def _append_gbs_slides(prs: Presentation, slides: List[Dict[str, Any]], *, start_variant: int = 0) -> None:
    if add_gbs_slide is None:
        return
    recent_gbs_keys: List[str] = []
    for i, info in enumerate(slides):
        try:
            slide, gkey = add_gbs_slide(
                prs, info,
                variant_no=start_variant + i,
                explicit_font=os.getenv('PREZAI_FONT_FAMILY', 'auto'),
                recent_keys=recent_gbs_keys,
            )
            recent_gbs_keys.append(str(gkey))
            recent_gbs_keys = recent_gbs_keys[-6:]
            print(f"🧱 GBS fallback: создан слайд типа {gkey}")
        except Exception as e:
            print(f"⚠️  GBS fallback не удался: {e}")


# -----------------------------
# Adaptive Prototype Mode (python-pptx)
# - выбирает прототипные СЛАЙДЫ под контент (не только layout)
# -----------------------------

def _create_presentation_adaptive_python_pptx(plan_file_path: str, template_path: Optional[str], output_pptx_path: str) -> bool:
    _debug_init_for_output(output_pptx_path)
    try:
        with open(plan_file_path, "r", encoding="utf-8") as f:
            plan = json.load(f)
    except Exception as e:
        print(f"❌ Ошибка при загрузке плана: {e}")
        return False

    if not template_path or not os.path.exists(template_path):
        print("❌ Adaptive mode требует template_path (PPTX с прототипными слайдами).")
        return False

    print(f"🧩 Adaptive mode: прототипные слайды из {template_path}")
    try:
        # ВАЖНО: мы не трогаем masters/layouts, и не удаляем прототипы до создания новых слайдов.
        build_adaptive_from_plan(plan, template_path=template_path, out_path=output_pptx_path, add_thanks=False)
        return True
    except Exception as e:
        print(f"❌ Ошибка Adaptive mode: {e}")
        return False

def _create_presentation_python_pptx(plan_file_path: str, template_path: Optional[str], output_pptx_path: str) -> bool:
    _debug_init_for_output(output_pptx_path)
    # load plan
    try:
        with open(plan_file_path, "r", encoding="utf-8") as f:
            plan = json.load(f)
        slides = plan["slides"] if isinstance(plan, dict) else plan
        assert isinstance(slides, list)
        slides = _normalize_plan_content_blocks(slides)
    except Exception as e:
        print(f"❌ Ошибка при загрузке плана: {e}")
        return False

    fill_mode = _template_fill_mode()
    workflow = _workflow_mode()

    # v11: no pre-split into continuation slides. We keep one semantic slide and rely on shrink/summarize.
    try:
        from project_specs.spec_02_ai_and_planning.capacity_splitter_v1 import split_plan_slides_by_capacity
        from project_specs.spec_04_layout_analysis.template_profiler_v1 import ensure_template_profile
    except Exception:
        split_plan_slides_by_capacity = None  # type: ignore
        ensure_template_profile = None  # type: ignore

    prof_path = None
    if template_path and os.path.exists(template_path) and ensure_template_profile is not None:
        try:
            prof_path = ensure_template_profile(template_path, out_dir=os.path.dirname(os.path.abspath(output_pptx_path)))
        except Exception:
            prof_path = None

    if split_plan_slides_by_capacity is not None:
        try:
            slides = split_plan_slides_by_capacity(slides, profile_path=prof_path)
            slides = _normalize_plan_content_blocks(slides)
        except Exception:
            pass

    try:
        slides = _attach_table_metadata(slides)
        slides = _repair_false_table_flags_and_dumps(slides)
    except Exception:
        pass

    # open template or blank
    if template_path and os.path.exists(template_path):
        print(f"🎨 Используем шаблон (python-pptx): {template_path}")
        print(f"🧠 v4.2 template_fill_mode = {fill_mode}")
        prs = Presentation(template_path)
        global _DEFAULT_TEXT_STYLE_CACHE
        try:
            _DEFAULT_TEXT_STYLE_CACHE = _extract_default_text_style(prs)
        except Exception:
            _DEFAULT_TEXT_STYLE_CACHE = {}

        # Чистим filler в master/layout заранее
        try:
            sanitize_template_text(prs)
        except Exception as e:
            print(f"⚠️  Не удалось полностью очистить текст в masters/layouts: {e}")

        if workflow in {'basic_minimum', 'virtuoso'}:
            pass
        elif fill_mode == 'fill_existing' and any(_is_strict_gbs_image_slide(x) for x in slides):
            print('ℹ️ fill_existing отключен: есть слайды с обязательным GBS image-layout.')
            fill_mode = 'replace_template'
            for idx in range(len(prs.slides) - 1, -1, -1):
                try:
                    _delete_slide(prs, idx)
                except Exception:
                    pass
        elif fill_mode == 'replace_template':
            for idx in range(len(prs.slides) - 1, -1, -1):
                try:
                    _delete_slide(prs, idx)
                except Exception:
                    pass
        elif fill_mode == 'append':
            # сохраняем исходные слайды шаблона, новые добавляем в конец
            pass
        elif fill_mode == 'fill_existing':
            # Выбираем слайды шаблона под план, удаляем остальные, затем заполняем in-place
            target_indices = _select_template_target_indices(prs, slides)
            if not target_indices:
                print('⚠️  fill_existing: нет пригодных template slides -> fallback replace_template')
                for idx in range(len(prs.slides) - 1, -1, -1):
                    try:
                        _delete_slide(prs, idx)
                    except Exception:
                        pass
                fill_mode = 'replace_template'
            else:
                # подчистка filler до заполнения
                for idx in target_indices:
                    try:
                        _cleanup_obvious_filler_texts_on_slide(prs.slides[idx])
                    except Exception:
                        pass
                _delete_all_slides_except(prs, target_indices)

                alternation_existing = True
                fill_count = min(len(slides), len(prs.slides))
                for i in range(fill_count):
                    try:
                        _cleanup_obvious_filler_texts_on_slide(prs.slides[i])
                    except Exception:
                        pass
                    _fill_slide_python(prs.slides[i], slides[i], alternation_left=alternation_existing)
                    alternation_existing = not alternation_existing

                # остаток плана — добавим новыми слайдами через layout pipeline
                slides = slides[fill_count:]
        else:
            print(f"⚠️  Неизвестный PREZAI_TEMPLATE_FILL_MODE='{fill_mode}', используем replace_template")
            fill_mode = 'replace_template'
            for idx in range(len(prs.slides) - 1, -1, -1):
                try:
                    _delete_slide(prs, idx)
                except Exception:
                    pass
    else:
        print("🆕 Создаем новую презентацию без шаблона")
        prs = Presentation()
        try:
            _DEFAULT_TEXT_STYLE_CACHE = _extract_default_text_style(prs)
        except Exception:
            _DEFAULT_TEXT_STYLE_CACHE = {}
        fill_mode = 'replace_template'

    if workflow == 'virtuoso' and (not template_path or not os.path.exists(template_path)):
        print("ℹ️ Режим Виртуоз требует шаблон PPTX. Переключаюсь на БАЗОВЫЙ минимум.")
        workflow = 'basic_minimum'

    # Template-first архитектура:
    # - БАЗОВЫЙ минимум: создаёт НОВЫЕ слайды из slide_layouts шаблона; ГБС не использует.
    # - Виртуоз: сначала пытается заполнить выбранный template slide, и только при неудаче уходит в ГБС.
    if workflow in {'basic_minimum', 'virtuoso'}:
        mode_label = 'БАЗОВЫЙ минимум' if workflow == 'basic_minimum' else 'Виртуоз'
        if template_path and os.path.exists(template_path):
            if workflow == 'basic_minimum':
                print(f"🎼 {mode_label}: использую МАКЕТЫ презентации (меню макетов), без ГБС.")
                source_slide_count = len(prs.slides)
                used_recent_layouts: List[int] = []
                total_slides = len(slides)
                os.environ['PREZAI_KEEP_ART'] = '0'
                for i, info in enumerate(slides):
                    title_preview = (info.get('title') or '')[:60]
                    force_title_layout = _is_title_info(info, position=i, total=total_slides) or _is_thanks_info(info, position=i, total=total_slides)
                    if force_title_layout:
                        ranked = [(0, 999.0)] if len(prs.slide_layouts) > 0 else []
                    else:
                        ranked = _rank_layout_candidates_for_info(prs, info, used_recent_layouts, limit=6)
                        ranked = [x for x in ranked if int(x[0]) != 0] or ranked
                        ranked = _cooldown_layout_candidates(ranked, used_recent_layouts, hard_window=3)
                    if ranked:
                        msg = f"🎯 {mode_label}: пытаюсь layout-кандидаты для '{title_preview}' -> " + ", ".join(f"#{idx}:{sc:.2f}" for idx, sc in ranked[:6])
                        print(msg)
                        _debug_log(msg)
                    else:
                        msg = f"⚠️  {mode_label}: не нашёл layout-кандидатов, беру fallback макет"
                        print(msg)
                        _debug_log(msg)
                    best_slide = None
                    best_q = -1e9
                    best_layout_idx = None
                    threshold = -99.0 if force_title_layout else max(1.85, _template_postcheck_threshold(info, workflow) - 0.55)
                    candidates = ranked or [(_fixed_layout_indices(_build_layout_catalog(prs)).get('title_body', 0), 0.0)]
                    for layout_idx, raw_score in candidates[:6]:
                        slide = prs.slides.add_slide(prs.slide_layouts[layout_idx])
                        try:
                            _cleanup_obvious_filler_texts_on_slide(slide)
                        except Exception:
                            pass
                        _fill_slide_python(slide, info, alternation_left=bool(i % 2 == 0))
                        qscore = _filled_slide_quality_score(slide, info)
                        _debug_log(f"BM try layout#{layout_idx+1}: raw={raw_score:.2f} q={qscore:.2f} thr={threshold:.2f} details={_filled_slide_quality_details(slide, info)}")
                        if qscore > best_q:
                            if best_slide is not None:
                                try:
                                    _delete_slide(prs, len(prs.slides) - 2)
                                except Exception:
                                    pass
                            best_slide = slide
                            best_q = qscore
                            best_layout_idx = layout_idx
                        else:
                            try:
                                _delete_slide(prs, len(prs.slides) - 1)
                            except Exception:
                                pass
                        if force_title_layout:
                            break
                        if qscore >= threshold:
                            break
                    if best_slide is None:
                        layout_idx = 0 if force_title_layout else _fixed_layout_indices(_build_layout_catalog(prs)).get('title_body', 0)
                        best_slide = prs.slides.add_slide(prs.slide_layouts[layout_idx])
                        _fill_slide_python(best_slide, info, alternation_left=bool(i % 2 == 0))
                        best_q = _filled_slide_quality_score(best_slide, info)
                        best_layout_idx = layout_idx
                    final_msg = f"✅ {mode_label}: layout#{int(best_layout_idx)+1 if best_layout_idx is not None else 1} ({best_q:.2f} {'>=' if best_q >= threshold else '<'} {threshold:.2f})"
                    print(final_msg)
                    _debug_log(final_msg)
                    if best_layout_idx is not None:
                        used_recent_layouts.append(int(best_layout_idx))
                        used_recent_layouts = used_recent_layouts[-6:]
                for idx in range(source_slide_count - 1, -1, -1):
                    try:
                        _delete_slide(prs, idx)
                    except Exception:
                        pass
                return _finalize_and_save_prs(prs, output_pptx_path)

            print(f"🎼 {mode_label}: сначала заполняю template-слайды, ГБС только как fallback.")
            entries = _select_template_target_entries(prs, slides)
            source_slide_count = len(prs.slides)
            alternation_existing = True
            total_slides = len(slides)
            recent_gbs_keys: List[str] = []
            os.environ['PREZAI_KEEP_ART'] = '1'

            for i, info in enumerate(slides):
                force_first_template = _is_title_info(info, position=i, total=total_slides) or _is_thanks_info(info, position=i, total=total_slides)
                if force_first_template and len(prs.slides) > 0:
                    entry = {'idx': 0, 'score': 999.0}
                else:
                    entry = entries[i] if i < len(entries) else None
                title_preview = (info.get('title') or '')[:60]
                created_template_copy = False
                template_ok = False
                qscore = -1e9
                qneed = (-99.0 if force_first_template else (_template_postcheck_threshold(info, workflow) - 0.55))
                qsoft = (-99.0 if force_first_template else max(1.65, qneed - 0.65))
                target_copy = None
                src_idx = int(entry['idx']) if entry is not None else -1

                if _is_strict_gbs_image_slide(info):
                    entry = None

                if entry is not None:
                    msg = f"🎯 {mode_label}: пытаюсь template slide#{src_idx+1} <- '{title_preview}' (tmpl={float(entry.get('score', -9999.0)):.2f})"
                    print(msg)
                    _debug_log(msg)
                    try:
                        target_copy = duplicate_slide_in_same_prs(prs, prs.slides[src_idx])
                        created_template_copy = True
                    except Exception:
                        target_copy = prs.slides[src_idx]
                    try:
                        _cleanup_obvious_filler_texts_on_slide(target_copy)
                    except Exception:
                        pass
                    _fill_slide_python(target_copy, info, alternation_left=alternation_existing)
                    qscore = _filled_slide_quality_score(target_copy, info)
                    _debug_log(f"V template slide#{src_idx+1}: q={qscore:.2f} thr={qneed:.2f} details={_filled_slide_quality_details(target_copy, info)}")
                    tmpl_raw = float(entry.get('score', -9999.0)) if entry is not None else -9999.0
                    if force_first_template or qscore >= qneed or (entry is not None and qscore >= qsoft and tmpl_raw >= (_virtuoso_min_score(info) - 0.55)):
                        template_ok = True
                        msg = f"✅ {mode_label}: template ok ({qscore:.2f} >= {qneed:.2f})"
                        print(msg)
                        _debug_log(msg)
                        alternation_existing = not alternation_existing

                if not template_ok:
                    if entry is None:
                        msg = f"⚠️  {mode_label}: подходящего template-кандидата не найдено -> GBS fallback"
                    else:
                        msg = f"⚠️  {mode_label}: template weak ({qscore:.2f} < {qneed:.2f}) -> GBS fallback"
                    print(msg)
                    _debug_log(msg)
                    foundation = None
                    # v13: если template-кандидат вообще был, используем его как фон/декор для reference-GBS overlay.
                    if created_template_copy and target_copy is not None:
                        foundation = target_copy
                    elif entry is not None:
                        try:
                            foundation = duplicate_slide_in_same_prs(prs, prs.slides[int(entry['idx'])])
                        except Exception:
                            foundation = None
                    if foundation is None:
                        foundation = _choose_template_background_foundation(prs, source_slide_count)
                        if foundation is None:
                            try:
                                foundation_layout_idx = _rank_layout_candidates_for_info(prs, info, [], limit=1)[0][0]
                            except Exception:
                                foundation_layout_idx = choose_blank_layout_index(prs) if 'choose_blank_layout_index' in globals() else 0
                            _debug_log(f"V fallback foundation=layout#{int(foundation_layout_idx)+1 if foundation_layout_idx is not None else 1}")
                        else:
                            foundation_layout_idx = None
                            _debug_log("V fallback foundation=template-theme-slide")
                    else:
                        foundation_layout_idx = None
                        _debug_log(f"V fallback foundation=template-background#{src_idx+1 if src_idx >= 0 else 0}")
                    try:
                        if foundation is None:
                            gslide, gkey = add_gbs_slide(
                                prs, info, variant_no=i,
                                explicit_font=os.getenv('PREZAI_FONT_FAMILY', 'auto'),
                                foundation_layout_idx=foundation_layout_idx,
                                recent_keys=recent_gbs_keys,
                            )
                        else:
                            gslide, gkey = add_gbs_slide(
                                prs, info, variant_no=i,
                                explicit_font=os.getenv('PREZAI_FONT_FAMILY', 'auto'),
                                foundation_slide=foundation,
                                recent_keys=recent_gbs_keys,
                            )
                        recent_gbs_keys.append(str(gkey))
                        recent_gbs_keys = recent_gbs_keys[-6:]
                        msg = f"🧱 {mode_label}: GBS fallback type={gkey}"
                        print(msg)
                        _debug_log(msg)
                    except Exception as e:
                        print(f"⚠️  GBS не удался: {e}")

            for idx in range(source_slide_count - 1, -1, -1):
                try:
                    _delete_slide(prs, idx)
                except Exception:
                    pass
            return _finalize_and_save_prs(prs, output_pptx_path)

        if workflow == 'basic_minimum':
            print(f"🧱 {mode_label}: шаблона нет, создаю базовые слайды по fixed layout logic.")
            for idx in range(len(prs.slides) - 1, -1, -1):
                try:
                    _delete_slide(prs, idx)
                except Exception:
                    pass
            catalog = _build_layout_catalog(prs)
            fixed = _fixed_layout_indices(catalog)
            for i, info in enumerate(slides):
                if _is_strict_gbs_image_slide(info) and add_gbs_slide is not None:
                    add_gbs_slide(
                        prs, info,
                        variant_no=i,
                        explicit_font=os.getenv('PREZAI_FONT_FAMILY', 'auto'),
                    )
                    continue
                st = info.get('slide_type') or determine_slide_type(info.get('content',''), info.get('title',''), bool(info.get('image_path') or info.get('image_paths')))
                layout_idx = fixed.get('title_body_pic' if (info.get('image_path') or info.get('image_paths')) else ('title_only' if st in ('title','section') else 'title_body'), 0)
                slide = prs.slides.add_slide(prs.slide_layouts[layout_idx])
                _fill_slide_python(slide, {**info, 'slide_type': st}, alternation_left=True)
            return _finalize_and_save_prs(prs, output_pptx_path)

        print(f"🧱 {mode_label}: шаблона нет, создаю слайды из ГБС.")
        for idx in range(len(prs.slides) - 1, -1, -1):
            try:
                _delete_slide(prs, idx)
            except Exception:
                pass
        _append_gbs_slides(prs, slides, start_variant=0)
        return _finalize_and_save_prs(prs, output_pptx_path)

    catalog = _build_layout_catalog(prs)
    used_recent: List[int] = []
    used_all_layouts: set = set()
    smart_layouts = os.getenv("PREZAI_SMART_LAYOUTS", "0").strip().lower() in ("1", "true", "yes")
    layout_strategy = _layout_strategy_mode()
    fixed = _fixed_layout_indices(catalog) if not smart_layouts else {}
    alternation = True

    # add slides (append mode or leftovers after fill_existing)
    for info in slides:
        st = info.get("slide_type") or determine_slide_type(info.get("content",""), info.get("title",""), bool(info.get("image_path")))
        need_img = _desired_image_count(info) > 0
        sc = info.get("structured_content") if isinstance(info.get("structured_content"), list) else []
        desired_blocks = 1
        if st in ("two_texts", "three_texts", "four_texts"):
            desired_blocks = {"two_texts": 2, "three_texts": 3, "four_texts": 4}.get(st, 1)
        elif sc and 2 <= len(sc) <= 4:
            desired_blocks = min(max(2, len(sc)), 4)
        try:
            bullets = info.get("bullets") if isinstance(info.get("bullets"), list) else []
            text_len = len((info.get("content") or "")) + sum(len(str(b)) for b in bullets) + sum(len(str(x)) for x in sc)
        except Exception:
            text_len = len((info.get("content") or ""))

        if smart_layouts:
            # Текущий "умный" режим (как раньше): скоринг + разнообразие макетов
            layout_idx = _select_layout_idx(
                catalog,
                st,
                need_img,
                used_recent[-3:],
                desired_blocks=desired_blocks,
                text_len=text_len,
                used_all=used_all_layouts,
                strategy=layout_strategy,
            )
        else:
            # Консервативный режим: без автоподбора макетов.
            # Титульные/секционные -> title_only, обычные -> title_body (или title_body_pic).
            if st in ("title", "section"):
                layout_idx = fixed.get("title_only", 0)
            else:
                layout_idx = fixed.get("title_body_pic" if need_img else "title_body", 0)
        layout = prs.slide_layouts[layout_idx]
        slide = prs.slides.add_slide(layout)
        try:
            _cleanup_obvious_filler_texts_on_slide(slide)
        except Exception:
            pass
        _fill_slide_python(slide, {**info, "slide_type": st}, alternation_left=alternation)
        alternation = not alternation
        used_recent.append(layout_idx)
        used_all_layouts.add(layout_idx)

    try:
        if os.getenv("PREZAI_DEBUG_DUMP", "").strip() in ("1", "true", "yes"):
            for si, sld in enumerate(prs.slides, start=1):
                debug_dump_slide(sld, si)

        try:
            if _dedupe_thanks_slides_in_prs_v44 is not None:
                _dedupe_thanks_slides_in_prs_v44(prs)
        except Exception:
            pass

        try:
            _apply_default_text_style_to_presentation(prs)
        except Exception as _style_e:
            _debug_log(f"default-style-apply failed: {_style_e}")
        Path(output_pptx_path).parent.mkdir(parents=True, exist_ok=True)
        prs.save(output_pptx_path)
        try:
            _post_save_cleanup_gbs_table_artifacts(output_pptx_path)
        except Exception as _cleanup_e:
            _debug_log(f"post-save table cleanup failed: {_cleanup_e}")
        print(f"✅ (python-pptx) Презентация сохранена: {output_pptx_path}")

        if os.getenv("PREZAI_SCAN_FORBIDDEN", "1").strip().lower() not in ("0", "false", "no"):
            hits = scan_pptx_for_forbidden_terms(output_pptx_path)
            if hits:
                print("\n🚨 Найдены потенциально нерелевантные фрагменты (проверьте очистку/контент):")
                for h in hits[:20]:
                    print(f"- slide {h['slide']} ({h['where']}): …{h['fragment']}…")
                if os.getenv("PREZAI_STRICT", "").strip() in ("1", "true", "yes"):
                    return False

        try:
            from project_specs.spec_06_quality_assurance.quality_validator import print_validation_report
            if os.getenv("PREZAI_QA_VALIDATE", "1").strip().lower() not in ("0", "false", "no"):
                print_validation_report(output_pptx_path, max_issues=60)
        except Exception as _e:
            print(f"⚠️ QA validator v4.2 недоступен: {_e}")

        return True
    except Exception as e:
        print(f"❌ Ошибка сохранения презентации: {e}")
        return False

# -----------------------------
# COM реализация (алгоритм мечты — прототип)
# -----------------------------

def _create_presentation_com(plan_file_path: str, template_path: Optional[str], output_pptx_path: str) -> bool:
    """
    Прототип мечты:
    - выбираем лучший ПРОТОТИП-слайд из template (по структуре)
    - дублируем его в output и заменяем текст/картинку в существующих блоках
    """
    if not template_path or not os.path.exists(template_path):
        # COM без шаблона смысла мало
        return _create_presentation_python_pptx(plan_file_path, template_path, output_pptx_path)

    import win32com.client  # type: ignore

    # load plan
    with open(plan_file_path, "r", encoding="utf-8") as f:
        plan = json.load(f)
    slides = plan["slides"] if isinstance(plan, dict) else plan

    # PowerPoint constants (минимально)
    msoTrue = -1
    ppWindowMinimized = 2
    ppLayoutTitle = 1

    app = win32com.client.DispatchEx("PowerPoint.Application")
    try:
        app.Visible = msoTrue
        try:
            app.WindowState = ppWindowMinimized
        except Exception:
            pass

        tpl = app.Presentations.Open(str(Path(template_path).resolve()), WithWindow=msoTrue, ReadOnly=msoTrue)
        out = app.Presentations.Add()

        # каталог прототипов
        proto = []
        for i in range(1, tpl.Slides.Count + 1):
            s = tpl.Slides(i)
            txt_boxes = 0
            pics = 0
            has_title = False
            for j in range(1, s.Shapes.Count + 1):
                sh = s.Shapes(j)
                try:
                    if sh.HasTextFrame and sh.TextFrame.HasText:
                        txt_boxes += 1
                        if sh.Type == 14:  # msoPlaceholder
                            try:
                                if sh.PlaceholderFormat.Type in (1, 3):
                                    has_title = True
                            except Exception:
                                pass
                except Exception:
                    pass
                try:
                    if sh.Type in (13, 11):  # msoPicture / msoLinkedPicture
                        pics += 1
                except Exception:
                    pass
            proto.append((i, has_title, txt_boxes, pics))

        def score_for(slide_info, p):
            st = slide_info.get("slide_type","regular")
            need_img = bool(slide_info.get("image_path"))
            _, has_title, txt_boxes, pics = p
            score = 0.0
            score += 2.0 if has_title else -1.0
            if st == "title":
                score += 3.0 if txt_boxes <= 2 else 0.0
            if st == "text_image":
                score += 5.0 if pics > 0 else -2.0
            if st in ("regular","bullet_list","quote"):
                score += 3.0 if txt_boxes >= 2 else 0.0
            if need_img and pics > 0:
                score += 2.0
            return score

        used = {}

        def pick(slide_info):
            best = None
            best_s = -1e9
            for p in proto:
                s = score_for(slide_info, p)
                # penalize repeats
                s -= used.get(p[0], 0) * 1.5
                if s > best_s:
                    best_s = s
                    best = p[0]
            used[best] = used.get(best, 0) + 1
            return best

        # генерируем
        for slide_info in slides:
            src_idx = pick(slide_info)
            tpl.Slides(src_idx).Copy()
            out.Slides.Paste(out.Slides.Count + 1)
            new_slide = out.Slides(out.Slides.Count)

            title = (slide_info.get("title") or "").strip()
            body = (slide_info.get("content") or "").strip()
            bullets = slide_info.get("bullets") if isinstance(slide_info.get("bullets"), list) else []

            # title
            try:
                if new_slide.Shapes.HasTitle:
                    new_slide.Shapes.Title.TextFrame.TextRange.Text = title
            except Exception:
                pass

            # find best body box: largest text frame excluding title
            best_shape = None
            best_area = -1
            for j in range(1, new_slide.Shapes.Count + 1):
                sh = new_slide.Shapes(j)
                try:
                    if sh.HasTextFrame:
                        if new_slide.Shapes.HasTitle and sh.Name == new_slide.Shapes.Title.Name:
                            continue
                        # exclude picture placeholders
                        try:
                            if sh.Type == 14 and sh.PlaceholderFormat.Type == 18:
                                continue
                        except Exception:
                            pass
                        area = sh.Width * sh.Height
                        if area > best_area:
                            best_area = area
                            best_shape = sh
                except Exception:
                    continue

            if best_shape is not None:
                tr = best_shape.TextFrame.TextRange
                tr.Text = ""  # clear

                if bullets:
                    tr.Text = "\r".join([str(b).strip() for b in bullets if str(b).strip()])
                    try:
                        tr.ParagraphFormat.Bullet.Visible = msoTrue
                    except Exception:
                        pass
                else:
                    tr.Text = body

                # autofit
                try:
                    best_shape.TextFrame2.AutoSize = 1  # msoAutoSizeTextToFitShape
                except Exception:
                    pass

            # image
            img = slide_info.get("image_path")
            if img and os.path.exists(img):
                placed = False
                # try picture placeholders
                for j in range(1, new_slide.Shapes.Count + 1):
                    sh = new_slide.Shapes(j)
                    try:
                        if sh.Type == 14 and sh.PlaceholderFormat.Type == 18:
                            sh.Fill.UserPicture(img)
                            placed = True
                            break
                    except Exception:
                        continue
                if not placed:
                    # add on right side
                    try:
                        new_slide.Shapes.AddPicture(img, False, True, 420, 170, 300, 300)
                    except Exception:
                        pass

        # save
        out.SaveAs(str(Path(output_pptx_path).resolve()))
        out.Close()
        tpl.Close()
        return True

    finally:
        try:
            app.Quit()
        except Exception:
            pass
