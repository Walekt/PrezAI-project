# -*- coding: utf-8 -*-
from __future__ import annotations

import os
import re
import math
import tempfile
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Sequence, Tuple

from pptx import Presentation
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_VERTICAL_ANCHOR
from pptx.util import Pt
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

try:
    from PIL import Image, ImageDraw, ImageFont
except Exception:  # pragma: no cover
    Image = None  # type: ignore
    ImageDraw = None  # type: ignore
    ImageFont = None  # type: ignore
from project_specs.spec_04_layout_analysis.text_target_policy import (
    is_primary_text_container,
    is_background_preservable_shape,
)

try:
    from project_specs.spec_05_rendering.style_preserving_writer import write_text_preserve_style, TextFitPolicy
except Exception:
    write_text_preserve_style = None  # type: ignore
    TextFitPolicy = None  # type: ignore

try:
    from project_specs.spec_05_rendering.text_fit_engine_v2 import FitConfig, fit_lines_to_shape
except Exception:
    FitConfig = None  # type: ignore
    fit_lines_to_shape = None  # type: ignore

try:
    from project_specs.spec_05_rendering.reference_slide_library import (
        get_builtin_gbs_reference_deck_path,
        find_gbs_reference_entry,
        get_available_gbs_reference_keys,
        clone_slide_from_presentation,
        overlay_reference_shapes_onto_slide,
    )
except Exception:
    get_builtin_gbs_reference_deck_path = None  # type: ignore
    find_gbs_reference_entry = None  # type: ignore
    get_available_gbs_reference_keys = None  # type: ignore
    clone_slide_from_presentation = None  # type: ignore
    overlay_reference_shapes_onto_slide = None  # type: ignore


def _font_name(explicit: Optional[str] = None) -> Optional[str]:
    v = (explicit or os.getenv("PREZAI_FONT_FAMILY", "") or "").strip()
    if not v or v.lower() in {"auto", "theme", "default"}:
        return None
    return v


def _dbg(msg: str) -> None:
    try:
        if (os.getenv("PREZAI_DEBUG", "") or "").strip().lower() not in {"1", "true", "yes", "on", "debug"}:
            return
        path = (os.getenv("PREZAI_DEBUG_LOG", "") or "").strip()
        if path:
            with open(path, "a", encoding="utf-8") as fh:
                fh.write(msg.rstrip() + "\n")
        else:
            print(msg)
    except Exception:
        pass


def _sample_text_style(slide: Any) -> Dict[str, Any]:
    style: Dict[str, Any] = {}
    try:
        shapes = list(getattr(slide, 'shapes', []))
    except Exception:
        shapes = []
    for sh in shapes:
        if not getattr(sh, 'has_text_frame', False):
            continue
        try:
            txt = (sh.text_frame.text or '').strip()
        except Exception:
            txt = ''
        if not txt and not getattr(sh, 'is_placeholder', False):
            continue
        try:
            paras = sh.text_frame.paragraphs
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
                try:
                    if getattr(font, 'bold', None) is not None:
                        style['bold'] = bool(font.bold)
                except Exception:
                    pass
                if style:
                    return style
        if txt:
            return style
    return style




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
    s = _LIST_MARKER_RE.sub("", str(text or "").strip(), count=1).strip()
    return re.sub(r"^\|\s*", "", s).strip()


def _split_inline_list_markers(text: Any) -> List[str]:
    raw = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    raw = re.sub(r"\n{3,}", "\n\n", raw).strip()
    if not raw:
        return []
    out: List[str] = []
    for src_line in raw.splitlines():
        line = src_line.strip()
        if not line:
            continue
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
    clean: List[str] = []
    seen = set()
    for x in out:
        key = re.sub(r"\s+", " ", x).strip().lower()
        if not key or key in seen:
            continue
        seen.add(key)
        clean.append(x)
    return clean


def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip())


def _split_paragraphs(text: str) -> List[str]:
    raw = (text or "").strip()
    if not raw:
        return []
    if _looks_like_marked_list_text(raw):
        items = _split_inline_list_markers(raw)
        if items:
            return items
    parts = [p.strip() for p in re.split(r"\n\s*\n|\r\n\s*\r\n", raw) if p.strip()]
    if len(parts) == 1 and "\n" in raw:
        return [ln.strip() for ln in raw.splitlines() if ln.strip()]
    return parts or [_norm(raw)]


def _lines_from_info(info: Dict[str, Any]) -> List[str]:
    # Важно: bullets имеют приоритет над content. В старых планах content часто
    # содержит одну строку вида '• a • b • c', а bullets уже заполнен правильно.
    bullets = _normalize_list_items(info.get("bullets") if isinstance(info.get("bullets"), list) else [])
    if bullets:
        return bullets
    sc = info.get("structured_content") if isinstance(info.get("structured_content"), list) else []
    if sc:
        out: List[str] = []
        for x in sc:
            if _looks_like_marked_list_text(x):
                out.extend(_split_inline_list_markers(x))
            else:
                val = _norm(str(x))
                if val:
                    out.append(val)
        if out:
            return out
    raw_content = info.get("content")
    if isinstance(raw_content, list):
        blocks: List[str] = []
        for x in raw_content:
            if _looks_like_marked_list_text(x):
                blocks.extend(_split_inline_list_markers(x))
            else:
                val = _norm(str(x))
                if val:
                    blocks.append(val)
        if blocks:
            return blocks
    return _split_paragraphs(raw_content or "")

def _title_from_info(info: Dict[str, Any]) -> str:
    title = _norm(info.get("title") or "")
    if not title:
        return "Слайд"
    low = title.lower()
    if re.fullmatch(r"\d+[\-–—]?й?\s+сла[йд]\.?", low) or low in {"слайд", "slide", "section"}:
        return "Слайд"
    if len(title) > 110:
        parts = re.split(r"(?<=[.!?])\s+|\s+[—–-]\s+|:\s+", title)
        first = _norm(parts[0] if parts else title)
        if 8 <= len(first) <= 110:
            return first
        return title
    return title


def _body_text_from_info(info: Dict[str, Any]) -> str:
    return "\n\n".join(_lines_from_info(info)).strip()


def _image_paths_from_info(info: Dict[str, Any]) -> List[str]:
    out: List[str] = []
    seen = set()
    vals: List[str] = []
    if str(info.get("image_path") or "").strip():
        vals.append(str(info.get("image_path") or "").strip())
    if isinstance(info.get("image_paths"), list):
        vals.extend(str(x).strip() for x in info.get("image_paths") if str(x).strip())
    for p in vals:
        if p not in seen:
            seen.add(p)
            out.append(p)
    return out


def _contains_any(text: str, words: Sequence[str]) -> bool:
    low = (text or "").lower()
    return any(w in low for w in words)


def _detect_profile(info: Dict[str, Any]) -> Dict[str, Any]:
    title = _title_from_info(info)
    lines = _lines_from_info(info)
    body = _body_text_from_info(info)
    combined = (title + "\n" + body).lower()
    bullets = info.get("bullets") if isinstance(info.get("bullets"), list) else []
    structured = info.get("structured_content") if isinstance(info.get("structured_content"), list) else []
    slide_type = str(info.get("slide_type") or "").lower()
    image_paths = _image_paths_from_info(info)
    has_image = bool(image_paths)
    table_rows, _, _ = _table_payload_from_info(info)
    has_table = bool(table_rows)
    is_bullets = bool(bullets) or any(re.match(r"^([•\-*]|\d+[\.)])\s+", x or "") for x in lines)
    is_reference = _contains_any(combined, ["источ", "литератур", "reference", "bibliography", "doi", "url"]) or slide_type in {"bibliography", "literature"}
    is_process = _contains_any(combined, ["этап", "шаг", "process", "step", "phase"]) or slide_type in {"process", "steps", "three_texts"}
    is_comparison = _contains_any(combined, ["с одной стороны", "с другой", "vs", "против", "до", "после", "плюсы", "минусы", "сравн"])
    is_quote = len(lines) <= 2 and len(body) <= 240 and any(q in combined for q in ["«", "»", '"'])
    is_narrative = not is_bullets and len(lines) <= 2 and len(body) >= 180
    short_items = sum(1 for x in lines if len(x) <= 85)
    dense = len(body) > 900 or len(lines) >= 6
    title_len = len(title)
    block_count = len([x for x in (structured or lines) if str(x).strip()]) or 1
    return {
        "title": title,
        "lines": lines,
        "body": body,
        "body_len": len(body),
        "title_len": title_len,
        "block_count": max(1, min(6, block_count)),
        "has_image": has_image,
        "has_table": has_table,
        "image_count": max(0, len(image_paths)),
        "is_bullets": is_bullets,
        "is_reference": is_reference,
        "is_process": is_process,
        "is_comparison": is_comparison,
        "is_quote": is_quote,
        "is_narrative": is_narrative,
        "short_items": short_items,
        "dense": dense,
        "slide_type": slide_type,
    }


@dataclass
class GBSLayoutSpec:
    key: str
    label: str
    slots: int
    has_image: bool = False
    density: str = "medium"
    family: str = "content"
    image_count: int = 0




SEMANTIC_GBS_MAP: Dict[str, List[str]] = {
    "title": ["title_body", "title_center_panel"],
    "regular": ["title_body", "title_center_panel", "title_hero_band"],
    "two_texts": ["title_two_columns", "title_story_split", "title_bullet_symbols2"],
    "three_texts": ["title_three_cards", "title_icon_list3", "title_symbol_columns3"],
    "four_texts": ["title_four_grid", "title_timeline4"],
    "bullet_list": ["title_checklist", "title_body"],
    "quote": ["title_quote", "title_body"],
    "table": ["table_and_img2", "table_and_img1", "title_table"],
}


def _semantic_reference_keys(info: Dict[str, Any]) -> List[str]:
    slide_type = str(info.get("slide_type") or "").strip().lower()
    # Важно: slide_type="table" сам по себе ещё не означает наличие таблицы.
    # ИИ часто создаёт вводный слайд "Таблица" без table_data; его нельзя вести в title_table,
    # иначе появляется пустая демонстрационная сетка.
    table_rows_for_payload, _, _ = _table_payload_from_info(info)
    has_table_payload = bool(table_rows_for_payload)
    if slide_type == "table" and not has_table_payload:
        slide_type = "regular"
    image_paths = _image_paths_from_info(info)
    if has_table_payload:
        if len(image_paths) >= 2:
            return ["table_and_img2", "table_and_img1", "title_table"]
        if len(image_paths) == 1:
            return ["table_and_img1", "title_table"]
        return ["title_table"]
    if image_paths or slide_type == "text_image":
        cnt = max(1, len(image_paths))
        if cnt >= 3:
            return ["title_three_images_right", "title_three_images_left"]
        if cnt == 2:
            return ["title_two_images_right", "title_two_images_left", "title_two_images_down"]
        return ["title_image_right", "title_image_left"]

    # Если рядом нет картинок/таблиц, длинный текст лучше разложить в 2/3/4 блока,
    # а не ужимать один абзац до микроскопического размера.
    lines = [x for x in _lines_from_info(info) if str(x).strip()]
    body = _body_text_from_info(info)
    text_len = len(body)
    if slide_type in {"regular", "", "body", "content"}:
        if len(lines) >= 4 or text_len >= 1050:
            return ["title_four_grid", "title_timeline4", "title_three_cards", "title_body"]
        if len(lines) >= 3 or text_len >= 760:
            return ["title_three_cards", "title_icon_list3", "title_symbol_columns3", "title_body"]
        if len(lines) >= 2 or text_len >= 460:
            return ["title_two_columns", "title_story_split", "title_bullet_symbols2", "title_body"]

    keys = SEMANTIC_GBS_MAP.get(slide_type)
    if keys:
        return list(keys)
    return list(SEMANTIC_GBS_MAP.get("regular", ["title_body"]))

GBS_LAYOUTS: List[GBSLayoutSpec] = [
    GBSLayoutSpec("title_table", "Заголовок + таблица", 1, False, "high", "table"),
    GBSLayoutSpec("table_and_img1", "Заголовок + таблица + 1 изображение", 1, True, "high", "table", 1),
    GBSLayoutSpec("table_and_img2", "Заголовок + таблица + 2 изображения", 1, True, "high", "table", 2),
    GBSLayoutSpec("title_body", "Заголовок + текст", 1, False, "low", "content"),
    GBSLayoutSpec("title_two_columns", "Заголовок + 2 блока", 2, False, "medium", "content"),
    GBSLayoutSpec("title_three_cards", "Заголовок + 3 карточки", 3, False, "medium", "cards"),
    GBSLayoutSpec("title_four_grid", "Заголовок + 4 блока", 4, False, "high", "grid"),
    GBSLayoutSpec("title_image_right", "Заголовок + текст + изображение справа", 1, True, "medium", "image", 1),
    GBSLayoutSpec("title_two_images_right", "Заголовок + текст + 2 изображения справа", 1, True, "medium", "image", 2),
    GBSLayoutSpec("title_three_images_right", "Заголовок + текст + 3 изображения справа", 1, True, "medium", "image", 3),
    GBSLayoutSpec("title_quote", "Акцент / цитата", 1, False, "low", "accent"),
    GBSLayoutSpec("title_bibliography", "Источники / список", 1, False, "high", "reference"),
    GBSLayoutSpec("title_image_left", "Заголовок + изображение слева", 1, True, "medium", "image", 1),
    GBSLayoutSpec("title_two_images_left", "Заголовок + 2 изображения слева", 1, True, "medium", "image", 2),
    GBSLayoutSpec("title_three_images_left", "Заголовок + 3 изображения слева", 1, True, "medium", "image", 3),
    GBSLayoutSpec("title_timeline4", "Заголовок + 4 этапа", 4, False, "high", "timeline"),
    GBSLayoutSpec("title_center_panel", "Заголовок + центральная панель", 1, False, "low", "accent"),
    GBSLayoutSpec("title_checklist", "Заголовок + чеклист", 1, False, "medium", "list"),
    GBSLayoutSpec("title_hero_band", "Заголовок + широкая акцентная полоса", 1, False, "low", "accent"),
    GBSLayoutSpec("title_story_split", "Заголовок + вводный тезис + основной текст", 2, False, "medium", "content"),
    GBSLayoutSpec("title_icon_list3", "Иконки + 3 пункта", 3, False, "medium", "icon_list"),
    GBSLayoutSpec("title_symbol_columns3", "3 колонки с символами", 3, False, "medium", "icon_list"),
    GBSLayoutSpec("title_people_grid6", "Сетка 6 подписей", 6, False, "high", "gallery"),
    GBSLayoutSpec("title_bullet_symbols2", "2 колонки со значками", 2, False, "medium", "list"),
    GBSLayoutSpec("title_two_images_down", "Заголовок + текст + 2 изображения снизу", 1, True, "medium", "image", 2),
]



def choose_blank_layout_index(prs: Presentation) -> int:
    best_idx = 0
    best_score = 10 ** 9
    for i, lo in enumerate(prs.slide_layouts):
        try:
            ph = len(getattr(lo, "placeholders", []) or [])
        except Exception:
            ph = 99
        try:
            sh = len(getattr(lo, "shapes", []) or [])
        except Exception:
            sh = ph
        sc = ph * 10 + sh
        if sc < best_score:
            best_score = sc
            best_idx = i
    return best_idx


def _set_run_font(run: Any, size_pt: int, bold: bool = False, explicit_font: Optional[str] = None, style: Optional[Dict[str, Any]] = None) -> None:
    try:
        run.font.size = Pt(size_pt)
    except Exception:
        pass
    try:
        run.font.bold = bold
    except Exception:
        pass
    fname = _font_name(explicit_font) or (style or {}).get('font_name')
    if fname:
        try:
            run.font.name = fname
        except Exception:
            pass
    style = style or {}
    try:
        if style.get('rgb') is not None:
            run.font.color.rgb = style['rgb']
        elif style.get('theme_color') is not None:
            run.font.color.theme_color = style['theme_color']
    except Exception:
        pass


def _force_text_black_if_no_explicit_color(shape: Any) -> None:
    if shape is None or not getattr(shape, 'has_text_frame', False):
        return
    try:
        color = RGBColor(0, 0, 0)
        for p in list(shape.text_frame.paragraphs or []):
            try:
                p.font.color.rgb = color
            except Exception:
                pass
            for r in list(getattr(p, 'runs', []) or []):
                try:
                    r.font.color.rgb = color
                except Exception:
                    pass
    except Exception:
        pass


def _textbox(slide: Any, left: int, top: int, width: int, height: int, text: str = "", *,
             size_pt: int = 18, bold: bool = False, align=PP_ALIGN.LEFT,
             explicit_font: Optional[str] = None, style: Optional[Dict[str, Any]] = None) -> Any:
    tb = slide.shapes.add_textbox(left, top, width, height)
    tf = tb.text_frame
    tf.word_wrap = True
    try:
        tf.vertical_anchor = MSO_VERTICAL_ANCHOR.TOP
    except Exception:
        pass
    try:
        tf.margin_left = 0
        tf.margin_right = 0
        tf.margin_top = 0
        tf.margin_bottom = 0
    except Exception:
        pass
    try:
        tf.clear()
    except Exception:
        pass
    lines = [str(x).strip() for x in ((text or "").splitlines()) if str(x).strip()] or [""]
    font_pt = int(size_pt)
    try:
        if fit_lines_to_shape is not None and FitConfig is not None:
            content_len = len(" ".join(lines).strip())
            floor_pt = 16 if content_len >= 40 else min(int(size_pt), 14)
            cfg = FitConfig(min_pt=max(8, floor_pt), max_pt=max(int(size_pt), floor_pt))
            fit = fit_lines_to_shape(tb, lines, bullets=False, base_pt=max(int(size_pt), floor_pt), cfg=cfg)
            font_pt = int(max(floor_pt, getattr(fit, 'font_pt', size_pt) or size_pt))
    except Exception:
        font_pt = int(size_pt)
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = ln
        try:
            p.alignment = align
        except Exception:
            pass
        for r in p.runs:
            _set_run_font(r, font_pt, bold=bold, explicit_font=explicit_font, style=style)
    return tb


def _outlined_rect(slide: Any, left: int, top: int, width: int, height: int, *, rounded: bool = True, style: Optional[Dict[str, Any]] = None) -> Any:
    typ = MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE if rounded else MSO_AUTO_SHAPE_TYPE.RECTANGLE
    shp = slide.shapes.add_shape(typ, left, top, width, height)
    try:
        shp.fill.background()
    except Exception:
        pass
    try:
        shp.line.width = Pt(1.0)
    except Exception:
        pass
    style = style or {}
    try:
        if style.get('rgb') is not None:
            shp.line.color.rgb = style['rgb']
        elif style.get('theme_color') is not None:
            shp.line.color.theme_color = style['theme_color']
    except Exception:
        pass
    return shp


def _add_picture_contained(slide: Any, path: str, left: int, top: int, width: int, height: int) -> Optional[Any]:
    if not path or not os.path.exists(path):
        return None
    try:
        box_left, box_top, box_w, box_h = int(left), int(top), max(1, int(width)), max(1, int(height))
        if Image is not None:
            with Image.open(path) as im:
                iw, ih = im.size
            if iw > 0 and ih > 0:
                scale = min(float(box_w) / float(iw), float(box_h) / float(ih))
                pic_w = max(1, int(round(iw * scale)))
                pic_h = max(1, int(round(ih * scale)))
                box_left = box_left + max(0, (box_w - pic_w) // 2)
                box_top = box_top + max(0, (box_h - pic_h) // 2)
                box_w, box_h = pic_w, pic_h
        return slide.shapes.add_picture(path, box_left, box_top, width=box_w, height=box_h)
    except Exception:
        return None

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


def _table_is_separator_row(cells: List[str]) -> bool:
    compact = [c.replace(" ", "") for c in cells if c is not None]
    if not compact:
        return False
    return all(c and set(c) <= set("-–—=:+") for c in compact)


def _normalize_table_rows(rows: Any) -> List[List[str]]:
    if not isinstance(rows, list):
        return []
    out: List[List[str]] = []
    for row in rows:
        if not isinstance(row, list):
            continue
        cells = [re.sub(r"\s+", " ", str(c or "")).strip() for c in row]
        if any(cells):
            out.append(cells)
    if len(out) < 2:
        return []
    max_cols = max((len(r) for r in out), default=0)
    if max_cols < 2:
        return []
    norm: List[List[str]] = []
    for row in out:
        if len(row) < max_cols:
            row = row + [""] * (max_cols - len(row))
        elif len(row) > max_cols:
            row = row[:max_cols]
        if not _table_is_separator_row(row):
            norm.append(row)
    return norm if len(norm) >= 2 else []


def _extract_table_from_text(text: str) -> Tuple[List[List[str]], str, str]:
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
            if len(cells) >= 2:
                counts[len(cells)] = counts.get(len(cells), 0) + 1
        if not counts:
            cur = []
            return
        cols = max(counts.items(), key=lambda kv: (kv[1], kv[0]))[0]
        rows = []
        idxs = []
        for idx, cells in cur:
            if len(cells) < 2:
                continue
            if len(cells) < cols:
                cells = cells + [""] * (cols - len(cells))
            elif len(cells) > cols:
                cells = cells[:cols]
            if _table_is_separator_row(cells):
                continue
            rows.append(cells)
            idxs.append(idx)
        if len(rows) < 2 or cols < 2:
            cur = []
            return
        cand = {
            "rows": rows,
            "score": len(rows) * cols,
            "start": idxs[0],
            "end": idxs[-1],
        }
        if best is None or cand["score"] > best["score"]:
            best = cand
        cur = []

    for idx, line in enumerate(lines):
        cells = _table_cells_from_line(line)
        if len(cells) >= 2:
            cur.append((idx, cells))
        else:
            flush()
    flush()
    if best is None:
        return [], "", ""
    rows = _normalize_table_rows(best["rows"])
    if not rows:
        return [], "", ""
    before = "\n".join([ln.strip() for ln in lines[:best["start"]] if ln.strip()]).strip()
    after = "\n".join([ln.strip() for ln in lines[best["end"] + 1:] if ln.strip()]).strip()
    return rows, before, after


def _text_looks_like_table_dump(text: str, rows: List[List[str]]) -> bool:
    """True, если content — это машинный пересказ таблицы через |, а не нормальная подпись.

    Такие строки не нужно выводить рядом с таблицей: сама таблица уже содержит эти
    данные. Иначе на слайде получается дубль вида `№ | А | Б | В ...`.
    """
    raw = str(text or '').strip()
    if not raw or not rows:
        return False
    non_empty = [str(c).strip() for r in rows for c in r if str(c).strip()]
    if not non_empty:
        return False
    low = raw.lower()
    hits = 0
    for cell in non_empty:
        c = str(cell).strip().lower()
        if len(c) <= 1:
            # Однобуквенные заголовки вроде А/Б/В сами по себе не показатель.
            continue
        if c in low:
            hits += 1
    meaningful = max(1, len([c for c in non_empty if len(c) > 1]))
    pipe_like = raw.count('|') >= max(2, min(8, len(non_empty) // 2))
    dense_hits = hits >= max(3, int(meaningful * 0.45))
    return bool(pipe_like and dense_hits)


def _clean_table_context_text(text: str, rows: List[List[str]]) -> str:
    txt = str(text or '').strip()
    if _text_looks_like_table_dump(txt, rows):
        return ''
    return txt


def _table_payload_from_info(info: Dict[str, Any]) -> Tuple[List[List[str]], str, str]:
    rows = _normalize_table_rows(info.get("table_data"))
    if rows:
        before_raw = str(info.get("table_before_text") or "").strip()
        if not before_raw:
            before_raw = str(info.get("content") or "").strip()
        after_raw = str(info.get("table_after_text") or "").strip()
        before = _clean_table_context_text(before_raw, rows)
        after = _clean_table_context_text(after_raw, rows)
        return rows, before, after
    return _extract_table_from_text(str(info.get("content") or ""))


def _table_style_from_info(info: Dict[str, Any]) -> Dict[str, Any]:
    raw = info.get("table_style_data")
    return raw if isinstance(raw, dict) else {}


def _table_font_size(rows: List[List[str]], box_w: int, box_h: int) -> int:
    row_count = max(1, len(rows))
    col_count = max(1, max((len(r) for r in rows), default=1))
    max_chars = max((len(str(c)) for r in rows for c in r), default=1)
    size = 24 if row_count <= 5 and col_count <= 4 and max_chars <= 24 else 20
    if row_count >= 10 or col_count >= 6 or max_chars >= 45:
        size = 20
    return max(20, min(24, size))


def _hex_to_rgb_tuple(value: Any, default: Tuple[int, int, int] = (255, 255, 255)) -> Tuple[int, int, int]:
    raw = str(value or '').strip().replace('#', '')
    if re.fullmatch(r'[0-9A-Fa-f]{6}', raw):
        return (int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16))
    return default


def _resolve_font_path(font_name: str = '', bold: bool = False, italic: bool = False) -> str:
    candidates: List[str] = []
    family = (font_name or '').strip()
    if os.name == 'nt':
        win_dir = os.environ.get('WINDIR', r'C:\Windows')
        font_dir = os.path.join(win_dir, 'Fonts')
        if os.path.isdir(font_dir):
            if family:
                stem = re.sub(r'[^a-z0-9]', '', family.lower())
                for fn in os.listdir(font_dir):
                    cleaned = re.sub(r'[^a-z0-9]', '', fn.lower())
                    if stem and stem in cleaned:
                        candidates.append(os.path.join(font_dir, fn))
            for name in [
                'timesbi.ttf' if (bold and italic) else '',
                'timesbd.ttf' if bold else '',
                'timesi.ttf' if italic else '',
                'times.ttf',
                'arialbi.ttf' if (bold and italic) else '',
                'arialbd.ttf' if bold else '',
                'ariali.ttf' if italic else '',
                'arial.ttf',
            ]:
                if name:
                    candidates.append(os.path.join(font_dir, name))
    candidates.extend([
        '/usr/share/fonts/truetype/msttcorefonts/Times_New_Roman.ttf',
        '/usr/share/fonts/truetype/msttcorefonts/Arial.ttf',
        '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf' if bold else '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf',
        '/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf' if bold else '/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf',
    ])
    for path in candidates:
        if path and os.path.exists(path):
            return path
    return ''


def _load_pil_font(font_name: str, size_pt: int, *, bold: bool = False, italic: bool = False) -> Any:
    if ImageFont is None:
        return None
    try:
        font_path = _resolve_font_path(font_name, bold=bold, italic=italic)
        if font_path:
            return ImageFont.truetype(font_path, max(8, int(size_pt)))
    except Exception:
        pass
    try:
        return ImageFont.load_default()
    except Exception:
        return None


def _measure_text(draw: Any, text: str, font: Any) -> Tuple[int, int]:
    try:
        bbox = draw.multiline_textbbox((0, 0), text or ' ', font=font, spacing=4)
        return max(1, bbox[2] - bbox[0]), max(1, bbox[3] - bbox[1])
    except Exception:
        try:
            return draw.multiline_textsize(text or ' ', font=font, spacing=4)
        except Exception:
            return (10, 10)


def _wrap_text_for_width(draw: Any, text: str, font: Any, max_width: int) -> str:
    src = str(text or '').replace("\r", "\n")
    paras = src.split("\n") if src else [""]
    out_lines: List[str] = []
    for para in paras:
        words = para.split()
        if not words:
            out_lines.append("")
            continue
        cur = words[0]
        for w in words[1:]:
            cand = f"{cur} {w}".strip()
            if _measure_text(draw, cand, font)[0] <= max_width:
                cur = cand
            else:
                out_lines.append(cur)
                cur = w
        out_lines.append(cur)
    return "\n".join(out_lines).strip()


def _safe_float_list(val: Any) -> List[float]:
    out: List[float] = []
    if not isinstance(val, list):
        return out
    for x in val:
        try:
            out.append(float(x))
        except Exception:
            out.append(0.0)
    return out


def _table_natural_sizes_from_style(style_data: Optional[Dict[str, Any]], row_count: int, col_count: int) -> Tuple[List[float], List[float]]:
    style_data = style_data or {}
    raw_widths = _safe_float_list(style_data.get('col_widths'))
    raw_heights = _safe_float_list(style_data.get('row_heights_pt'))
    widths_pt: List[float] = []
    for i in range(col_count):
        if i < len(raw_widths) and raw_widths[i] > 0:
            widths_pt.append(max(18.0, raw_widths[i] / 12700.0))
        else:
            widths_pt.append(0.0)
    heights_pt: List[float] = []
    for i in range(row_count):
        if i < len(raw_heights) and raw_heights[i] > 0:
            heights_pt.append(max(12.0, raw_heights[i]))
        else:
            heights_pt.append(0.0)
    return widths_pt, heights_pt


def _table_palette_from_style(rows: List[List[str]], style_data: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    style_data = style_data or {}
    cell_styles = style_data.get('cell_styles') if isinstance(style_data.get('cell_styles'), list) else []
    header_bg = ''
    body_bg = ''
    header_font = ''
    body_font = ''
    border_color = ''
    for r, row in enumerate(cell_styles):
        if not isinstance(row, list):
            continue
        for cell in row:
            if not isinstance(cell, dict):
                continue
            if not header_bg and r == 0 and cell.get('bg'):
                header_bg = str(cell.get('bg'))
            if not body_bg and r > 0 and cell.get('bg'):
                body_bg = str(cell.get('bg'))
            if not header_font and r == 0 and cell.get('font_color'):
                header_font = str(cell.get('font_color'))
            if not body_font and r > 0 and cell.get('font_color'):
                body_font = str(cell.get('font_color'))
            b = cell.get('borders') if isinstance(cell.get('borders'), dict) else {}
            for side in ('left', 'top', 'right', 'bottom'):
                side_obj = b.get(side) if isinstance(b.get(side), dict) else {}
                if side_obj.get('color'):
                    border_color = str(side_obj.get('color'))
                    break
            if border_color:
                break
        if border_color and header_bg and body_bg:
            break
    return {
        'header_bg': header_bg,
        'body_bg': body_bg,
        'header_font': header_font,
        'body_font': body_font,
        'border_color': border_color,
    }


def _table_image_spec(rows: List[List[str]], style_data: Optional[Dict[str, Any]], target_width_px: int = 1800) -> Tuple[List[int], List[int], List[List[Dict[str, Any]]], int]:
    rows = _normalize_table_rows(rows)
    row_count = len(rows)
    col_count = max((len(r) for r in rows), default=1)
    style_data = style_data or {}
    cell_styles = style_data.get('cell_styles') if isinstance(style_data.get('cell_styles'), list) else []
    while len(cell_styles) < row_count:
        cell_styles.append([{} for _ in range(col_count)])
    norm_styles: List[List[Dict[str, Any]]] = []
    for r in range(row_count):
        row_styles = cell_styles[r] if r < len(cell_styles) and isinstance(cell_styles[r], list) else []
        norm_row: List[Dict[str, Any]] = []
        for c in range(col_count):
            style_cell = row_styles[c] if c < len(row_styles) and isinstance(row_styles[c], dict) else {}
            norm_row.append(style_cell)
        norm_styles.append(norm_row)

    raw_widths = style_data.get('col_widths') if isinstance(style_data.get('col_widths'), list) else []
    width_weights: List[float] = []
    for c in range(col_count):
        if c < len(raw_widths):
            try:
                width_weights.append(max(1.0, float(raw_widths[c])))
                continue
            except Exception:
                pass
        max_len = max(len((rows[r][c] if c < len(rows[r]) else '').strip()) for r in range(row_count))
        width_weights.append(max(1.0, min(6.0, 0.9 + max_len / 16.0)))
    total = sum(width_weights) or float(col_count)
    col_widths_px = [max(120, int(round(target_width_px * (w / total)))) for w in width_weights]

    margin_x = 12
    margin_y = 8
    probe_im = Image.new('RGB', (10, 10), 'white') if Image is not None else None
    probe_draw = ImageDraw.Draw(probe_im) if probe_im is not None and ImageDraw is not None else None
    row_heights_px: List[int] = []
    default_font_size = _table_font_size(rows, 11000000, 5000000)
    for r in range(row_count):
        max_h = 26
        for c in range(col_count):
            txt = rows[r][c] if c < len(rows[r]) else ''
            cstyle = norm_styles[r][c]
            size_pt = int(round(float(cstyle.get('font_size_pt') or default_font_size)))
            size_pt = max(20, min(24, size_pt))
            font = _load_pil_font(str(cstyle.get('font_name') or ''), size_pt, bold=bool(cstyle.get('bold')), italic=bool(cstyle.get('italic')))
            wrapped = _wrap_text_for_width(probe_draw, txt, font, max(40, col_widths_px[c] - margin_x * 2)) if probe_draw is not None else txt
            _, th = _measure_text(probe_draw, wrapped, font) if probe_draw is not None else (col_widths_px[c], size_pt + 8)
            max_h = max(max_h, th + margin_y * 2)
        row_heights_px.append(max_h)

    # В PPTX таблица вставляется как картинка с сохранением пропорций. Если не
    # учитывать высоту доступной области, широкая таблица получается микроскопически
    # низкой. Поэтому по запросу renderer-а мягко увеличиваем высоту строк, а не
    # растягиваем саму картинку с искажением.
    try:
        target_h = int(float(style_data.get('_target_height_px') or 0))
    except Exception:
        target_h = 0
    if target_h > 0 and row_count > 0:
        current_h = sum(row_heights_px) + 2
        if current_h < target_h:
            extra = target_h - current_h
            add_each = int(math.ceil(extra / float(row_count)))
            row_heights_px = [h + add_each for h in row_heights_px]

    return col_widths_px, row_heights_px, norm_styles, default_font_size


def _render_table_bitmap(rows: List[List[str]], style_data: Optional[Dict[str, Any]] = None) -> Optional[str]:
    if Image is None or ImageDraw is None or ImageFont is None:
        return None
    rows = _normalize_table_rows(rows)
    if not rows:
        return None
    target_width_px = int((style_data or {}).get('_target_width_px') or 1800)
    col_widths_px, row_heights_px, cell_styles, default_font_size = _table_image_spec(rows, style_data or {}, target_width_px=target_width_px)
    width_px = sum(col_widths_px) + 2
    height_px = sum(row_heights_px) + 2
    img = Image.new('RGB', (max(10, width_px), max(10, height_px)), (255, 255, 255))
    draw = ImageDraw.Draw(img)
    y = 1
    for r, row_h in enumerate(row_heights_px):
        x = 1
        for c, col_w in enumerate(col_widths_px):
            txt = rows[r][c] if c < len(rows[r]) else ''
            cstyle = cell_styles[r][c] if r < len(cell_styles) and c < len(cell_styles[r]) else {}
            palette = _table_palette_from_style(rows, style_data)
            default_header_bg = _hex_to_rgb_tuple(palette.get('header_bg'), (217, 234, 247))
            default_body_bg = _hex_to_rgb_tuple(palette.get('body_bg'), (255, 255, 255))
            bg = _hex_to_rgb_tuple(cstyle.get('bg'), default_header_bg if r == 0 else default_body_bg)
            draw.rectangle([x, y, x + col_w, y + row_h], fill=bg)
            borders = cstyle.get('borders') if isinstance(cstyle.get('borders'), dict) else {}
            border_probe = (borders.get('left') or borders.get('top') or borders.get('right') or borders.get('bottom') or {}) if borders else {}
            border_color = _hex_to_rgb_tuple(border_probe.get('color') or palette.get('border_color'), (153, 153, 153))
            border_width = int(round(float(border_probe.get('width_pt') or 1.0)))
            border_width = max(1, min(4, border_width))
            draw.rectangle([x, y, x + col_w, y + row_h], outline=border_color, width=border_width)

            size_pt = int(round(float(cstyle.get('font_size_pt') or default_font_size)))
            size_pt = max(20, min(24, size_pt))
            font = _load_pil_font(str(cstyle.get('font_name') or ''), size_pt, bold=bool(cstyle.get('bold') if 'bold' in cstyle else (r == 0)), italic=bool(cstyle.get('italic')))
            wrapped = _wrap_text_for_width(draw, txt, font, max(40, col_w - 24))
            tw, th = _measure_text(draw, wrapped, font)
            align = str(cstyle.get('align') or ('center' if r == 0 else 'left')).lower()
            valign = str(cstyle.get('valign') or 'middle').lower()
            tx = x + 12
            if align == 'center':
                tx = x + max(6, (col_w - tw) // 2)
            elif align == 'right':
                tx = x + max(6, col_w - tw - 12)
            ty = y + 8
            if valign == 'middle':
                ty = y + max(4, (row_h - th) // 2)
            elif valign == 'bottom':
                ty = y + max(4, row_h - th - 8)
            fill = _hex_to_rgb_tuple(cstyle.get('font_color'), _hex_to_rgb_tuple(palette.get('header_font' if r == 0 else 'body_font'), (0, 0, 0)))
            draw.multiline_text((tx, ty), wrapped, font=font, fill=fill, spacing=4, align='left')
            x += col_w
        y += row_h
    fd, path = tempfile.mkstemp(prefix='prezai_table_', suffix='.png')
    os.close(fd)
    img.save(path)
    return path


def _get_norm_cell_styles(rows: List[List[str]], style_data: Optional[Dict[str, Any]]) -> List[List[Dict[str, Any]]]:
    rows = _normalize_table_rows(rows)
    row_count = len(rows)
    col_count = max((len(r) for r in rows), default=1)
    raw = (style_data or {}).get('cell_styles') if isinstance((style_data or {}).get('cell_styles'), list) else []
    out: List[List[Dict[str, Any]]] = []
    for r in range(row_count):
        src_row = raw[r] if r < len(raw) and isinstance(raw[r], list) else []
        dst_row: List[Dict[str, Any]] = []
        for c in range(col_count):
            dst_row.append(src_row[c] if c < len(src_row) and isinstance(src_row[c], dict) else {})
        out.append(dst_row)
    return out


def _apply_cell_border(cell: Any, color: str = '999999', width_pt: float = 0.75) -> None:
    """Best-effort borders для настоящей PowerPoint-таблицы."""
    try:
        tcPr = cell._tc.get_or_add_tcPr()
        for side in ('lnL', 'lnR', 'lnT', 'lnB'):
            for old in list(tcPr.findall(qn(f'a:{side}'))):
                tcPr.remove(old)
            ln = OxmlElement(f'a:{side}')
            ln.set('w', str(int(max(0.25, float(width_pt or 0.75)) * 12700)))
            solid = OxmlElement('a:solidFill')
            srgb = OxmlElement('a:srgbClr')
            srgb.set('val', str(color or '999999').replace('#', '')[:6])
            solid.append(srgb)
            ln.append(solid)
            ln.append(OxmlElement('a:prstDash'))
            ln[-1].set('val', 'solid')
            tcPr.append(ln)
    except Exception:
        pass


def _native_table_col_weights(rows: List[List[str]], style_data: Optional[Dict[str, Any]], col_count: int) -> List[float]:
    raw_widths = _safe_float_list((style_data or {}).get('col_widths'))
    weights: List[float] = []
    for c in range(col_count):
        if c < len(raw_widths) and raw_widths[c] > 0:
            weights.append(max(1.0, raw_widths[c]))
            continue
        max_len = max(len((rows[r][c] if c < len(rows[r]) else '').strip()) for r in range(len(rows)))
        weights.append(max(1.0, min(6.0, 0.9 + max_len / 16.0)))
    return weights or [1.0 for _ in range(col_count)]


def _render_native_table(slide: Any, rows: List[List[str]], left: int, top: int, width: int, height: int, *, explicit_font: Optional[str] = None, style: Optional[Dict[str, Any]] = None, style_data: Optional[Dict[str, Any]] = None) -> Any:
    """Вставляет таблицу как настоящую PPTX-таблицу, а не как PNG.

    PNG можно вернуть переменной PREZAI_TABLE_RENDER_MODE=bitmap, но по умолчанию
    таблица остаётся редактируемой: текст, заливки, выравнивание и примерные
    пропорции сохраняются средствами PowerPoint.
    """
    rows = _normalize_table_rows(rows)
    if not rows:
        return None
    if (os.getenv('PREZAI_TABLE_RENDER_MODE', 'native') or 'native').strip().lower() in {'bitmap', 'png', 'image'}:
        target_px = max(900, min(2600, int(round(width / 9525.0 * 150.0))))
        target_h_px = max(280, min(900, int(round(height / 9525.0 * 150.0))))
        local_style_data = dict(style_data or {})
        local_style_data['_target_width_px'] = target_px
        local_style_data['_target_height_px'] = target_h_px
        table_img = _render_table_bitmap(rows, style_data=local_style_data)
        if table_img and os.path.exists(table_img):
            return _add_picture_contained(slide, table_img, left, top, width, height)
        return None

    row_count = len(rows)
    col_count = max((len(r) for r in rows), default=1)
    for r in range(row_count):
        while len(rows[r]) < col_count:
            rows[r].append('')
    cell_styles = _get_norm_cell_styles(rows, style_data)
    shape = slide.shapes.add_table(row_count, col_count, left, top, width, height)
    table = shape.table

    weights = _native_table_col_weights(rows, style_data, col_count)
    total_w = sum(weights) or float(col_count)
    assigned = 0
    for c, wt in enumerate(weights):
        cw = int(round(width * (wt / total_w))) if c < col_count - 1 else max(1, width - assigned)
        assigned += cw
        try:
            table.columns[c].width = cw
        except Exception:
            pass

    raw_h = _safe_float_list((style_data or {}).get('row_heights_pt'))
    h_weights: List[float] = []
    for r in range(row_count):
        if r < len(raw_h) and raw_h[r] > 0:
            h_weights.append(max(8.0, raw_h[r]))
        else:
            # Более высокие строки для длинного текста.
            max_len = max(len(str(rows[r][c])) for c in range(col_count))
            h_weights.append(max(1.0, 1.0 + max_len / 42.0))
    total_h = sum(h_weights) or float(row_count)
    assigned_h = 0
    for r, wt in enumerate(h_weights):
        rh = int(round(height * (wt / total_h))) if r < row_count - 1 else max(1, height - assigned_h)
        assigned_h += rh
        try:
            table.rows[r].height = rh
        except Exception:
            pass

    default_size = _table_font_size(rows, width, height)
    fallback_font = _font_name(explicit_font) or (style or {}).get('font_name') or 'Calibri'
    palette = _table_palette_from_style(rows, style_data)
    default_header_bg = _hex_to_rgb_tuple(palette.get('header_bg'), (217, 234, 247))
    default_body_bg = _hex_to_rgb_tuple(palette.get('body_bg'), (255, 255, 255))
    default_border = str(palette.get('border_color') or '999999').replace('#', '')[:6]

    for r in range(row_count):
        for c in range(col_count):
            cell = table.cell(r, c)
            cstyle = cell_styles[r][c] if r < len(cell_styles) and c < len(cell_styles[r]) else {}
            txt = rows[r][c] if c < len(rows[r]) else ''
            try:
                cell.margin_left = int(width * 0.006)
                cell.margin_right = int(width * 0.006)
                cell.margin_top = int(height * 0.004)
                cell.margin_bottom = int(height * 0.004)
            except Exception:
                pass
            try:
                bg = _hex_to_rgb_tuple(cstyle.get('bg'), default_header_bg if r == 0 else default_body_bg)
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(*bg)
            except Exception:
                pass
            try:
                tf = cell.text_frame
                tf.clear()
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = ''
                run = p.add_run()
                run.text = str(txt or '')
                f = run.font
                f.name = str(cstyle.get('font_name') or fallback_font or 'Calibri')
                src_size = cstyle.get('font_size_pt')
                try:
                    src_size_i = int(round(float(src_size))) if src_size else default_size
                except Exception:
                    src_size_i = default_size
                # DOCX может принести 10 pt; для презентации держим 20–24 pt.
                size_pt = max(20, min(24, max(src_size_i, default_size)))
                f.size = Pt(size_pt)
                f.bold = bool(cstyle.get('bold') if 'bold' in cstyle else (r == 0))
                try:
                    fc = _hex_to_rgb_tuple(cstyle.get('font_color'), _hex_to_rgb_tuple(palette.get('header_font' if r == 0 else 'body_font'), (0, 0, 0)))
                    f.color.rgb = RGBColor(*fc)
                except Exception:
                    pass
                align = str(cstyle.get('align') or ('center' if r == 0 else 'center')).lower()
                p.alignment = PP_ALIGN.CENTER if align == 'center' else (PP_ALIGN.RIGHT if align == 'right' else PP_ALIGN.LEFT)
                valign = str(cstyle.get('valign') or 'middle').lower()
                cell.vertical_anchor = MSO_VERTICAL_ANCHOR.BOTTOM if valign == 'bottom' else (MSO_VERTICAL_ANCHOR.TOP if valign == 'top' else MSO_VERTICAL_ANCHOR.MIDDLE)
            except Exception:
                try:
                    cell.text = str(txt or '')
                except Exception:
                    pass
            borders = cstyle.get('borders') if isinstance(cstyle.get('borders'), dict) else {}
            border_probe = (borders.get('left') or borders.get('top') or borders.get('right') or borders.get('bottom') or {}) if borders else {}
            _apply_cell_border(cell, str(border_probe.get('color') or default_border), float(border_probe.get('width_pt') or 0.75))
    return shape



def _render_table_slide(slide: Any, sw: int, sh: int, title: str, rows: List[List[str]], intro: str, outro: str, *, explicit_font: Optional[str] = None, style: Optional[Dict[str, Any]] = None, style_data: Optional[Dict[str, Any]] = None) -> None:
    pad_x = int(sw * 0.06)
    _textbox(slide, pad_x, int(sh * 0.06), int(sw * 0.88), int(sh * 0.10), title, size_pt=34, bold=True, explicit_font=explicit_font, style=style)

    intro = _norm(intro)
    outro = _norm(outro)
    text_parts = [x for x in [intro, outro] if x]
    intro_block = "\n\n".join(text_parts).strip()
    intro_h = int(sh * 0.12) if intro_block else 0
    if intro_block:
        _textbox(slide, pad_x, int(sh * 0.18), int(sw * 0.88), intro_h, intro_block, size_pt=20, explicit_font=explicit_font, style=style)
    table_top = int(sh * 0.18) + intro_h + (int(sh * 0.02) if intro_block else 0)
    table_h = int(sh * 0.78) - intro_h
    _render_native_table(slide, rows, pad_x, table_top, int(sw * 0.88), table_h, explicit_font=explicit_font, style=style, style_data=style_data)


def _overlay_text_is_locked_decor(sh: Any, txt: str) -> bool:
    # Пользователь просил не оставлять служебные подписи вида 01/02/03, A/B/C,
    # Проблема/Решение и т.п. на итоговых слайдах.
    # Поэтому все текстовые декоративные элементы теперь очищаются так же, как и обычный текст.
    return False


def _clear_text_shapes_for_overlay(slide: Any, keep_title: bool = False) -> None:
    title_kept = False
    for sh in list(getattr(slide, 'shapes', [])):
        if not getattr(sh, 'has_text_frame', False):
            continue
        try:
            txt = (sh.text_frame.text or '').strip()
        except Exception:
            txt = ''
        try:
            if keep_title and not title_kept and getattr(sh, 'is_placeholder', False) and int(sh.placeholder_format.type) in (1,3):
                title_kept = True
                continue
        except Exception:
            pass
        if _overlay_text_is_locked_decor(sh, txt):
            continue
        try:
            sh.text_frame.clear()
            sh.text_frame.text = ''
        except Exception:
            try:
                sh.text = ''
            except Exception:
                pass


def _chunk(lines: Sequence[str], n: int) -> List[List[str]]:
    lines = [str(x).strip() for x in lines if str(x).strip()]
    if n <= 1:
        return [lines]
    out = [[] for _ in range(n)]
    for i, item in enumerate(lines):
        out[i % n].append(item)
    return out


def predict_gbs_layout_goodness(info: Dict[str, Any], spec: GBSLayoutSpec) -> float:
    prof = _detect_profile(info)
    title = prof["title"]
    body = prof["body"]
    body_lines = prof["lines"]
    body_len = prof["body_len"]
    count = prof["block_count"]

    score = 2.0
    if prof.get("has_table"):
        if spec.key == "title_table":
            score += 5.0 if prof.get("image_count", 0) == 0 else 2.5
        elif spec.key == "table_and_img1":
            score += 6.0 if prof.get("image_count", 0) == 1 else 2.5
        elif spec.key == "table_and_img2":
            score += 6.0 if prof.get("image_count", 0) >= 2 else 2.5
        elif spec.family == "image":
            score -= 2.0
    if spec.has_image == prof["has_image"]:
        score += 1.3
    elif spec.has_image and not prof["has_image"]:
        score -= 0.9

    if prof.get("image_count", 0) >= 2:
        if spec.image_count == prof.get("image_count", 0):
            score += 2.3
        elif spec.image_count > 0:
            score += 0.4
        else:
            score -= 1.8
    elif prof.get("image_count", 0) == 1 and spec.image_count > 1:
        score -= 1.1

    score += 2.0 - abs(spec.slots - max(1, min(4, count))) * 0.75

    # Для длинного текста без картинок/таблиц не давим всё в один body-блок.
    # Лучше выбрать 2/3/4-блочный макет и распределить текст внутри слайда.
    if not prof.get("has_image") and not prof.get("has_table"):
        target_blocks = count
        if body_len >= 1050:
            target_blocks = max(target_blocks, 4)
        elif body_len >= 760:
            target_blocks = max(target_blocks, 3)
        elif body_len >= 460:
            target_blocks = max(target_blocks, 2)
        if target_blocks >= 4:
            score += 2.8 if spec.key in {"title_four_grid", "title_timeline4"} else (-1.0 if spec.slots <= 1 else 0.2)
        elif target_blocks == 3:
            score += 2.4 if spec.key in {"title_three_cards", "title_icon_list3", "title_symbol_columns3"} else (-0.9 if spec.slots <= 1 else 0.1)
        elif target_blocks == 2:
            score += 2.1 if spec.key in {"title_two_columns", "title_story_split", "title_bullet_symbols2"} else (-0.8 if spec.slots <= 1 else 0.0)

    if prof["is_reference"]:
        score += 2.6 if spec.family == "reference" else -0.7
    if prof["is_comparison"]:
        score += 2.0 if spec.family == "comparison" else -0.3
    if prof["is_process"]:
        score += 1.7 if spec.family in {"process", "timeline"} else -0.2
    if prof["is_quote"]:
        score += 1.8 if spec.family == "accent" else -0.2
    if prof["is_bullets"]:
        score += 1.5 if spec.family in {"list", "content", "grid", "cards", "process"} else -0.4
    if prof["is_narrative"]:
        score += 1.3 if spec.family in {"content", "editorial", "accent", "image"} else -0.5

    if spec.key in {"title_body", "title_center_panel", "title_hero_band"} and body_len <= 760:
        score += 0.9
    if spec.key in {"title_two_columns", "title_story_split", "title_bullet_symbols2"} and count == 2:
        score += 1.35
    if spec.key in {"title_three_cards", "title_icon_list3", "title_symbol_columns3"} and count == 3:
        score += 1.35
    if spec.key in {"title_four_grid", "title_timeline4"} and count >= 4:
        score += 1.35
    if spec.key == "title_bibliography" and prof["is_reference"]:
        score += 2.1
    if spec.key == "title_checklist" and prof["is_bullets"] and body_len <= 650:
        score += 1.4
    if spec.key == "title_story_split" and prof["is_narrative"] and body_len >= 220:
        score += 1.0
    if spec.key == "title_two_images_down" and prof["has_image"] and prof.get("image_count", 0) == 2:
        score += 1.2
    if spec.key == "table_and_img1" and prof.get("has_table") and prof.get("image_count", 0) == 1:
        score += 2.0
    if spec.key == "table_and_img2" and prof.get("has_table") and prof.get("image_count", 0) >= 2:
        score += 2.0

    if prof["title_len"] > 95 and spec.family == "accent":
        score -= 0.9
    if body_len > 950 and spec.density == "low":
        score -= 1.3
    if body_len > 1200 and spec.family == "accent":
        score -= 1.2
    if prof["dense"] and spec.family == "image":
        score -= 0.5
    if not prof["has_image"] and spec.family == "image":
        score -= 0.8
    if prof["slide_type"] in {"bibliography", "literature"} and spec.family != "reference":
        score -= 0.5

    return score




GBS_ALWAYS_BANNED_KEYS = set()

_REFERENCE_GBS_KEYS_CACHE: Optional[set[str]] = None

def _available_reference_gbs_keys() -> set[str]:
    global _REFERENCE_GBS_KEYS_CACHE
    if _REFERENCE_GBS_KEYS_CACHE is not None:
        return _REFERENCE_GBS_KEYS_CACHE
    try:
        if get_available_gbs_reference_keys is None:
            _REFERENCE_GBS_KEYS_CACHE = set()
        else:
            _REFERENCE_GBS_KEYS_CACHE = {str(x) for x in get_available_gbs_reference_keys() if str(x)}
    except Exception:
        _REFERENCE_GBS_KEYS_CACHE = set()
    return _REFERENCE_GBS_KEYS_CACHE

def _delete_slide_obj(prs: Presentation, slide_obj: Any) -> None:
    try:
        slide_id = slide_obj.slide_id
    except Exception:
        slide_id = None
    if slide_id is None:
        return
    try:
        sldIdLst = prs.slides._sldIdLst
        for idx, sldId in enumerate(list(sldIdLst)):
            try:
                if int(sldId.id) != int(slide_id):
                    continue
                rid = sldId.rId
                prs.part.drop_rel(rid)
                del sldIdLst[idx]
                return
            except Exception:
                continue
    except Exception:
        return


def _walk_shapes(shapes: Any):
    for sh in shapes:
        yield sh
        try:
            if getattr(sh, 'shape_type', None) == MSO_SHAPE_TYPE.GROUP:
                for sub in _walk_shapes(getattr(sh, 'shapes', []) or []):
                    yield sub
        except Exception:
            continue

_GBS_LABEL_RE = re.compile(r"^\s*\d+\s*\.?\s*[A-Za-z0-9_ ]+\s*$")
_SYMBOL_ONLY_RE = re.compile(r"^[✓✦▣◆●▲—–-]$|^[A-ZА-ЯЁ]$", re.I)

def _reference_text_shapes(slide: Any) -> List[Any]:
    out: List[Any] = []
    for sh in _walk_shapes(getattr(slide, 'shapes', []) or []):
        if not getattr(sh, 'has_text_frame', False):
            continue
        out.append(sh)
    return out

def _reference_title_shape(slide: Any) -> Optional[Any]:
    shapes = _reference_text_shapes(slide)
    if not shapes:
        return None
    labeled = []
    for sh in shapes:
        try:
            txt = (sh.text_frame.text or '').strip()
        except Exception:
            txt = ''
        if _GBS_LABEL_RE.match(txt or ''):
            labeled.append(sh)
    if labeled:
        labeled.sort(key=lambda s: (int(getattr(s, 'top', 0) or 0), -int(getattr(s, 'width', 0) or 0)))
        return labeled[0]
    shapes.sort(key=lambda s: (int(getattr(s, 'top', 0) or 0), -int(getattr(s, 'width', 0) or 0)))
    return shapes[0]

def _is_reference_symbol_box(sh: Any) -> bool:
    try:
        txt = (sh.text_frame.text or '').strip()
    except Exception:
        txt = ''
    try:
        w = int(getattr(sh, 'width', 0) or 0)
        h = int(getattr(sh, 'height', 0) or 0)
    except Exception:
        w = h = 0
    if _SYMBOL_ONLY_RE.fullmatch(txt or '') and w <= 1_400_000 and h <= 900_000:
        return True
    return False

def _is_visual_text_background_shape(sh: Any) -> bool:
    """GBS-фон за текстом: оставляем как визуал, но не считаем текстовым слотом."""
    try:
        txt = (sh.text_frame.text or '').strip() if getattr(sh, 'has_text_frame', False) else ''
    except Exception:
        txt = ''
    name = str(getattr(sh, 'name', '') or '').lower()
    try:
        w = int(getattr(sh, 'width', 0) or 0)
        h = int(getattr(sh, 'height', 0) or 0)
    except Exception:
        w = h = 0
    # В образце такие фигуры называются «Блок-схема: альтернативный процесс ...»
    # и имеют пустой текст. В них нельзя записывать содержимое слайда.
    if not txt and ('блок-схема' in name or 'flowchart' in name):
        return True
    if not txt and w > 2_000_000 and h > 1_200_000 and not str(getattr(sh, 'name', '') or '').lower().startswith('text'):
        return True
    return False


def _reference_body_shapes(slide: Any, title_shape: Optional[Any]) -> List[Any]:
    shapes: List[Any] = []
    fallback_empty: List[Any] = []
    title_el_id = None
    try:
        title_el_id = id(title_shape._element) if title_shape is not None else None
    except Exception:
        title_el_id = None
    for sh in _reference_text_shapes(slide):
        try:
            if title_el_id is not None and id(sh._element) == title_el_id:
                continue
        except Exception:
            pass
        try:
            txt = (sh.text_frame.text or '').strip()
        except Exception:
            txt = ''
        if _is_reference_symbol_box(sh) or _is_reference_image_label_text(txt):
            continue
        if _is_visual_text_background_shape(sh):
            continue
        # Основной путь: берём реальные текстовые поля из образца (обычно Text 1, Text 2 ...).
        # Пустые декоративные auto-shape не заполняем, иначе текст оказывается прямо на серой подложке.
        if txt or str(getattr(sh, 'name', '') or '').lower().startswith('text') or getattr(sh, 'is_placeholder', False):
            shapes.append(sh)
        else:
            fallback_empty.append(sh)
    if not shapes:
        shapes = fallback_empty
    shapes.sort(key=lambda s: (int(getattr(s, 'top', 0) or 0), int(getattr(s, 'left', 0) or 0), -int(getattr(s, 'width', 0) or 0)))
    return shapes

def _reference_picture_shapes(slide: Any) -> List[Any]:
    pics = [sh for sh in list(getattr(slide, 'shapes', []) or []) if getattr(sh, 'shape_type', None) == MSO_SHAPE_TYPE.PICTURE]
    pics.sort(key=lambda s: (int(getattr(s, 'top', 0) or 0), int(getattr(s, 'left', 0) or 0)))
    return pics
 

def _is_reference_image_label_text(txt: str) -> bool:
    return bool(re.fullmatch(r"\s*(img|image)(\s*[\-_]?\s*\d+)?\s*", (txt or '').strip(), re.I))


def _reference_image_label_shapes(slide: Any) -> List[Any]:
    out: List[Any] = []
    for sh in _walk_shapes(getattr(slide, 'shapes', []) or []):
        if not getattr(sh, 'has_text_frame', False):
            continue
        try:
            txt = (sh.text_frame.text or '').strip()
        except Exception:
            txt = ''
        if _is_reference_image_label_text(txt):
            out.append(sh)
    out.sort(key=lambda s: (int(getattr(s, 'top', 0) or 0), int(getattr(s, 'left', 0) or 0)))
    return out


def _shape_bbox(shape: Any) -> Tuple[int, int, int, int]:
    return (
        int(getattr(shape, 'left', 0) or 0),
        int(getattr(shape, 'top', 0) or 0),
        int(getattr(shape, 'width', 0) or 0),
        int(getattr(shape, 'height', 0) or 0),
    )


def _shape_text_any(shape: Any) -> str:
    """Возвращает текст shape даже для freeform/group-like фигур, где has_text_frame может быть False."""
    try:
        if getattr(shape, 'has_text_frame', False):
            return str(shape.text_frame.text or '').strip()
    except Exception:
        pass
    try:
        return str(getattr(shape, 'text', '') or '').strip()
    except Exception:
        return ''


def _bbox_center(b: Tuple[int, int, int, int]) -> Tuple[int, int]:
    l, t, w, h = b
    return l + max(1, w) // 2, t + max(1, h) // 2


def _bbox_contains_point(b: Tuple[int, int, int, int], x: int, y: int) -> bool:
    l, t, w, h = b
    return l <= x <= l + w and t <= y <= t + h


def _bbox_intersection_area(a: Tuple[int, int, int, int], b: Tuple[int, int, int, int]) -> int:
    ax1, ay1, aw, ah = a
    bx1, by1, bw, bh = b
    ax2, ay2 = ax1 + aw, ay1 + ah
    bx2, by2 = bx1 + bw, by1 + bh
    ix = max(0, min(ax2, bx2) - max(ax1, bx1))
    iy = max(0, min(ay2, by2) - max(ay1, by1))
    return int(ix * iy)


def _bbox_union(boxes: Sequence[Tuple[int, int, int, int]]) -> Tuple[int, int, int, int]:
    valid = [b for b in boxes if b[2] > 0 and b[3] > 0]
    if not valid:
        return (0, 0, 0, 0)
    left = min(b[0] for b in valid)
    top = min(b[1] for b in valid)
    right = max(b[0] + b[2] for b in valid)
    bottom = max(b[1] + b[3] for b in valid)
    return left, top, max(1, right - left), max(1, bottom - top)


def _reference_image_slot_specs(slide: Any) -> List[Dict[str, Any]]:
    """Находит слоты картинок в reference-GBS и связывает их с сервисными shape.

    В утверждённом каталоге многие image-макеты заданы как композиция из нескольких
    пустых автофигур плюс маленькая текстовая подпись `img` / `img 1` / `img 2`.
    В финальном слайде эта сервисная конструкция не должна оставаться видимой.

    Поэтому для каждой метки:
    - собираем все пустые фигуры, которые содержат метку или пересекаются с ней;
    - строим единый bbox по найденным фигурам;
    - запоминаем все фигуры, которые нужно удалить перед вставкой картинки.
    """
    labels = _reference_image_label_shapes(slide)
    out: List[Dict[str, Any]] = []
    used_boxes: set[Tuple[int, int, int, int]] = set()
    used_shape_ids: set[int] = set()
    shapes = list(getattr(slide, 'shapes', []) or [])
    for lbl in labels:
        lb = _shape_bbox(lbl)
        cx, cy = _bbox_center(lb)
        label_area = max(1, lb[2] * lb[3])
        cluster: List[Any] = []
        fallback: List[Tuple[int, int, Any]] = []
        for sh in shapes:
            if sh is lbl:
                continue
            try:
                sid = id(getattr(sh, '_element', sh))
            except Exception:
                sid = id(sh)
            if sid in used_shape_ids:
                continue
            bb = _shape_bbox(sh)
            if bb[2] <= 0 or bb[3] <= 0:
                continue
            intersects = _bbox_contains_point(bb, cx, cy) or _bbox_intersection_area(bb, lb) > 0
            if not intersects:
                continue
            try:
                has_tf = getattr(sh, 'has_text_frame', False)
                txt = (sh.text_frame.text or '').strip() if has_tf else ''
            except Exception:
                txt = ''
            area = max(1, bb[2] * bb[3])
            overlap = _bbox_intersection_area(bb, lb)
            if txt:
                continue
            if area >= label_area * 2:
                cluster.append(sh)
            else:
                fallback.append((area, overlap, sh))
        if cluster:
            box = _bbox_union([_shape_bbox(x) for x in cluster])
            removable = list(cluster) + [lbl]
        elif fallback:
            chosen = min(fallback, key=lambda c: (c[0], -c[1]))[2]
            box = _shape_bbox(chosen)
            removable = [chosen, lbl]
        else:
            box = lb
            removable = [lbl]
        if box in used_boxes:
            continue
        used_boxes.add(box)
        for sh in removable:
            try:
                used_shape_ids.add(id(getattr(sh, '_element', sh)))
            except Exception:
                used_shape_ids.add(id(sh))
        out.append({'box': box, 'remove_shapes': removable})
    out.sort(key=lambda item: (item['box'][1], item['box'][0]))
    return out


def _reference_image_slot_boxes(slide: Any) -> List[Tuple[int, int, int, int]]:
    return [tuple(item.get('box') or (0, 0, 0, 0)) for item in _reference_image_slot_specs(slide)]


def _reference_slide_size(slide: Any) -> Tuple[int, int]:
    try:
        prs0 = slide.part.package.presentation_part.presentation
        return int(prs0.slide_width), int(prs0.slide_height)
    except Exception:
        return int(13.333 * 914400), int(7.5 * 914400)


def _expand_box_within(box: Tuple[int, int, int, int], target_area: int, bounds: Tuple[int, int, int, int]) -> Tuple[int, int, int, int]:
    l, t, w, h = [int(x) for x in box]
    bl, bt, bw, bh = [int(x) for x in bounds]
    w = max(1, w); h = max(1, h)
    cur_area = max(1, w * h)
    if cur_area >= target_area:
        return (l, t, w, h)
    ratio = float(w) / float(max(1, h))
    scale = (float(target_area) / float(cur_area)) ** 0.5
    new_w = max(w, int(round(w * scale)))
    new_h = max(h, int(round(new_w / max(0.05, ratio))))
    if new_h * new_w < target_area:
        new_h = max(new_h, int(round(target_area / max(1, new_w))))
    new_w = min(new_w, bw)
    new_h = min(new_h, bh)
    cx = l + w // 2
    cy = t + h // 2
    nl = max(bl, min(cx - new_w // 2, bl + bw - new_w))
    nt = max(bt, min(cy - new_h // 2, bt + bh - new_h))
    return (int(nl), int(nt), int(new_w), int(new_h))


def _normalize_reference_image_box(slide: Any, box: Tuple[int, int, int, int], slot_count: int) -> Tuple[int, int, int, int]:
    sw, sh = _reference_slide_size(slide)
    # Пользователь попросил сделать изображение заметно крупнее: примерно 15-25% от площади слайда.
    desired_frac = 0.25 if slot_count <= 1 else (0.18 if slot_count == 2 else 0.15)
    target_area = int(sw * sh * desired_frac)
    bounds = (int(sw * 0.05), int(sh * 0.17), int(sw * 0.90), int(sh * 0.74))
    return _expand_box_within(box, target_area, bounds)


def _remove_reference_image_artifacts(slide: Any, box: Tuple[int, int, int, int], extras: Optional[Sequence[Any]] = None) -> None:
    extras = list(extras or [])
    for shx in extras:
        _remove_shape_from_slide(shx)
    target_area = max(1, int(box[2]) * int(box[3]))
    for sh in list(getattr(slide, 'shapes', []) or []):
        if any(sh is ex for ex in extras):
            continue
        try:
            st = getattr(sh, 'shape_type', None)
        except Exception:
            st = None
        if st == MSO_SHAPE_TYPE.PICTURE:
            continue
        bb = _shape_bbox(sh)
        if bb[2] <= 0 or bb[3] <= 0:
            continue
        inter = _bbox_intersection_area(bb, box)
        if inter <= 0:
            continue
        overlap = float(inter) / float(max(1, min(bb[2] * bb[3], target_area)))
        remove = False
        try:
            has_tf = getattr(sh, 'has_text_frame', False)
            txt = (sh.text_frame.text or '').strip() if has_tf else ''
        except Exception:
            has_tf = False
            txt = ''
        if txt and _is_reference_image_label_text(txt):
            remove = True
        elif not has_tf and overlap >= 0.55:
            remove = True
        elif has_tf and not txt and overlap >= 0.75:
            remove = True
        if remove:
            _remove_shape_from_slide(sh)


def _clear_shape_text(shape: Any) -> None:
    try:
        if getattr(shape, 'has_text_frame', False):
            shape.text_frame.clear()
            shape.text_frame.text = ''
            return
    except Exception:
        pass
    try:
        shape.text = ''
    except Exception:
        pass


def _place_images_in_region(slide: Any, image_paths: Sequence[str], left: int, top: int, width: int, height: int) -> None:
    imgs = [str(x) for x in image_paths if str(x).strip()]
    if not imgs or width <= 0 or height <= 0:
        return
    count = len(imgs)
    boxes: List[Tuple[int, int, int, int]] = []
    if count == 1:
        boxes = [(left, top, width, height)]
    elif count == 2:
        if width >= height * 0.95:
            gap = int(width * 0.06)
            w = max(1, (width - gap) // 2)
            boxes = [(left, top, w, height), (left + w + gap, top, width - w - gap, height)]
        else:
            gap = int(height * 0.06)
            h = max(1, (height - gap) // 2)
            boxes = [(left, top, width, h), (left, top + h + gap, width, height - h - gap)]
    else:
        gap = int(height * 0.05)
        h = max(1, (height - 2 * gap) // 3)
        cur = top
        for _ in range(3):
            boxes.append((left, cur, width, h))
            cur += h + gap
    for path, box in zip(imgs, boxes):
        _add_picture_contained(slide, path, box[0], box[1], box[2], box[3])

def _remove_shape_from_slide(shape: Any) -> None:
    try:
        sp = shape._element
        sp.getparent().remove(sp)
    except Exception:
        pass


def _prepare_foundation_slide_for_reference_overlay(slide: Any) -> None:
    try:
        prs0 = slide.part.package.presentation_part.presentation
        sw = int(prs0.slide_width)
        sh = int(prs0.slide_height)
    except Exception:
        sw = int(13.333 * 914400)
        sh = int(7.5 * 914400)
    for shx in list(getattr(slide, 'shapes', []) or []):
        try:
            st = getattr(shx, 'shape_type', None)
        except Exception:
            st = None
        if getattr(shx, 'is_placeholder', False):
            _remove_shape_from_slide(shx)
            continue
        if st in {MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.TABLE, MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.MEDIA}:
            _remove_shape_from_slide(shx)
            continue
        # Foundation-слайд создаётся программным/стабильным рендером, а сверху
        # накладывается reference-GBS. Любой старый текст из foundation здесь опасен:
        # он может стать невидимой/криво расположенной подложкой за новой таблицей
        # или картинками. Поэтому удаляем все текстовые shape, даже если у них
        # has_text_frame=False, но свойство .text возвращает строку.
        if _shape_text_any(shx):
            _remove_shape_from_slide(shx)
            continue
        if getattr(shx, 'has_text_frame', False):
            if not is_background_preservable_shape(shx, sw, sh):
                _remove_shape_from_slide(shx)
                continue
            try:
                _clear_shape_text(shx)
            except Exception:
                pass
            continue
        # keep only decorative/background-like non-text shapes
        if not is_background_preservable_shape(shx, sw, sh):
            _remove_shape_from_slide(shx)


def _replace_picture_shape(slide: Any, old_shape: Any, image_path: str) -> None:
    try:
        left, top, width, height = old_shape.left, old_shape.top, old_shape.width, old_shape.height
        new_pic = _add_picture_contained(slide, image_path, left, top, width, height)
        if new_pic is None:
            return
        try:
            old_shape._element.addnext(new_pic._element)
        except Exception:
            pass
        try:
            sp = old_shape._element
            sp.getparent().remove(sp)
        except Exception:
            pass
    except Exception:
        pass

def _set_table_cell_text(cell: Any, text: str, explicit_font: Optional[str] = None) -> None:
    try:
        tf = cell.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = str(text or '')
        try:
            r.font.size = Pt(20)
        except Exception:
            pass
        try:
            f = _font_name(explicit_font)
            if f:
                r.font.name = f
        except Exception:
            pass
    except Exception:
        try:
            cell.text = str(text or '')
        except Exception:
            pass

def _fill_existing_table_shape(shape: Any, rows: List[List[str]], explicit_font: Optional[str] = None) -> None:
    try:
        table = shape.table
    except Exception:
        return
    if not rows:
        return
    max_r = min(len(rows), len(table.rows))
    max_c = min(max((len(r) for r in rows), default=0), len(table.columns))
    for r in range(max_r):
        for c in range(max_c):
            val = rows[r][c] if c < len(rows[r]) else ''
            _set_table_cell_text(table.cell(r, c), val, explicit_font=explicit_font)

def _split_long_text_for_blocks(text: str, slots: int) -> List[str]:
    """Делит длинный одинарный абзац на 2–4 смысловых блока без создания новых слайдов."""
    slots = max(1, min(4, int(slots or 1)))
    raw = str(text or '').strip()
    if slots <= 1 or len(raw) < 360:
        return [raw] if raw else []
    parts = [p.strip() for p in re.split(r'(?<=[.!?…])\s+', raw) if p.strip()]
    if len(parts) < slots:
        words = raw.split()
        if len(words) < slots * 8:
            return [raw]
        chunk = max(1, math.ceil(len(words) / float(slots)))
        return [' '.join(words[i:i+chunk]).strip() for i in range(0, len(words), chunk)][:slots]
    out = ['' for _ in range(slots)]
    sizes = [0 for _ in range(slots)]
    for part in parts:
        idx = min(range(slots), key=lambda i: sizes[i])
        out[idx] = (out[idx] + ' ' + part).strip()
        sizes[idx] += len(part)
    return [x for x in out if x.strip()]


def _chunk_text_for_reference(info: Dict[str, Any], slots: int, key: str) -> List[str]:
    body_lines = _lines_from_info(info)
    body = _body_text_from_info(info)
    lines = body_lines or ([body] if body else [])
    if slots > 1 and len(lines) <= 1 and len(body) >= 360:
        lines = _split_long_text_for_blocks(body, slots)
    if key == 'title_quote':
        q = lines[0] if lines else body
        author = lines[1] if len(lines) > 1 else (str(info.get('notes') or '').strip())
        return [q, author]
    if key == 'title_checklist':
        joined = '\n'.join([('✓ ' + re.sub(r'^\s*[✓•*\-]+\s*', '', x).strip()) for x in lines])
        return [joined]
    if key == 'title_bibliography':
        joined = '\n'.join(lines)
        return [joined]
    if key == 'title_bullet_symbols2':
        cols = _chunk(lines or [body], 2)
        return ['\n'.join([('✓ ' + re.sub(r'^\s*[✓•*\-]+\s*', '', x).strip()) for x in col if str(x).strip()]) for col in cols]
    if slots <= 1:
        return [body or '\n'.join(lines)]
    cols = _chunk(lines or [body], slots)
    return ['\n\n'.join([str(x).strip() for x in col if str(x).strip()]) for col in cols]


_REFERENCE_IMAGE_LAYOUT_KEYS = {
    "title_image_right", "title_two_images_right", "title_three_images_right",
    "title_image_left", "title_two_images_left", "title_three_images_left",
    "title_two_images_down", "table_and_img1", "table_and_img2",
}


def _reference_programmatic_image_boxes(key: str, sw: int, sh: int, count: int) -> List[Tuple[int, int, int, int]]:
    key = str(key or '').strip().lower()
    count = max(0, int(count or 0))
    boxes: List[Tuple[int, int, int, int]] = []
    if count <= 0:
        return boxes
    if key == "title_image_right":
        return [(int(sw * 0.56), int(sh * 0.24), int(sw * 0.36), int(sh * 0.52))][:count]
    if key == "title_image_left":
        return [(int(sw * 0.08), int(sh * 0.24), int(sw * 0.36), int(sh * 0.52))][:count]
    if key == "title_two_images_right":
        return [
            (int(sw * 0.58), int(sh * 0.23), int(sw * 0.30), int(sh * 0.24)),
            (int(sw * 0.58), int(sh * 0.52), int(sw * 0.30), int(sh * 0.24)),
        ][:count]
    if key == "title_two_images_left":
        return [
            (int(sw * 0.08), int(sh * 0.23), int(sw * 0.30), int(sh * 0.24)),
            (int(sw * 0.08), int(sh * 0.52), int(sw * 0.30), int(sh * 0.24)),
        ][:count]
    if key == "title_three_images_right":
        return [
            (int(sw * 0.58), int(sh * 0.20), int(sw * 0.30), int(sh * 0.17)),
            (int(sw * 0.58), int(sh * 0.41), int(sw * 0.30), int(sh * 0.17)),
            (int(sw * 0.58), int(sh * 0.62), int(sw * 0.30), int(sh * 0.17)),
        ][:count]
    if key == "title_three_images_left":
        return [
            (int(sw * 0.08), int(sh * 0.20), int(sw * 0.30), int(sh * 0.17)),
            (int(sw * 0.08), int(sh * 0.41), int(sw * 0.30), int(sh * 0.17)),
            (int(sw * 0.08), int(sh * 0.62), int(sw * 0.30), int(sh * 0.17)),
        ][:count]
    if key == "title_two_images_down":
        return [
            (int(sw * 0.14), int(sh * 0.47), int(sw * 0.30), int(sh * 0.28)),
            (int(sw * 0.56), int(sh * 0.47), int(sw * 0.30), int(sh * 0.28)),
        ][:count]
    if key == "table_and_img1":
        return [(int(sw * 0.32), int(sh * 0.67), int(sw * 0.37), int(sh * 0.20))][:count]
    if key == "table_and_img2":
        return [
            (int(sw * 0.10), int(sh * 0.67), int(sw * 0.37), int(sh * 0.20)),
            (int(sw * 0.54), int(sh * 0.67), int(sw * 0.37), int(sh * 0.20)),
        ][:count]
    # generic fallback: right-side stack
    if count == 1:
        return [(int(sw * 0.56), int(sh * 0.24), int(sw * 0.36), int(sh * 0.52))]
    if count == 2:
        return [
            (int(sw * 0.58), int(sh * 0.23), int(sw * 0.30), int(sh * 0.24)),
            (int(sw * 0.58), int(sh * 0.52), int(sw * 0.30), int(sh * 0.24)),
        ]
    return [
        (int(sw * 0.58), int(sh * 0.20), int(sw * 0.30), int(sh * 0.17)),
        (int(sw * 0.58), int(sh * 0.41), int(sw * 0.30), int(sh * 0.17)),
        (int(sw * 0.58), int(sh * 0.62), int(sw * 0.30), int(sh * 0.17)),
    ][:count]


def _purge_reference_image_regions(slide: Any, boxes: Sequence[Tuple[int, int, int, int]], preserve: Optional[Sequence[Any]] = None) -> None:
    preserve_ids = set()
    for sh in (preserve or []):
        try:
            preserve_ids.add(id(getattr(sh, '_element', sh)))
        except Exception:
            preserve_ids.add(id(sh))
    sw, sh = _reference_slide_size(slide)
    for shape in list(getattr(slide, 'shapes', []) or []):
        try:
            sid = id(getattr(shape, '_element', shape))
        except Exception:
            sid = id(shape)
        if sid in preserve_ids:
            continue
        bb = _shape_bbox(shape)
        if bb[2] <= 0 or bb[3] <= 0:
            continue
        max_overlap = 0.0
        for box in boxes:
            inter = _bbox_intersection_area(bb, box)
            if inter <= 0:
                continue
            denom = float(max(1, min(bb[2] * bb[3], box[2] * box[3])))
            max_overlap = max(max_overlap, float(inter) / denom)
        if max_overlap <= 0.18:
            continue
        try:
            st = getattr(shape, 'shape_type', None)
        except Exception:
            st = None
        if st == MSO_SHAPE_TYPE.GROUP:
            _remove_shape_from_slide(shape)
            continue
        if getattr(shape, 'is_placeholder', False):
            _remove_shape_from_slide(shape)
            continue
        if st in {MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.TABLE, MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.MEDIA}:
            _remove_shape_from_slide(shape)
            continue
        if getattr(shape, 'has_text_frame', False):
            try:
                txt = (shape.text_frame.text or '').strip()
            except Exception:
                txt = ''
            # В image region не должно оставаться никаких подписи-заглушек или текста.
            if txt or max_overlap >= 0.35:
                _remove_shape_from_slide(shape)
            continue
        # Не сохраняем декор внутри image boxes: пользователь просил убрать красные/служебные фигуры совсем.
        if not is_background_preservable_shape(shape, sw, sh) or max_overlap >= 0.35:
            _remove_shape_from_slide(shape)


def _mk_text_fit_policy(*, title_min: int = 30, title_max: int = 44, body_min: int = 16, body_max: int = 24):
    if TextFitPolicy is None:
        return None
    policy = TextFitPolicy()
    try:
        policy.min_pt_title = int(title_min)
        policy.max_pt_title = int(title_max)
        policy.min_pt_body = int(body_min)
        policy.max_pt_body = int(body_max)
    except Exception:
        pass
    return policy


def _force_gbs_visual_separators_light(slide: Any) -> None:
    """Фиксируем цвет визуальных фоновых фигур GBS.

    В образце серые блоки заданы theme/scheme color `bg2`; при копировании в другую
    презентацию этот цвет может стать тёмным из-за темы целевой PPTX. Поэтому для
    фоновых разделителей задаём явный светло-серый RGB.
    """
    for sh in list(getattr(slide, 'shapes', []) or []):
        try:
            if not _is_visual_text_background_shape(sh):
                continue
            try:
                _clear_shape_text(sh)
            except Exception:
                pass
            try:
                sh.fill.solid()
                sh.fill.fore_color.rgb = RGBColor(232, 232, 232)
                sh.fill.transparency = 0
            except Exception:
                pass
            try:
                sh.line.fill.background()
            except Exception:
                pass
        except Exception:
            continue


def _fit_bbox_inside_slide(box: Tuple[int, int, int, int], sw: int, sh: int, *, margin_x: Optional[int] = None, margin_y: Optional[int] = None) -> Tuple[int, int, int, int]:
    mx = int(margin_x if margin_x is not None else sw * 0.055)
    my = int(margin_y if margin_y is not None else sh * 0.055)
    l, t, w, h = [int(x) for x in box]
    max_w = max(1, sw - 2 * mx)
    max_h = max(1, sh - 2 * my)
    w = max(1, min(w, max_w))
    h = max(1, min(h, max_h))
    l = max(mx, min(l, sw - mx - w))
    t = max(my, min(t, sh - my - h))
    return l, t, w, h


def _fill_reference_gbs_slide(slide: Any, info: Dict[str, Any], key: str, *, explicit_font: Optional[str] = None) -> None:
    _force_gbs_visual_separators_light(slide)
    title_shape = _reference_title_shape(slide)
    body_shapes = _reference_body_shapes(slide, title_shape)
    title = _title_from_info(info)
    if title_shape is not None:
        if write_text_preserve_style is not None and TextFitPolicy is not None:
            write_text_preserve_style(title_shape, text=title, is_title=True, policy=_mk_text_fit_policy(title_min=30, title_max=44, body_min=16, body_max=24))
        else:
            try:
                title_shape.text_frame.text = title
            except Exception:
                pass
        _force_text_black_if_no_explicit_color(title_shape)

    image_paths = _image_paths_from_info(info)
    table_rows, table_before, table_after = _table_payload_from_info(info)
    if table_rows:
        intro = '\n\n'.join([x for x in [_norm(table_before), _norm(table_after)] if x]).strip()

        try:
            prs0 = slide.part.package.presentation_part.presentation
            sw = int(prs0.slide_width)
            sh = int(prs0.slide_height)
        except Exception:
            sw = int(13.333 * 914400)
            sh = int(7.5 * 914400)

        safe_left = int(sw * 0.06)
        safe_top = int(sh * 0.20)
        safe_w = int(sw * 0.88)
        safe_h = int(sh * 0.68)

        intro_shape = body_shapes[0] if (intro and body_shapes) else None
        preserve_shapes = [x for x in [title_shape, intro_shape] if x is not None]

        if intro_shape is not None:
            if write_text_preserve_style is not None and TextFitPolicy is not None:
                write_text_preserve_style(intro_shape, text=intro, is_title=False, policy=_mk_text_fit_policy(title_min=30, title_max=44, body_min=16, body_max=24))
            else:
                try:
                    intro_shape.text_frame.text = intro
                except Exception:
                    pass
            _force_text_black_if_no_explicit_color(intro_shape)
            safe_top = max(safe_top, int(getattr(intro_shape, 'top', 0) or 0) + int(getattr(intro_shape, 'height', 0) or 0) + int(sh * 0.02))
            safe_h = max(int(sh * 0.22), int(sh * 0.88) - safe_top)

        # Ищем демонстрационную GBS-сетку таблицы: она состоит из AUTO_SHAPE/TEXT
        # в основной зоне слайда. Удаляем её полностью, чтобы не было «первой пустой таблицы».
        table_shapes = []
        preserve_ids = set()
        for ps in preserve_shapes:
            try:
                preserve_ids.add(id(getattr(ps, '_element', ps)))
            except Exception:
                preserve_ids.add(id(ps))

        title_bottom = 0
        if title_shape is not None:
            try:
                title_bottom = int(getattr(title_shape, 'top', 0) or 0) + int(getattr(title_shape, 'height', 0) or 0)
            except Exception:
                title_bottom = 0
        content_top = max(title_bottom + int(sh * 0.012), int(sh * 0.08))
        content_zone = (int(sw * 0.03), content_top, int(sw * 0.94), int(sh * 0.86) - content_top)

        for shx in list(getattr(slide, 'shapes', []) or []):
            try:
                sid = id(getattr(shx, '_element', shx))
            except Exception:
                sid = id(shx)
            if sid in preserve_ids:
                continue
            bb = _shape_bbox(shx)
            if bb[2] <= 0 or bb[3] <= 0:
                continue
            try:
                st = getattr(shx, 'shape_type', None)
            except Exception:
                st = None
            txt_any = _shape_text_any(shx)
            overlaps_content = _bbox_intersection_area(bb, content_zone) > 0

            # Для table-GBS reference-слайды часто содержат демонстрационную сетку
            # ("Год / Направленность / ...") и поясняющий текст. В финале это мусор:
            # он должен исчезнуть перед вставкой настоящей таблицы.
            remove_candidate = False
            if txt_any:
                remove_candidate = True
            elif st in {MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.TABLE, MSO_SHAPE_TYPE.GROUP} and overlaps_content:
                remove_candidate = True
            elif st in {MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.MEDIA} and overlaps_content:
                remove_candidate = True

            # Фоновые декоративные элементы у краёв можно сохранить, но всё, что лезет
            # в рабочую область таблицы, удаляется.
            if remove_candidate and (overlaps_content or txt_any):
                table_shapes.append(shx)

        # Если reference-GBS содержит настоящую демонстрационную таблицу, берём именно
        # её геометрию. Текстовый пояснительный блок слева/сверху не должен растягивать
        # итоговую таблицу на полслайда.
        native_table_placeholders = []
        for s in table_shapes:
            try:
                if getattr(s, 'shape_type', None) == MSO_SHAPE_TYPE.TABLE:
                    native_table_placeholders.append(s)
            except Exception:
                pass
        if native_table_placeholders:
            placeholder_bbox = _bbox_union([_shape_bbox(s) for s in native_table_placeholders])
        else:
            placeholder_bbox = _bbox_union([_shape_bbox(s) for s in table_shapes]) if table_shapes else (safe_left, safe_top, safe_w, safe_h)
        if placeholder_bbox[2] <= 0 or placeholder_bbox[3] <= 0:
            placeholder_bbox = (safe_left, safe_top, safe_w, safe_h)

        # Не даём таблице уйти за пределы рабочей области и не опускаем её слишком низко.
        # Для чисто табличного GBS таблица должна стоять рядом с заголовком/подписью,
        # а не уезжать в самый низ слайда.
        if image_paths:
            px, py, pw, ph = placeholder_bbox
            table_bbox = _fit_bbox_inside_slide((px, py, pw, ph), sw, sh)
        else:
            table_top = max(safe_top, title_bottom + int(sh * 0.075))
            if intro_shape is not None:
                table_top = max(table_top, int(getattr(intro_shape, 'top', 0) or 0) + int(getattr(intro_shape, 'height', 0) or 0) + int(sh * 0.025))
            table_bbox = (int(sw * 0.08), table_top, int(sw * 0.84), max(int(sh * 0.42), int(sh * 0.90) - table_top))
            table_bbox = _fit_bbox_inside_slide(table_bbox, sw, sh)

        if image_paths:
            base_box = (safe_left, safe_top, safe_w, safe_h)
            gap = int(sw * 0.025)
            if len(image_paths) == 1 and base_box[2] > int(sw * 0.62):
                img_w = max(int(sw * 0.22), int(base_box[2] * 0.34))
                new_table_w = max(int(sw * 0.36), base_box[2] - img_w - gap)
                img_box = (base_box[0] + new_table_w + gap, base_box[1], max(1, base_box[2] - new_table_w - gap), base_box[3])
                table_bbox = _fit_bbox_inside_slide((base_box[0], base_box[1], new_table_w, base_box[3]), sw, sh)
            else:
                img_h = max(int(sh * 0.22), int(base_box[3] * 0.34))
                new_table_h = max(int(sh * 0.20), base_box[3] - img_h - gap)
                img_box = (base_box[0], base_box[1] + new_table_h + gap, base_box[2], max(1, base_box[3] - new_table_h - gap))
                table_bbox = _fit_bbox_inside_slide((base_box[0], base_box[1], base_box[2], new_table_h), sw, sh)
            img_box = _fit_bbox_inside_slide(img_box, sw, sh)
            _place_images_in_region(slide, image_paths, img_box[0], img_box[1], img_box[2], img_box[3])

        for shx in table_shapes:
            _remove_shape_from_slide(shx)

        table_shape = _render_native_table(slide, table_rows, table_bbox[0], table_bbox[1], table_bbox[2], table_bbox[3], explicit_font=explicit_font, style=_sample_text_style(slide), style_data=_table_style_from_info(info))

        # Финальная страховка: после overlay reference-GBS иногда остаются freeform/body
        # фигуры с уже записанным старым текстом foundation-слайда. Для табличного
        # слайда это недопустимо: должна остаться только шапка, необязательное
        # вступление и одна настоящая таблица.
        keep_ids = set()
        for ps in [title_shape, intro_shape, table_shape]:
            if ps is None:
                continue
            try:
                keep_ids.add(id(getattr(ps, '_element', ps)))
            except Exception:
                keep_ids.add(id(ps))
        for shx in list(getattr(slide, 'shapes', []) or []):
            try:
                sid = id(getattr(shx, '_element', shx))
            except Exception:
                sid = id(shx)
            if sid in keep_ids:
                continue
            bb = _shape_bbox(shx)
            if bb[2] <= 0 or bb[3] <= 0:
                continue
            try:
                st = getattr(shx, 'shape_type', None)
            except Exception:
                st = None
            txt_any = _shape_text_any(shx)
            inter_table = _bbox_intersection_area(bb, table_bbox)
            inter_content = _bbox_intersection_area(bb, content_zone)
            if txt_any:
                _remove_shape_from_slide(shx)
                continue
            if st in {MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.TABLE, MSO_SHAPE_TYPE.CHART, MSO_SHAPE_TYPE.MEDIA} and inter_table > 0:
                _remove_shape_from_slide(shx)
                continue
            if st in {MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.GROUP} and inter_content > 0:
                _remove_shape_from_slide(shx)
                continue
            if st == MSO_SHAPE_TYPE.FREEFORM and inter_content > 0 and not is_background_preservable_shape(shx, sw, sh):
                _remove_shape_from_slide(shx)
                continue
        return

    chunks = _chunk_text_for_reference(info, max(1, len(body_shapes)), key)
    for idx, sh in enumerate(body_shapes):
        txt = chunks[idx] if idx < len(chunks) else ''
        if write_text_preserve_style is not None and TextFitPolicy is not None:
            write_text_preserve_style(sh, text=txt, bullets=False, is_title=False, policy=_mk_text_fit_policy(title_min=30, title_max=44, body_min=16, body_max=24))
        else:
            try:
                sh.text_frame.text = txt
            except Exception:
                pass
        _force_text_black_if_no_explicit_color(sh)

    _force_gbs_visual_separators_light(slide)
    sw, sh = _reference_slide_size(slide)
    if image_paths:
        preserve = [x for x in ([title_shape] + body_shapes) if x is not None]
        slot_specs = _reference_image_slot_specs(slide)
        for spec_item in slot_specs:
            raw_box = tuple(spec_item.get('box') or (0, 0, 0, 0))
            remove_shapes = list(spec_item.get('remove_shapes') or [])
            _remove_reference_image_artifacts(slide, raw_box, remove_shapes)
        for lbl in _reference_image_label_shapes(slide):
            _remove_shape_from_slide(lbl)

        pics = _reference_picture_shapes(slide)
        boxes: List[Tuple[int, int, int, int]] = []
        for old_shape in pics:
            try:
                boxes.append((int(old_shape.left), int(old_shape.top), int(old_shape.width), int(old_shape.height)))
            except Exception:
                pass
        # Всегда предпочитаем замену уже существующих картинок из эталонного GBS-макета.
        for shp in list(reversed(pics)):
            _remove_shape_from_slide(shp)

        if not boxes and slot_specs:
            boxes = [_normalize_reference_image_box(slide, tuple(s.get('box') or (0, 0, 0, 0)), max(1, len(image_paths))) for s in slot_specs]
        if not boxes:
            boxes = _reference_programmatic_image_boxes(key, sw, sh, len(image_paths))
        if len(boxes) < len(image_paths) and boxes:
            boxes = boxes + [boxes[-1]] * (len(image_paths) - len(boxes))

        _purge_reference_image_regions(slide, boxes[:len(image_paths)], preserve=preserve)
        for path, box in zip(image_paths, boxes[:len(image_paths)]):
            _add_picture_contained(slide, path, box[0], box[1], box[2], box[3])
    else:
        for spec_item in _reference_image_slot_specs(slide):
            _remove_reference_image_artifacts(slide, tuple(spec_item.get('box') or (0, 0, 0, 0)), list(spec_item.get('remove_shapes') or []))
        for lbl in _reference_image_label_shapes(slide):
            _remove_shape_from_slide(lbl)
        for pic in list(_reference_picture_shapes(slide)):
            _remove_shape_from_slide(pic)

def _try_add_gbs_reference_slide(prs: Presentation, info: Dict[str, Any], spec: GBSLayoutSpec, *, explicit_font: Optional[str] = None, foundation_slide: Optional[Any] = None) -> Optional[Tuple[Any, str]]:
    if get_builtin_gbs_reference_deck_path is None or find_gbs_reference_entry is None or clone_slide_from_presentation is None:
        return None
    try:
        deck_path = get_builtin_gbs_reference_deck_path()
        entry = find_gbs_reference_entry(spec.key)
        if not entry:
            return None
        slide_no = int(entry.get('slide_no') or 0)
        if slide_no <= 0:
            return None
        if foundation_slide is not None and overlay_reference_shapes_onto_slide is not None:
            _prepare_foundation_slide_for_reference_overlay(foundation_slide)
            slide = overlay_reference_shapes_onto_slide(foundation_slide, deck_path, slide_no - 1, copy_background=True, skip_background_like=True)
        else:
            slide = clone_slide_from_presentation(prs, deck_path, slide_no - 1)
        _fill_reference_gbs_slide(slide, info, spec.key, explicit_font=explicit_font)
        return slide, spec.key
    except Exception as e:
        _dbg(f"GBS reference clone failed for {spec.key}: {e}")
        return None



def _explicit_multiblock_requested(info: Dict[str, Any]) -> bool:
    sc = info.get("structured_content") if isinstance(info.get("structured_content"), list) else []
    slide_type = str(info.get("slide_type") or "").strip().lower()
    if len([x for x in sc if str(x).strip()]) >= 2:
        return True
    return slide_type in {"two_texts", "three_texts", "four_texts"}

def choose_gbs_layout(info: Dict[str, Any], variant_no: int = 0, *, recent_keys: Optional[Sequence[str]] = None, banned_keys: Optional[Sequence[str]] = None) -> GBSLayoutSpec:
    recent_keys = [str(x) for x in (recent_keys or []) if str(x)]
    banned_keys = {str(x) for x in (banned_keys or []) if str(x)} | set(GBS_ALWAYS_BANNED_KEYS)

    pool = [spec for spec in GBS_LAYOUTS if spec.key not in banned_keys]
    ref_keys = _available_reference_gbs_keys()
    if ref_keys:
        ref_pool = [spec for spec in pool if spec.key in ref_keys]
        if ref_pool:
            pool = ref_pool
    semantic_keys = _semantic_reference_keys(info)
    semantic_pool = [spec for spec in pool if spec.key in semantic_keys]
    if semantic_pool:
        pool = semantic_pool

    ranked = sorted(
        pool,
        key=lambda spec: (predict_gbs_layout_goodness(info, spec), spec.key),
        reverse=True,
    )
    if recent_keys:
        blocked = set(recent_keys[-3:])
        non_recent = [spec for spec in ranked if spec.key not in blocked]
        ranked = non_recent if non_recent else ranked
    top = ranked[:8] if ranked else [spec for spec in GBS_LAYOUTS if spec.key == "title_body"]
    if not top:
        return GBS_LAYOUTS[0]
    return top[variant_no % len(top)]


def _draw_card(slide: Any, left: int, top: int, width: int, height: int, text: str, *,
               title: Optional[str] = None, number: Optional[str] = None,
               explicit_font: Optional[str] = None, style: Optional[Dict[str, Any]] = None) -> None:
    _outlined_rect(slide, left, top, width, height, style=style)
    if number:
        _textbox(slide, left + int(width * 0.06), top + int(height * 0.05), int(width * 0.18), int(height * 0.10), number,
                 size_pt=20, bold=True, explicit_font=explicit_font, style=style)
    if title:
        _textbox(slide, left + int(width * 0.08), top + int(height * 0.12), int(width * 0.84), int(height * 0.12), title,
                 size_pt=16, bold=True, explicit_font=explicit_font, style=style)
        body_top = top + int(height * 0.28)
        body_h = int(height * 0.58)
    else:
        body_top = top + int(height * 0.14)
        body_h = int(height * 0.72)
    _textbox(slide, left + int(width * 0.08), body_top, int(width * 0.84), body_h, text, size_pt=15, explicit_font=explicit_font, style=style)


def _symbol_list_text(items: Sequence[str], symbols: Sequence[str]) -> str:
    out=[]
    for i,it in enumerate([str(x).strip() for x in items if str(x).strip()]):
        sym = symbols[i % len(symbols)] if symbols else '•'
        out.append(f"{sym} {it}")
    return "\n".join(out)


def _preferred_reference_fallback_keys(info: Dict[str, Any], spec: GBSLayoutSpec) -> List[str]:
    keys: List[str] = []
    slide_type = str(info.get("slide_type") or "").strip().lower()
    image_paths = _image_paths_from_info(info)
    table_rows, _, _ = _table_payload_from_info(info)
    prof = _detect_profile(info)
    explicit_multiblock = _explicit_multiblock_requested(info)
    block_count = max(1, len(_lines_from_info(info)))

    if table_rows or slide_type == "table":
        if len(image_paths) >= 2:
            keys += ["table_and_img2", "table_and_img1", "title_table"]
        elif len(image_paths) == 1:
            keys += ["table_and_img1", "title_table"]
        else:
            keys.append("title_table")
    elif image_paths:
        if len(image_paths) >= 3:
            keys += ["title_three_images_right", "title_three_images_left"]
        elif len(image_paths) == 2:
            keys += ["title_two_images_right", "title_two_images_left", "title_two_images_down"]
        else:
            keys += ["title_image_right", "title_image_left"]
    elif slide_type == "quote" or prof.get("is_quote"):
        keys += ["title_quote", "title_body"]
    elif prof.get("is_reference"):
        keys += ["title_bibliography", "title_body"]
    elif explicit_multiblock:
        if block_count >= 4:
            keys += ["title_four_grid", "title_timeline4"]
        elif block_count == 3:
            keys += ["title_three_cards", "title_icon_list3", "title_symbol_columns3"]
        elif block_count == 2:
            keys += ["title_two_columns", "title_story_split", "title_bullet_symbols2"]
    elif prof.get("is_bullets"):
        keys += ["title_checklist", "title_body", "title_bullet_symbols2"]
    else:
        keys += ["title_body", "title_center_panel", "title_hero_band"]

    ordered = list(keys) + ([spec.key] if spec.key not in keys else [])
    seen = set()
    out: List[str] = []
    for k in ordered:
        if not k or k in seen:
            continue
        seen.add(k)
        out.append(k)
    return out


def add_gbs_slide(prs: Presentation, info: Dict[str, Any], variant_no: int = 0, *, explicit_font: Optional[str] = None, foundation_slide: Optional[Any] = None, foundation_layout_idx: Optional[int] = None, recent_keys: Optional[Sequence[str]] = None) -> Tuple[Any, str]:
    spec = choose_gbs_layout(info, variant_no=variant_no, recent_keys=recent_keys)

    # Новый стандарт: всегда сначала пытаемся взять утверждённый reference-GBS макет.
    ref_order = [spec.key] + [k for k in _preferred_reference_fallback_keys(info, spec) if k != spec.key]
    tried: set[str] = set()
    for ref_key in ref_order:
        if ref_key in tried:
            continue
        tried.add(ref_key)
        try:
            spec_for_ref = next((s for s in GBS_LAYOUTS if s.key == ref_key), None)
            if spec_for_ref is None:
                continue
            ref_result = _try_add_gbs_reference_slide(prs, info, spec_for_ref, explicit_font=explicit_font, foundation_slide=foundation_slide)
            if ref_result is not None:
                return ref_result
        except Exception:
            continue

    allow_legacy = (os.getenv("PREZAI_ALLOW_LEGACY_CODE_GBS", "1") or "1").strip().lower() in {"1", "true", "yes", "on"}
    if not allow_legacy:
        raise RuntimeError(f"Reference GBS slide not found for key={spec.key}")

    sw = int(prs.slide_width)
    sh = int(prs.slide_height)
    if foundation_slide is not None:
        slide = foundation_slide
    else:
        idx = foundation_layout_idx if foundation_layout_idx is not None else choose_blank_layout_index(prs)
        slide = prs.slides.add_slide(prs.slide_layouts[idx])
    style = _sample_text_style(slide)
    _clear_text_shapes_for_overlay(slide, keep_title=False)

    title = _title_from_info(info)
    body_lines = _lines_from_info(info)
    body = _body_text_from_info(info)
    image_paths = _image_paths_from_info(info)
    table_rows, table_before, table_after = _table_payload_from_info(info)

    if table_rows:
        _render_table_slide(slide, sw, sh, title, table_rows, table_before, table_after, explicit_font=explicit_font, style=style, style_data=_table_style_from_info(info))
        _dbg(f"GBS layout=title_table title_len={len(title)} rows={len(table_rows)} cols={max((len(r) for r in table_rows), default=0)}")
        return slide, "title_table"

    pad_x = int(sw * 0.06)
    _textbox(slide, pad_x, int(sh * 0.06), int(sw * 0.88), int(sh * 0.12), title, size_pt=24, bold=True, explicit_font=explicit_font, style=style)

    if spec.key == "title_body":
        _textbox(slide, pad_x, int(sh * 0.23), int(sw * 0.88), int(sh * 0.62), body, size_pt=16, explicit_font=explicit_font, style=style)
    elif spec.key == "title_center_panel":
        _outlined_rect(slide, int(sw * 0.14), int(sh * 0.26), int(sw * 0.72), int(sh * 0.48))
        _textbox(slide, int(sw * 0.19), int(sh * 0.33), int(sw * 0.62), int(sh * 0.34), body, size_pt=17, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
    elif spec.key == "title_hero_band":
        _outlined_rect(slide, int(sw * 0.08), int(sh * 0.30), int(sw * 0.84), int(sh * 0.24), rounded=False)
        _textbox(slide, int(sw * 0.12), int(sh * 0.35), int(sw * 0.76), int(sh * 0.14), body, size_pt=20, bold=True, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
    elif spec.key == "title_two_columns":
        cols = _chunk(body_lines or [body], 2)
        box_w = int(sw * 0.40)
        gap = int(sw * 0.04)
        top = int(sh * 0.24)
        h = int(sh * 0.58)
        for i in range(2):
            left = pad_x + i * (box_w + gap)
            _draw_card(slide, left, top, box_w, h, "\n\n".join(cols[i]), explicit_font=explicit_font, style=style)
    elif spec.key == "title_story_split":
        cols = _chunk(body_lines or [body], 2)
        _textbox(slide, pad_x, int(sh * 0.24), int(sw * 0.86), int(sh * 0.10), "\n\n".join(cols[0]), size_pt=18, bold=True, explicit_font=explicit_font, style=style)
        _textbox(slide, pad_x, int(sh * 0.38), int(sw * 0.86), int(sh * 0.42), "\n\n".join(cols[1]), size_pt=16, explicit_font=explicit_font, style=style)
    elif spec.key == "title_comparison":
        cols = _chunk(body_lines or [body], 2)
        box_w = int(sw * 0.40)
        gap = int(sw * 0.04)
        heads = ["Вариант A", "Вариант B"]
        for i in range(2):
            left = pad_x + i * (box_w + gap)
            _draw_card(slide, left, int(sh * 0.30), box_w, int(sh * 0.44), "\n\n".join(cols[i]), title=heads[i], explicit_font=explicit_font, style=style)
    elif spec.key == "title_problem_solution":
        cols = _chunk(body_lines or [body], 2)
        heads = ["Проблема", "Решение"]
        for i in range(2):
            left = pad_x + i * int(sw * 0.44)
            _draw_card(slide, left, int(sh * 0.30), int(sw * 0.38), int(sh * 0.42), "\n\n".join(cols[i]), title=heads[i], explicit_font=explicit_font, style=style)
    elif spec.key == "title_three_cards":
        cols = _chunk(body_lines or [body], 3)
        box_w = int(sw * 0.26)
        gap = int(sw * 0.03)
        top = int(sh * 0.30)
        h = int(sh * 0.46)
        for i in range(3):
            left = pad_x + i * (box_w + gap)
            _draw_card(slide, left, top, box_w, h, "\n\n".join(cols[i]), explicit_font=explicit_font, style=style)
    elif spec.key == "title_facts_strip":
        cols = _chunk(body_lines or [body], 3)
        y = int(sh * 0.42)
        card_w = int(sw * 0.24)
        gap = int(sw * 0.04)
        for i in range(3):
            left = int(sw * 0.08) + i * (card_w + gap)
            _draw_card(slide, left, y, card_w, int(sh * 0.22), "\n\n".join(cols[i]), title=f"Факт {i+1}", explicit_font=explicit_font, style=style)
    elif spec.key == "title_four_grid":
        cols = _chunk(body_lines or [body], 4)
        box_w = int(sw * 0.40)
        box_h = int(sh * 0.22)
        gap_x = int(sw * 0.04)
        gap_y = int(sh * 0.05)
        start_y = int(sh * 0.24)
        for i in range(4):
            row = i // 2
            col = i % 2
            left = pad_x + col * (box_w + gap_x)
            top = start_y + row * (box_h + gap_y)
            _draw_card(slide, left, top, box_w, box_h, "\n\n".join(cols[i]), explicit_font=explicit_font, style=style)
    elif spec.key == "title_matrix2x2":
        cols = _chunk(body_lines or [body], 4)
        heads = ["A", "B", "C", "D"]
        box_w = int(sw * 0.39)
        box_h = int(sh * 0.20)
        start_y = int(sh * 0.28)
        gap_x = int(sw * 0.05)
        gap_y = int(sh * 0.06)
        for i in range(4):
            row = i // 2
            col = i % 2
            left = int(sw * 0.08) + col * (box_w + gap_x)
            top = start_y + row * (box_h + gap_y)
            _draw_card(slide, left, top, box_w, box_h, "\n\n".join(cols[i]), title=heads[i], explicit_font=explicit_font, style=style)
    elif spec.key == "title_image_right":
        if image_paths:
            _add_picture_contained(slide, image_paths[0], int(sw * 0.58), int(sh * 0.28), int(sw * 0.34), int(sh * 0.48))
        _textbox(slide, pad_x, int(sh * 0.25), int(sw * 0.46), int(sh * 0.56), body, size_pt=16, explicit_font=explicit_font, style=style)
    elif spec.key == "title_two_images_right":
        _textbox(slide, pad_x, int(sh * 0.25), int(sw * 0.44), int(sh * 0.56), body, size_pt=16, explicit_font=explicit_font, style=style)
        img_w = int(sw * 0.34)
        img_h = int(sh * 0.22)
        img_left = int(sw * 0.58)
        tops = [int(sh * 0.26), int(sh * 0.52)]
        for path, top in zip(image_paths[:2], tops):
            _add_picture_contained(slide, path, img_left, top, img_w, img_h)
    elif spec.key == "title_three_images_right":
        _textbox(slide, pad_x, int(sh * 0.25), int(sw * 0.42), int(sh * 0.56), body, size_pt=16, explicit_font=explicit_font, style=style)
        img_w = int(sw * 0.34)
        img_h = int(sh * 0.15)
        img_left = int(sw * 0.58)
        tops = [int(sh * 0.24), int(sh * 0.42), int(sh * 0.60)]
        for path, top in zip(image_paths[:3], tops):
            _add_picture_contained(slide, path, img_left, top, img_w, img_h)
    elif spec.key == "title_image_left":
        if image_paths:
            _add_picture_contained(slide, image_paths[0], int(sw * 0.08), int(sh * 0.28), int(sw * 0.34), int(sh * 0.48))
        _textbox(slide, int(sw * 0.48), int(sh * 0.25), int(sw * 0.40), int(sh * 0.56), body, size_pt=16, explicit_font=explicit_font, style=style)
    elif spec.key == "title_two_images_left":
        _textbox(slide, int(sw * 0.46), int(sh * 0.25), int(sw * 0.42), int(sh * 0.56), body, size_pt=16, explicit_font=explicit_font, style=style)
        img_w = int(sw * 0.34)
        img_h = int(sh * 0.22)
        img_left = int(sw * 0.08)
        tops = [int(sh * 0.26), int(sh * 0.52)]
        for path, top in zip(image_paths[:2], tops):
            _add_picture_contained(slide, path, img_left, top, img_w, img_h)
    elif spec.key == "title_three_images_left":
        _textbox(slide, int(sw * 0.46), int(sh * 0.25), int(sw * 0.42), int(sh * 0.56), body, size_pt=16, explicit_font=explicit_font, style=style)
        img_w = int(sw * 0.34)
        img_h = int(sh * 0.15)
        img_left = int(sw * 0.08)
        tops = [int(sh * 0.24), int(sh * 0.42), int(sh * 0.60)]
        for path, top in zip(image_paths[:3], tops):
            _add_picture_contained(slide, path, img_left, top, img_w, img_h)
    elif spec.key == "title_two_images_down":
        _textbox(slide, int(sw * 0.08), int(sh * 0.22), int(sw * 0.84), int(sh * 0.12), body, size_pt=16, explicit_font=explicit_font, style=style)
        img_w = int(sw * 0.30)
        img_h = int(sh * 0.28)
        gap = int(sw * 0.06)
        total_w = img_w * 2 + gap
        img_left = int((sw - total_w) / 2)
        top = int(sh * 0.50)
        for idx, path in enumerate(image_paths[:2]):
            _add_picture_contained(slide, path, img_left + idx * (img_w + gap), top, img_w, img_h)
    elif spec.key == "title_image_caption":
        if image_paths:
            _add_picture_contained(slide, image_paths[0], int(sw * 0.08), int(sh * 0.26), int(sw * 0.36), int(sh * 0.46))
        _textbox(slide, int(sw * 0.48), int(sh * 0.28), int(sw * 0.40), int(sh * 0.12), (body_lines[0] if body_lines else body), size_pt=18, bold=True, explicit_font=explicit_font, style=style)
        rest = "\n\n".join(body_lines[1:]) if len(body_lines) > 1 else body
        _textbox(slide, int(sw * 0.48), int(sh * 0.42), int(sw * 0.40), int(sh * 0.30), rest, size_pt=15, explicit_font=explicit_font, style=style)
    elif spec.key == "title_process3":
        cols = _chunk(body_lines or [body], 3)
        step_w = int(sw * 0.26)
        gap = int(sw * 0.03)
        for i in range(3):
            left = pad_x + i * (step_w + gap)
            _draw_card(slide, left, int(sh * 0.30), step_w, int(sh * 0.40), "\n\n".join(cols[i]), number=f"0{i+1}", explicit_font=explicit_font, style=style)
    elif spec.key == "title_timeline4":
        cols = _chunk(body_lines or [body], 4)
        y = int(sh * 0.45)
        card_w = int(sw * 0.18)
        gap = int(sw * 0.03)
        for i in range(4):
            left = int(sw * 0.08) + i * (card_w + gap)
            _textbox(slide, left + int(card_w * 0.02), int(sh * 0.30), card_w, int(sh * 0.08), f"Этап {i+1}", size_pt=16, bold=True, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
            _draw_card(slide, left, y, card_w, int(sh * 0.24), "\n\n".join(cols[i]), explicit_font=explicit_font, style=style)
    elif spec.key == "title_side_note":
        cols = _chunk(body_lines or [body], 2)
        _outlined_rect(slide, pad_x, int(sh * 0.28), int(sw * 0.22), int(sh * 0.46))
        _textbox(slide, pad_x + int(sw * 0.02), int(sh * 0.37), int(sw * 0.18), int(sh * 0.20), "\n\n".join(cols[0]), size_pt=16, bold=True, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
        _textbox(slide, int(sw * 0.34), int(sh * 0.26), int(sw * 0.54), int(sh * 0.50), "\n\n".join(cols[1]), size_pt=16, explicit_font=explicit_font, style=style)
    elif spec.key == "title_callout_right":
        cols = _chunk(body_lines or [body], 2)
        _textbox(slide, pad_x, int(sh * 0.26), int(sw * 0.52), int(sh * 0.50), "\n\n".join(cols[0]), size_pt=16, explicit_font=explicit_font, style=style)
        _draw_card(slide, int(sw * 0.66), int(sh * 0.32), int(sw * 0.22), int(sh * 0.24), "\n\n".join(cols[1]), title="Акцент", explicit_font=explicit_font, style=style)
    elif spec.key == "title_stat_duo":
        cols = _chunk(body_lines or [body], 2)
        box_w = int(sw * 0.38)
        gap = int(sw * 0.06)
        for i in range(2):
            left = int(sw * 0.09) + i * (box_w + gap)
            _draw_card(slide, left, int(sh * 0.32), box_w, int(sh * 0.30), "\n\n".join(cols[i]), title=f"Блок {i+1}", explicit_font=explicit_font, style=style)
    elif spec.key == "title_icon_list3":
        cols = _chunk(body_lines or [body], 3)
        symbols = ["◆", "●", "▲"]
        for i in range(3):
            left = int(sw * 0.08) + i * int(sw * 0.28)
            _textbox(slide, left, int(sh * 0.28), int(sw * 0.07), int(sh * 0.08), symbols[i], size_pt=24, bold=True, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
            _textbox(slide, left + int(sw * 0.07), int(sh * 0.27), int(sw * 0.18), int(sh * 0.40), "\n\n".join(cols[i]), size_pt=15, explicit_font=explicit_font, style=style)
    elif spec.key == "title_symbol_columns3":
        cols = _chunk(body_lines or [body], 3)
        syms = ["✓", "✦", "▣"]
        for i in range(3):
            left = int(sw * 0.08) + i * int(sw * 0.28)
            _draw_card(slide, left, int(sh * 0.30), int(sw * 0.24), int(sh * 0.34), "\n\n".join(cols[i]), title=syms[i], explicit_font=explicit_font, style=style)
    elif spec.key == "title_badge_steps4":
        cols = _chunk(body_lines or [body], 4)
        for i in range(4):
            left = int(sw * 0.07) + i * int(sw * 0.22)
            _textbox(slide, left + int(sw * 0.06), int(sh * 0.24), int(sw * 0.08), int(sh * 0.06), f"{i+1}", size_pt=18, bold=True, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
            _draw_card(slide, left, int(sh * 0.33), int(sw * 0.18), int(sh * 0.24), "\n\n".join(cols[i]), explicit_font=explicit_font, style=style)
    elif spec.key == "title_pill_list":
        items = body_lines or [body]
        y = int(sh * 0.24)
        for i,item in enumerate(items[:5]):
            top = y + i * int(sh * 0.11)
            _outlined_rect(slide, int(sw * 0.10), top, int(sw * 0.14), int(sh * 0.07), rounded=True, style=style)
            _textbox(slide, int(sw * 0.12), top + int(sh * 0.01), int(sw * 0.10), int(sh * 0.05), f"{i+1}", size_pt=16, bold=True, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
            _textbox(slide, int(sw * 0.28), top, int(sw * 0.56), int(sh * 0.08), item, size_pt=16, explicit_font=explicit_font, style=style)
    elif spec.key == "title_ribbon_steps4":
        cols = _chunk(body_lines or [body], 4)
        for i in range(4):
            left = int(sw * 0.06) + i * int(sw * 0.22)
            _outlined_rect(slide, left, int(sh * 0.36), int(sw * 0.18), int(sh * 0.12), rounded=False, style=style)
            _textbox(slide, left + int(sw * 0.02), int(sh * 0.39), int(sw * 0.14), int(sh * 0.06), f"Шаг {i+1}", size_pt=15, bold=True, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
            _textbox(slide, left, int(sh * 0.52), int(sw * 0.18), int(sh * 0.18), "\n\n".join(cols[i]), size_pt=13, explicit_font=explicit_font, style=style)
    elif spec.key == "title_hex_cards3":
        cols = _chunk(body_lines or [body], 3)
        for i in range(3):
            left = int(sw * 0.08) + i * int(sw * 0.28)
            shp = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.HEXAGON, left, int(sh * 0.30), int(sw * 0.22), int(sh * 0.26))
            try:
                shp.fill.background()
                shp.line.width = Pt(1.0)
                if style.get('rgb') is not None:
                    shp.line.color.rgb = style['rgb']
                elif style.get('theme_color') is not None:
                    shp.line.color.theme_color = style['theme_color']
            except Exception:
                pass
            _textbox(slide, left + int(sw * 0.03), int(sh * 0.37), int(sw * 0.16), int(sh * 0.12), "\n\n".join(cols[i]), size_pt=14, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
    elif spec.key == "title_people_grid6":
        cols = _chunk(body_lines or [body], 6)
        for i in range(6):
            row = i // 3; col = i % 3
            left = int(sw * 0.09) + col * int(sw * 0.28)
            top = int(sh * 0.26) + row * int(sh * 0.26)
            slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, left + int(sw * 0.06), top, int(sw * 0.09), int(sw * 0.09))
            _textbox(slide, left, top + int(sw * 0.11), int(sw * 0.20), int(sh * 0.10), "\n".join(cols[i]), size_pt=13, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
    elif spec.key == "title_bullet_symbols2":
        cols = _chunk(body_lines or [body], 2)
        symbols = ["✓", "▸", "◆", "•"]
        for i in range(2):
            left = int(sw * 0.09) + i * int(sw * 0.42)
            _textbox(slide, left, int(sh * 0.28), int(sw * 0.34), int(sh * 0.44), _symbol_list_text(cols[i], symbols), size_pt=15, explicit_font=explicit_font, style=style)
    elif spec.key == "title_checklist":
        refs = body_lines or [body]
        _textbox(slide, pad_x, int(sh * 0.22), int(sw * 0.84), int(sh * 0.62), "\n".join(f"✓ {r}" for r in refs), size_pt=16, explicit_font=explicit_font, style=style)
    elif spec.key == "title_quote":
        short = body_lines[0] if body_lines else body
        rest = "\n\n".join(body_lines[1:]) if len(body_lines) > 1 else ""
        _textbox(slide, int(sw * 0.12), int(sh * 0.28), int(sw * 0.76), int(sh * 0.24), short, size_pt=22, bold=True, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
        if rest:
            _textbox(slide, int(sw * 0.14), int(sh * 0.58), int(sw * 0.72), int(sh * 0.18), rest, size_pt=14, align=PP_ALIGN.CENTER, explicit_font=explicit_font, style=style)
    elif spec.key == "title_bibliography":
        refs = body_lines or [body]
        _textbox(slide, pad_x, int(sh * 0.22), int(sw * 0.88), int(sh * 0.62), "\n".join(f"• {r}" for r in refs), size_pt=15, explicit_font=explicit_font, style=style)
    else:
        _textbox(slide, pad_x, int(sh * 0.23), int(sw * 0.88), int(sh * 0.62), body, size_pt=16, explicit_font=explicit_font, style=style)
    _dbg(f"GBS layout={spec.key} title_len={len(title)} body_len={len(body)} blocks={len(body_lines) or 1} img={int(bool(info.get('image_path')))}")
    return slide, spec.key
