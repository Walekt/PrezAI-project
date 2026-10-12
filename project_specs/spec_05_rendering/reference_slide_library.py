# -*- coding: utf-8 -*-
from __future__ import annotations

import json
import re
from copy import deepcopy
from pathlib import Path
from typing import Any, Dict, List, Optional

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT

_ASSET_ROOT = Path(__file__).resolve().parents[1] / "spec_08_packaging_and_assets" / "reference_slide_libraries"
_BUILTIN_DECK = _ASSET_ROOT / "purple_black_reference.pptx"
_BUILTIN_CATALOG = _ASSET_ROOT / "purple_black_reference_catalog.json"
_GBS_DECK = _ASSET_ROOT / "gbs_layouts_all_preview_1.pptx"
_GBS_CATALOG = _ASSET_ROOT / "gbs_layouts_all_preview_1_catalog.json"


def get_builtin_reference_deck_path() -> str:
    return str(_BUILTIN_DECK)


def get_builtin_reference_catalog_path() -> str:
    return str(_BUILTIN_CATALOG)


def load_builtin_reference_catalog() -> List[Dict[str, Any]]:
    if not _BUILTIN_CATALOG.exists():
        return []
    return json.loads(_BUILTIN_CATALOG.read_text(encoding="utf-8"))


def get_builtin_gbs_reference_deck_path() -> str:
    return str(_GBS_DECK)


def get_builtin_gbs_reference_catalog_path() -> str:
    return str(_GBS_CATALOG)


def load_builtin_gbs_reference_catalog() -> List[Dict[str, Any]]:
    if not _GBS_CATALOG.exists():
        return []
    return json.loads(_GBS_CATALOG.read_text(encoding="utf-8"))


def get_available_gbs_reference_keys(catalog: Optional[List[Dict[str, Any]]] = None) -> List[str]:
    catalog = catalog if catalog is not None else load_builtin_gbs_reference_catalog()
    out: List[str] = []
    seen = set()
    for entry in catalog:
        key = str(entry.get("key") or "").strip()
        if not key or key in seen:
            continue
        seen.add(key)
        out.append(key)
    return out


def find_gbs_reference_entry(key: str, catalog: Optional[List[Dict[str, Any]]] = None) -> Optional[Dict[str, Any]]:
    key = (key or "").strip()
    if not key:
        return None
    catalog = catalog if catalog is not None else load_builtin_gbs_reference_catalog()
    for entry in catalog:
        if str(entry.get("key") or "").strip() == key:
            return entry
    return None


def _choose_blank_layout_index(prs: Presentation) -> int:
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


def _slide_size(slide) -> tuple[int, int]:
    """Возвращает размер презентации, к которой относится slide."""
    try:
        prs = slide.part.package.presentation_part.presentation
        return int(prs.slide_width), int(prs.slide_height)
    except Exception:
        return 0, 0


def _scale_copied_shape_xml(el, sx: float, sy: float) -> None:
    """Масштабирует координаты скопированного shape под размер целевого слайда.

    python-pptx копирует XML-фигуры в абсолютных EMU-координатах. Если GBS-колода
    13.33x7.5 вставляется в презентацию 10x5.625 или 20x11.25, без масштабирования
    плейсхолдеры, таблицы и картинки съезжают и остаются «красные рамки IMG».
    """
    try:
        sx = float(sx)
        sy = float(sy)
    except Exception:
        return
    if sx <= 0 or sy <= 0:
        return
    if abs(sx - 1.0) < 0.0001 and abs(sy - 1.0) < 0.0001:
        return

    def _scaled_int(v: str, factor: float) -> str:
        try:
            return str(int(round(int(v) * factor)))
        except Exception:
            return v

    for node in el.iter():
        tag = str(getattr(node, "tag", "")).lower()
        # a:off / a:chOff: x,y. a:ext / a:chExt: cx,cy.
        if tag.endswith("}off") or tag.endswith("}choff"):
            if "x" in node.attrib:
                node.attrib["x"] = _scaled_int(node.attrib["x"], sx)
            if "y" in node.attrib:
                node.attrib["y"] = _scaled_int(node.attrib["y"], sy)
        elif tag.endswith("}ext") or tag.endswith("}chext"):
            if "cx" in node.attrib:
                node.attrib["cx"] = _scaled_int(node.attrib["cx"], sx)
            if "cy" in node.attrib:
                node.attrib["cy"] = _scaled_int(node.attrib["cy"], sy)


def clone_slide_from_presentation(prs: Presentation, source_pptx_path: str, source_slide_index0: int):
    source_prs = Presentation(source_pptx_path)
    source_slide = source_prs.slides[source_slide_index0]
    layout = prs.slide_layouts[_choose_blank_layout_index(prs)]
    new_slide = prs.slides.add_slide(layout)

    # Оставляем служебные узлы spTree (nvGrpSpPr/grpSpPr), удаляем только реальные shape-элементы.
    spTree = new_slide.shapes._spTree
    removable_suffixes = ('}sp', '}pic', '}graphicFrame', '}grpSp', '}cxnSp')
    for el in list(spTree):
        tag = el.tag.lower()
        if tag.endswith('}extlst') or tag.endswith('}nvgrpsppr') or tag.endswith('}grpsppr'):
            continue
        if tag.endswith(removable_suffixes):
            try:
                spTree.remove(el)
            except Exception:
                pass

    _remap_and_copy_shapes(new_slide, source_slide, copy_background=True, skip_background_like=False)
    return new_slide


def _remap_and_copy_shapes(target_slide, source_slide, *, copy_background: bool = False, skip_background_like: bool = False):
    rid_map: Dict[str, str] = {}
    src_w, src_h = _slide_size(source_slide)
    dst_w, dst_h = _slide_size(target_slide)
    sx = (float(dst_w) / float(src_w)) if src_w and dst_w else 1.0
    sy = (float(dst_h) / float(src_h)) if src_h and dst_h else 1.0
    for rel in source_slide.part.rels.values():
        if rel.reltype in {RT.SLIDE_LAYOUT, RT.NOTES_SLIDE}:
            continue
        try:
            if getattr(rel, "is_external", False):
                new_rid = target_slide.part.relate_to_external(rel.target_ref, rel.reltype)
            else:
                new_rid = target_slide.part.relate_to(rel.target_part, rel.reltype)
            rid_map[rel.rId] = new_rid
        except Exception:
            continue

    if copy_background:
        try:
            src_bg = source_slide._element.xpath(".//p:cSld/p:bg", namespaces=source_slide._element.nsmap)
            if src_bg:
                dst_cSld = target_slide._element.xpath(".//p:cSld", namespaces=target_slide._element.nsmap)[0]
                for old in dst_cSld.xpath("./p:bg", namespaces=target_slide._element.nsmap):
                    dst_cSld.remove(old)
                dst_cSld.insert(0, deepcopy(src_bg[0]))
        except Exception:
            pass

    rid_re = re.compile(r"^rId\d+$")

    def scrub_broken_rids(new_el):
        for node in new_el.iter():
            for k, v in list(node.attrib.items()):
                if isinstance(v, str) and rid_re.match(v) and v not in rid_map:
                    del node.attrib[k]

    def _is_full_slide_background_like(shape):
        if not skip_background_like:
            return False
        try:
            if getattr(shape, 'has_text_frame', False):
                txt = (shape.text_frame.text or '').strip()
                if txt:
                    return False
            w = int(getattr(shape, 'width', 0) or 0)
            h = int(getattr(shape, 'height', 0) or 0)
            l = int(getattr(shape, 'left', 0) or 0)
            t = int(getattr(shape, 'top', 0) or 0)
            prs = source_slide.part.package.presentation_part.presentation
            sw = int(prs.slide_width)
            sh = int(prs.slide_height)
            cover = (w * h) / max(1, sw * sh)
            return cover >= 0.85 and l <= int(sw * 0.03) and t <= int(sh * 0.03)
        except Exception:
            return False

    spTree = target_slide.shapes._spTree
    src_spTree = source_slide.shapes._spTree
    src_children = []
    allowed_suffixes = ('}sp', '}pic', '}graphicframe', '}grpsp', '}cxnsp')
    for el in list(src_spTree):
        tag = el.tag.lower()
        if tag.endswith('}extlst'):
            continue
        if not tag.endswith(allowed_suffixes):
            continue
        src_children.append(el)

    src_shapes = list(source_slide.shapes)
    for idx, el in enumerate(src_children):
        shape = src_shapes[idx] if idx < len(src_shapes) else None
        try:
            if shape is not None and _is_full_slide_background_like(shape):
                continue
        except Exception:
            pass
        new_el = deepcopy(el)
        for node in new_el.iter():
            for k, v in list(node.attrib.items()):
                if isinstance(v, str) and v in rid_map:
                    node.attrib[k] = rid_map[v]
        _scale_copied_shape_xml(new_el, sx, sy)
        # Для exact-reference важнее не потерять shape, чем агрессивно чистить rId.
        try:
            spTree.append(new_el)
        except Exception:
            try:
                spTree.insert(len(spTree), new_el)
            except Exception:
                pass

def overlay_reference_shapes_onto_slide(target_slide, source_pptx_path: str, source_slide_index0: int, *, copy_background: bool = False, skip_background_like: bool = True):
    source_prs = Presentation(source_pptx_path)
    source_slide = source_prs.slides[source_slide_index0]
    _remap_and_copy_shapes(target_slide, source_slide, copy_background=copy_background, skip_background_like=skip_background_like)
    return target_slide


def match_reference_slide(profile: Dict[str, Any], catalog: Optional[List[Dict[str, Any]]] = None) -> Optional[Dict[str, Any]]:
    catalog = catalog if catalog is not None else load_builtin_reference_catalog()
    if not catalog:
        return None
    best = None
    best_score = -10**9
    p_blocks = int(profile.get("block_count") or 1)
    p_img = int(profile.get("image_count") or 0)
    p_bullets = bool(profile.get("is_bullets"))
    p_title_len = int(profile.get("title_len") or 0)
    for entry in catalog:
        score = 0.0
        score -= abs(int(entry.get("text_box_count") or 0) - max(1, p_blocks)) * 1.2
        score -= abs(int(entry.get("image_like_shapes") or 0) - p_img) * 0.9
        score += 0.8 if bool(entry.get("is_bullets_like")) == p_bullets else 0.0
        score -= abs(int(entry.get("title_len") or 0) - p_title_len) / 80.0
        if score > best_score:
            best_score = score
            best = {**entry, "match_score": round(score, 3)}
    return best
