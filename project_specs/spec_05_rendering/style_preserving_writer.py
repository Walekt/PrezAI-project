# -*- coding: utf-8 -*-
from __future__ import annotations

"""Style preserving text writer (v4.4)

Key goals:
- Write into existing shapes (placeholders or textboxes) without destroying their style.
- Preserve paragraph-level and run-level formatting by copying from an anchor paragraph/run.
- Fit text to shape using Text Fit Engine v2 (heuristic) rather than relying only on PPT auto-size.

This module is intentionally pragmatic: it focuses on the properties that matter
most for visual fidelity (font family, size, color, alignment).
"""

from dataclasses import dataclass
from typing import Any, List, Optional, Tuple
import re

from pptx.enum.text import MSO_AUTO_SIZE
from pptx.util import Pt
from pptx.dml.color import RGBColor

from project_specs.spec_05_rendering.text_fit_engine_v2 import FitConfig, fit_lines_to_shape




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


def _copy_font(dst, src):
    if dst is None or src is None:
        return
    for attr in ("name", "size", "bold", "italic", "underline", "language_id"):
        try:
            v = getattr(src, attr)
            if v is not None:
                setattr(dst, attr, v)
        except Exception:
            pass
    try:
        if getattr(src.color, "rgb", None) is not None:
            dst.color.rgb = src.color.rgb
    except Exception:
        pass
    try:
        if getattr(src.color, "theme_color", None) is not None:
            dst.color.theme_color = src.color.theme_color
    except Exception:
        pass
    try:
        if getattr(src.color, "brightness", None) is not None:
            dst.color.brightness = src.color.brightness
    except Exception:
        pass


def _copy_par(dst, src):
    if dst is None or src is None:
        return
    for attr in ("alignment", "level", "line_spacing", "space_before", "space_after"):
        try:
            v = getattr(src, attr)
            if v is not None:
                setattr(dst, attr, v)
        except Exception:
            pass
    try:
        _copy_font(dst.font, src.font)
    except Exception:
        pass


@dataclass
class TextFitPolicy:
    min_pt_title: int = 14
    min_pt_body: int = 8
    max_pt_title: int = 44
    max_pt_body: int = 32
    max_title_chars: int = 120
    max_title_words: int = 14


def normalize_title_text(text: str, policy: Optional[TextFitPolicy] = None) -> str:
    policy = policy or TextFitPolicy()
    t = re.sub(r"\s+", " ", (text or "").strip())
    if not t:
        return ""
    words = t.split(" ")
    if len(words) > policy.max_title_words or len(t) > policy.max_title_chars:
        parts = re.split(r"(?<=[.!?])\s+|\s+[—–-]\s+|:\s+", t)
        first = (parts[0] or "").strip()
        if 8 <= len(first) <= policy.max_title_chars:
            t = first
        else:
            picked: List[str] = []
            cur_len = 0
            for w in words:
                add_len = len(w) if not picked else len(w) + 1
                if picked and (len(picked) >= policy.max_title_words or cur_len + add_len > policy.max_title_chars):
                    break
                picked.append(w)
                cur_len += add_len
            t = " ".join(picked).strip() or first or t
    return t


def _extract_base_pt(anchor_par, anchor_run) -> Optional[int]:
    try:
        if anchor_run is not None and anchor_run.font.size is not None:
            return int(round(float(anchor_run.font.size.pt)))
    except Exception:
        pass
    try:
        if anchor_par is not None and anchor_par.font.size is not None:
            return int(round(float(anchor_par.font.size.pt)))
    except Exception:
        pass
    return None


def _set_uniform_size(tf: Any, pt_val: int) -> None:
    for p in tf.paragraphs:
        try:
            p.font.size = Pt(pt_val)
        except Exception:
            pass
        for r in getattr(p, "runs", []) or []:
            try:
                r.font.size = Pt(pt_val)
            except Exception:
                pass


def _normalize_block_text(text: str) -> str:
    raw = str(text or "").replace("\r\n", "\n").replace("\r", "\n")
    raw = re.sub(r"\n{3,}", "\n\n", raw)
    parts = [ln.strip() for ln in raw.split("\n")]
    while parts and not parts[0]:
        parts.pop(0)
    while parts and not parts[-1]:
        parts.pop()
    return "\n".join(parts).strip()


def _normalize_lines(lines: Optional[List[str]], text: str = "", bullets: bool = False) -> List[str]:
    if lines is None:
        raw = _normalize_block_text(text)
        if bullets or _looks_like_marked_list_text(raw):
            out = _split_inline_list_markers(raw)
            if not out:
                out = [
                    _strip_list_marker(l).strip()
                    for l in raw.splitlines()
                    if l.strip()
                ]
            out = [l for l in out if l]
        else:
            out = [l.strip() for l in raw.splitlines() if l.strip()]
    else:
        out = []
        for x in lines:
            chunk = _normalize_block_text(str(x))
            if not chunk:
                continue
            if bullets or _looks_like_marked_list_text(chunk):
                parts = _split_inline_list_markers(chunk)
                if parts:
                    out.extend(parts)
                    continue
            out.extend([ln.strip() for ln in chunk.splitlines() if ln.strip()])
    return out or [""]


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



def _font_color_spec(font: Any) -> tuple:
    if font is None:
        return ("rgb", RGBColor(0, 0, 0), None)
    try:
        rgb = getattr(font.color, "rgb", None)
        if rgb is not None:
            return ("rgb", rgb, None)
    except Exception:
        pass
    try:
        theme = getattr(font.color, "theme_color", None)
        if theme is not None:
            brightness = None
            try:
                brightness = getattr(font.color, "brightness", None)
            except Exception:
                brightness = None
            return ("theme", theme, brightness)
    except Exception:
        pass
    return ("rgb", RGBColor(0, 0, 0), None)


def _apply_font_color_spec(font: Any, spec: tuple) -> None:
    if font is None:
        return
    mode, value, brightness = spec
    try:
        if mode == "theme":
            font.color.theme_color = value
            if brightness is not None:
                try:
                    font.color.brightness = brightness
                except Exception:
                    pass
        else:
            font.color.rgb = value
    except Exception:
        try:
            font.color.rgb = RGBColor(0, 0, 0)
        except Exception:
            pass


def _force_uniform_text_color(tf: Any, anchor_par: Any, anchor_run: Any) -> None:
    """Делает цвет всех paragraphs/runs одинаковым.

    PowerPoint-шаблоны нередко хранят разные цвета на разных placeholder
    paragraphs. После записи нескольких строк это давало эффект: первая строка
    чёрная, вторая белая. Берём цвет первого anchor-run/paragraph и применяем ко
    всему вставленному тексту. Если цвета в шаблоне нет — используем чёрный.
    """
    spec = _font_color_spec(getattr(anchor_run, "font", None) if anchor_run is not None else None)
    if anchor_run is None and anchor_par is not None:
        spec = _font_color_spec(getattr(anchor_par, "font", None))
    for p in list(getattr(tf, "paragraphs", []) or []):
        try:
            _apply_font_color_spec(p.font, spec)
        except Exception:
            pass
        for r in list(getattr(p, "runs", []) or []):
            try:
                _apply_font_color_spec(r.font, spec)
            except Exception:
                pass


def write_text_preserve_style(
    shape: Any,
    text: str = "",
    lines: Optional[List[str]] = None,
    bullets: bool = False,
    is_title: bool = False,
    policy: Optional[TextFitPolicy] = None,
    enable_auto_fit: bool = False,
) -> None:
    """Write text into an existing shape while preserving its style as much as possible."""
    policy = policy or TextFitPolicy()
    if not getattr(shape, "has_text_frame", False):
        return

    tf = shape.text_frame
    p_anchor = tf.paragraphs[0] if getattr(tf, "paragraphs", None) else None
    r_anchor = None
    try:
        if p_anchor is not None and p_anchor.runs:
            r_anchor = p_anchor.runs[0]
    except Exception:
        r_anchor = None

    base_pt = _extract_base_pt(p_anchor, r_anchor)
    lines = _normalize_lines(lines, text=text, bullets=bullets)

    if is_title:
        bullets = False
        lines = [normalize_title_text(" ".join(lines).strip(), policy=policy) or ""]

    try:
        tf.word_wrap = True
    except Exception:
        pass
    try:
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE if enable_auto_fit else MSO_AUTO_SIZE.NONE
    except Exception:
        pass

    def _ensure_run(par):
        try:
            if par.runs:
                return par.runs[0]
        except Exception:
            pass
        try:
            rr = par.add_run()
            if r_anchor is not None:
                _copy_font(rr.font, r_anchor.font)
            elif p_anchor is not None:
                _copy_font(rr.font, p_anchor.font)
            return rr
        except Exception:
            return None

    def _apply_style(par):
        _copy_par(par, p_anchor)
        if bullets:
            try:
                par.level = 0 if p_anchor is None else (p_anchor.level or 0)
            except Exception:
                pass
        try:
            if r_anchor is not None and getattr(par, "runs", None):
                for rr in par.runs:
                    _copy_font(rr.font, r_anchor.font)
        except Exception:
            pass

    try:
        tf.paragraphs[0]
    except Exception:
        return

    paras = list(getattr(tf, "paragraphs", []) or [])
    while len(paras) < len(lines):
        try:
            paras.append(tf.add_paragraph())
        except Exception:
            break

    for idx, line in enumerate(lines):
        if idx >= len(paras):
            break
        p = paras[idx]
        _apply_style(p)
        r = _ensure_run(p)
        if r is not None:
            try:
                r.text = line
            except Exception:
                try:
                    p.text = line
                except Exception:
                    pass
        else:
            try:
                p.text = line
            except Exception:
                pass
        try:
            for rr in p.runs[1:]:
                rr.text = ""
        except Exception:
            pass

    for j in range(len(lines), len(paras)):
        p = paras[j]
        try:
            _apply_style(p)
            r = _ensure_run(p)
            if r is not None:
                r.text = ""
                for rr in p.runs[1:]:
                    rr.text = ""
            else:
                p.text = ""
        except Exception:
            pass
    _remove_extra_tf_paragraphs(tf, len(lines))

    cfg = FitConfig(
        min_pt=policy.min_pt_title if is_title else policy.min_pt_body,
        max_pt=policy.max_pt_title if is_title else policy.max_pt_body,
    )
    if base_pt is not None:
        cfg.max_pt = max(cfg.min_pt, min(cfg.max_pt, int(round(base_pt * (1.10 if is_title else 1.05)))))

    fit = fit_lines_to_shape(shape, lines, bullets=bullets, base_pt=base_pt, cfg=cfg)
    _set_uniform_size(tf, int(fit.font_pt))
    _force_uniform_text_color(tf, p_anchor, r_anchor)


def split_long_title_to_title_and_lead(title: str, policy: Optional[TextFitPolicy] = None) -> Tuple[str, str]:
    policy = policy or TextFitPolicy()
    t = re.sub(r"\s+", " ", (title or "").strip())
    if not t:
        return "", ""
    short = normalize_title_text(t, policy=policy)
    if short == t:
        return short, ""
    base = short
    tail = t[len(base):].strip(" .,:;—–-")
    if tail and len(tail) < 12:
        tail = ""
    return short, tail
