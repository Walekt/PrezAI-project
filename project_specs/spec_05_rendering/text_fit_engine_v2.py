# -*- coding: utf-8 -*-
"""Text Fit Engine v2

python-pptx does not provide reliable text overflow measurement, so this module
uses a conservative geometric + typography approximation to choose a font size
that is likely to fit into a given shape.

Goals (v4.4):
- Stable fit across different templates
- Separate policies for title vs body
- Fallback policies when even min font size does not fit

This is intentionally heuristic; it is designed to be predictable rather than
perfectly accurate.
"""

from __future__ import annotations

from dataclasses import dataclass
from math import ceil
from typing import Any, List, Optional, Tuple

EMU_PER_INCH = 914400
PT_PER_INCH = 72.0


@dataclass
class FitConfig:
    min_pt: int = 12
    max_pt: int = 32
    # Default is slightly conservative; lowered vs v4.4 initial to reduce false-overflow.
    line_spacing: float = 1.12
    # Margins in inches (fallback when text_frame margins are not available)
    margin_left_in: float = 0.12
    margin_right_in: float = 0.12
    margin_top_in: float = 0.10
    margin_bottom_in: float = 0.10
    # Average character width multiplier: char_width ~= k * font_pt
    # Slightly smaller => more chars per line => fewer false-overflow cases
    char_width_k: float = 0.52
    # Bullets reduce effective width
    bullet_width_penalty: float = 0.88


@dataclass
class FitResult:
    font_pt: int
    lines: List[str]
    overflow: bool
    overflow_text: str = ""


def _emu_to_in(x: int) -> float:
    return float(x) / EMU_PER_INCH


def _shape_inner_box_in(shape: Any, cfg: FitConfig) -> Tuple[float, float]:
    """Return (inner_width_in, inner_height_in)."""
    w_in = _emu_to_in(int(getattr(shape, "width", 0) or 0))
    h_in = _emu_to_in(int(getattr(shape, "height", 0) or 0))

    # Prefer real text frame margins when possible
    ml = cfg.margin_left_in
    mr = cfg.margin_right_in
    mt = cfg.margin_top_in
    mb = cfg.margin_bottom_in

    # IMPORTANT: margins may legitimately be 0 EMU.
    # Previous code used `... or fallback`, which mistakenly replaced 0 with fallback,
    # shrinking the inner box and causing premature overflow/truncation.
    try:
        if getattr(shape, "has_text_frame", False):
            tf = shape.text_frame

            def _get_margin(name: str, fallback: float) -> float:
                try:
                    v = getattr(tf, name, None)
                    if v is None:
                        return fallback
                    return _emu_to_in(int(v))
                except Exception:
                    return fallback

            ml = _get_margin("margin_left", ml)
            mr = _get_margin("margin_right", mr)
            mt = _get_margin("margin_top", mt)
            mb = _get_margin("margin_bottom", mb)
    except Exception:
        pass

    inner_w = max(0.4, w_in - ml - mr)
    inner_h = max(0.2, h_in - mt - mb)
    return inner_w, inner_h


def _estimate_lines_for_text(lines: List[str], inner_w_in: float, font_pt: int, cfg: FitConfig, bullets: bool) -> int:
    width_pt = inner_w_in * PT_PER_INCH
    eff_width_pt = width_pt * (cfg.bullet_width_penalty if bullets else 1.0)
    char_w = max(1.0, cfg.char_width_k * float(font_pt))
    chars_per_line = max(8, int(eff_width_pt / char_w))

    total_lines = 0
    for ln in lines:
        ln = (ln or "").strip()
        if not ln:
            total_lines += 1
            continue
        # Very long words can break assumptions; treat as a little worse
        longest_word = max((len(w) for w in ln.split()), default=0)
        penalty = 1.0
        if longest_word > chars_per_line:
            penalty = 1.25
        total_lines += int(ceil((len(ln) / float(chars_per_line)) * penalty))
    return max(1, total_lines)


def _estimate_height_needed_in(lines: List[str], shape: Any, font_pt: int, cfg: FitConfig, bullets: bool) -> float:
    inner_w, inner_h = _shape_inner_box_in(shape, cfg)
    total_lines = _estimate_lines_for_text(lines, inner_w, font_pt, cfg, bullets)

    # Base line height in inches
    line_h_in = (float(font_pt) * cfg.line_spacing) / PT_PER_INCH

    # Paragraph spacing (rough) from the first paragraph if available
    extra_in = 0.0
    try:
        if getattr(shape, "has_text_frame", False):
            tf = shape.text_frame
            if getattr(tf, "paragraphs", None):
                p0 = tf.paragraphs[0]
                # space_before/after are length objects; .pt is available sometimes
                sb = getattr(p0, "space_before", None)
                sa = getattr(p0, "space_after", None)
                if sb is not None and getattr(sb, "pt", None) is not None:
                    extra_in += float(sb.pt) / PT_PER_INCH
                if sa is not None and getattr(sa, "pt", None) is not None:
                    extra_in += float(sa.pt) / PT_PER_INCH
    except Exception:
        pass

    needed = total_lines * line_h_in + extra_in
    return needed


def fits_in_shape(lines: List[str], shape: Any, font_pt: int, cfg: FitConfig, bullets: bool) -> bool:
    inner_w, inner_h = _shape_inner_box_in(shape, cfg)
    needed_h = _estimate_height_needed_in(lines, shape, font_pt, cfg, bullets)
    # Tolerance (heuristic). Slightly increased vs initial v4.4 to avoid false overflow.
    return needed_h <= inner_h * 1.06



def fit_lines_to_shape(
    shape: Any,
    lines: List[str],
    bullets: bool,
    base_pt: Optional[int] = None,
    cfg: Optional[FitConfig] = None,
) -> FitResult:
    cfg = cfg or FitConfig()
    clean_lines = [str(x).strip() for x in (lines or []) if str(x).strip()]
    if not clean_lines:
        clean_lines = [""]

    start = int(base_pt or cfg.max_pt)
    start = max(cfg.min_pt, min(cfg.max_pt, start))

    # If it already fits at start, try to grow a bit up to max (only if base_pt was low)
    if fits_in_shape(clean_lines, shape, start, cfg, bullets):
        # we can optionally search upwards to maximize (bounded)
        lo, hi = start, cfg.max_pt
        best = start
        while lo <= hi:
            mid = (lo + hi) // 2
            if fits_in_shape(clean_lines, shape, mid, cfg, bullets):
                best = mid
                lo = mid + 1
            else:
                hi = mid - 1
        return FitResult(font_pt=int(best), lines=clean_lines, overflow=False, overflow_text="")

    # Otherwise search downwards
    lo, hi = cfg.min_pt, start
    best: Optional[int] = None
    while lo <= hi:
        mid = (lo + hi) // 2
        if fits_in_shape(clean_lines, shape, mid, cfg, bullets):
            best = mid
            lo = mid + 1
        else:
            hi = mid - 1

    if best is not None:
        return FitResult(font_pt=int(best), lines=clean_lines, overflow=False, overflow_text="")

    # Even min does not fit

    # shrink-only: return min
    return FitResult(font_pt=int(cfg.min_pt), lines=clean_lines, overflow=True, overflow_text="")
