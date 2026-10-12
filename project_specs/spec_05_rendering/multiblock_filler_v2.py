# -*- coding: utf-8 -*-
"""Multi-block filler v2 (patched)

Что исправлено:
- Numeric labels вроде "1 / 2 / 3 / 01 / 02" больше не считаются отдельными карточками.
- Сначала ищутся реальные пары title+body, а уже потом используется fallback-кластеризация.
- Шаблоны вида:
    * 3 stacked cards
    * 3 numbered rows
    * 2 phases / 2 columns
    * 4 conclusions (2x2 grid)
  распознаются заметно стабильнее.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, List, Optional, Tuple
import re


_NUM_RE = re.compile(r"^\s*(?:0?[1-9]|[1-9]\d)\s*$")


def _bbox(sh: Any) -> Tuple[int, int, int, int]:
    return (
        int(getattr(sh, "left", 0) or 0),
        int(getattr(sh, "top", 0) or 0),
        int(getattr(sh, "width", 0) or 0),
        int(getattr(sh, "height", 0) or 0),
    )


def _area(sh: Any) -> int:
    try:
        return int(getattr(sh, "width", 0) or 0) * int(getattr(sh, "height", 0) or 0)
    except Exception:
        return 0


def _safe_text(sh: Any) -> str:
    try:
        if not getattr(sh, "has_text_frame", False):
            return ""
        return " ".join((sh.text_frame.text or "").split()).strip()
    except Exception:
        return ""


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


def _looks_like_number_label(sh: Any) -> bool:
    txt = _safe_text(sh)
    if not txt or not _NUM_RE.match(txt):
        return False
    w = int(getattr(sh, "width", 0) or 0)
    h = int(getattr(sh, "height", 0) or 0)
    return w > 0 and h > 0


def _is_probably_small_label(sh: Any, slide_w: int, slide_h: int) -> bool:
    txt = _safe_text(sh)
    w = int(getattr(sh, "width", 0) or 0)
    h = int(getattr(sh, "height", 0) or 0)

    if _looks_like_number_label(sh) and w <= int(slide_w * 0.12) and h <= int(slide_h * 0.12):
        return True
    if txt and len(txt) <= 3 and w <= int(slide_w * 0.10) and h <= int(slide_h * 0.10):
        return True
    return False


@dataclass
class CardGroup:
    title_shape: Any
    body_shape: Optional[Any]
    left: int
    top: int
    area_sum: int


def _candidate_shapes(text_shapes: List[Any], slide_w: int, slide_h: int) -> List[Any]:
    cands = [s for s in text_shapes if getattr(s, "has_text_frame", False)]
    cands = [s for s in cands if _safe_text(s)]
    if not cands:
        return []

    areas = [_area(s) for s in cands]
    mx = max(areas) if areas else 0

    kept = []
    for s in cands:
        a = _area(s)
        h = int(getattr(s, "height", 0) or 0)
        if _is_probably_small_label(s, slide_w, slide_h):
            continue
        if a < int(mx * 0.04) and h < int(slide_h * 0.06):
            continue
        kept.append(s)

    uniq = []
    seen = set()
    for s in kept:
        key = id(getattr(s, "_element", s))
        if key in seen:
            continue
        seen.add(key)
        uniq.append(s)
    return uniq


def _pair_score(title_shape: Any, body_shape: Any, slide_w: int, slide_h: int) -> float:
    tbb = _bbox(title_shape)
    bbb = _bbox(body_shape)

    overlap = _h_overlap_ratio(tbb, bbb)
    if overlap < 0.55:
        return -999.0

    gap = _v_gap(tbb, bbb)
    if gap > int(slide_h * 0.14):
        return -999.0

    ttxt = _safe_text(title_shape)
    btxt = _safe_text(body_shape)

    score = 0.0
    if bbb[1] >= tbb[1]:
        score += 1.0
    score += min(2.0, overlap * 2.0)
    if gap <= int(slide_h * 0.08):
        score += 0.6
    if _area(body_shape) >= int(_area(title_shape) * 1.05):
        score += 1.0
    if len(ttxt) <= max(60, len(btxt)):
        score += 0.8
    if int(getattr(body_shape, "height", 0) or 0) >= int(getattr(title_shape, "height", 0) or 0):
        score += 0.5
    if _looks_like_number_label(title_shape):
        score -= 6.0
    if len(ttxt) <= 4 and int(getattr(title_shape, "width", 0) or 0) <= int(slide_w * 0.14):
        score -= 2.5
    return score


def _pairwise_groups(cands: List[Any], slide_w: int, slide_h: int, max_cards: int) -> List[CardGroup]:
    if len(cands) < 2:
        return []

    order = sorted(
        cands,
        key=lambda s: (
            int(getattr(s, "top", 0) or 0),
            int(getattr(s, "left", 0) or 0),
            -_area(s),
        ),
    )

    used = set()
    groups: List[CardGroup] = []

    for i, sh in enumerate(order):
        key_i = id(getattr(sh, "_element", sh))
        if key_i in used:
            continue

        best_j = None
        best_score = -999.0
        for j, other in enumerate(order):
            if i == j:
                continue
            key_j = id(getattr(other, "_element", other))
            if key_j in used:
                continue
            if int(getattr(other, "top", 0) or 0) < int(getattr(sh, "top", 0) or 0):
                continue
            sc = _pair_score(sh, other, slide_w, slide_h)
            if sc > best_score:
                best_score = sc
                best_j = j

        if best_j is None or best_score < 2.2:
            continue

        body = order[best_j]
        used.add(key_i)
        used.add(id(getattr(body, "_element", body)))

        groups.append(
            CardGroup(
                title_shape=sh,
                body_shape=body,
                left=min(int(getattr(sh, "left", 0) or 0), int(getattr(body, "left", 0) or 0)),
                top=min(int(getattr(sh, "top", 0) or 0), int(getattr(body, "top", 0) or 0)),
                area_sum=_area(sh) + _area(body),
            )
        )

        if len(groups) >= max_cards:
            break

    groups.sort(key=lambda g: (g.top, g.left))
    return groups


def group_text_shapes_into_cards(text_shapes: List[Any], slide_w: int, slide_h: int, max_cards: int = 4) -> List[CardGroup]:
    cands = _candidate_shapes(text_shapes, slide_w, slide_h)
    if len(cands) < 2:
        return []

    pair_groups = _pairwise_groups(cands, slide_w, slide_h, max_cards=max_cards)
    if len(pair_groups) >= 2:
        return pair_groups[:max_cards]

    parent = list(range(len(cands)))

    def find(i):
        while parent[i] != i:
            parent[i] = parent[parent[i]]
            i = parent[i]
        return i

    def union(i, j):
        ri, rj = find(i), find(j)
        if ri != rj:
            parent[rj] = ri

    bbs = [_bbox(s) for s in cands]
    gap_thr = int(slide_h * 0.12)

    for i in range(len(cands)):
        for j in range(i + 1, len(cands)):
            a, b = bbs[i], bbs[j]
            if _h_overlap_ratio(a, b) < 0.65:
                continue
            if _v_gap(a, b) <= gap_thr:
                union(i, j)

    clusters = {}
    for i in range(len(cands)):
        r = find(i)
        clusters.setdefault(r, []).append(i)

    groups: List[CardGroup] = []
    for idxs in clusters.values():
        shapes = [cands[k] for k in idxs]
        shapes.sort(
            key=lambda s: (
                int(getattr(s, "top", 0) or 0),
                int(getattr(s, "left", 0) or 0),
                -_area(s),
            )
        )

        title_shape = None
        body_shape = None
        if len(shapes) >= 2:
            best_pair = None
            best_score = -999.0
            for i in range(len(shapes)):
                for j in range(len(shapes)):
                    if i == j:
                        continue
                    sc = _pair_score(shapes[i], shapes[j], slide_w, slide_h)
                    if sc > best_score:
                        best_score = sc
                        best_pair = (shapes[i], shapes[j])
            if best_pair and best_score >= 2.2:
                title_shape, body_shape = best_pair

        if title_shape is None:
            title_shape = shapes[0]
        if body_shape is None and len(shapes) >= 2:
            rest = [s for s in shapes if s is not title_shape]
            rest.sort(key=lambda s: (-_area(s), int(getattr(s, "top", 0) or 0)))
            body_shape = rest[0] if rest else None

        if body_shape is None and _is_probably_small_label(title_shape, slide_w, slide_h):
            continue

        groups.append(
            CardGroup(
                title_shape=title_shape,
                body_shape=body_shape,
                left=min(int(getattr(s, "left", 0) or 0) for s in shapes),
                top=min(int(getattr(s, "top", 0) or 0) for s in shapes),
                area_sum=sum(_area(s) for s in shapes),
            )
        )

    def group_rank(g: CardGroup):
        bonus = 10**13 if g.body_shape is not None else 0
        penalty = 10**13 if (g.body_shape is None and _is_probably_small_label(g.title_shape, slide_w, slide_h)) else 0
        return bonus + g.area_sum - penalty

    groups.sort(key=group_rank, reverse=True)
    groups = groups[:max_cards]
    groups.sort(key=lambda g: (g.top, g.left))
    return groups


def split_block_to_card_parts(block: str) -> Tuple[str, str, bool]:
    """Return (card_title, card_body, body_is_bullets)."""
    raw = (block or "").strip()
    if not raw:
        return "", "", False

    bullet_lines = [
        re.sub(r"^\s*([•\-*]|\d+[\.)])\s+", "", l).strip()
        for l in raw.splitlines()
        if l.strip() and re.match(r"^\s*([•\-*]|\d+[\.)])\s+", l)
    ]
    if bullet_lines:
        title = bullet_lines[0]
        body_items = bullet_lines[1:]
        body = "\n".join(body_items)
        if len(title) > 64:
            title = title[:63].rstrip() + "…"
        return title, body, bool(body_items)

    for sep in (":", " — ", " – ", " - "):
        if sep in raw and raw.index(sep) < 70:
            a, b = raw.split(sep, 1)
            title = a.strip()
            body = b.strip()
            if len(title) > 64:
                title = " ".join(title.split()[:8]).strip()
            return title, body, False

    sents = [
        s.strip()
        for s in re.split(r"(?<=[\.!?])\s+", re.sub(r"\s+", " ", raw))
        if s.strip()
    ]
    if sents:
        title = sents[0]
        if len(title) > 64:
            title = " ".join(title.split()[:8]).strip()
        body = " ".join(sents[1:]).strip()
        return title, body, False

    title = raw
    if len(title) > 64:
        title = " ".join(title.split()[:8]).strip()
    return title, "", False
