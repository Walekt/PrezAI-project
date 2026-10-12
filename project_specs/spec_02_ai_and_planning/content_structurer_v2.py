# -*- coding: utf-8 -*-
"""Content Structurer v2 (v4.4)

Rule-based splitter that converts a single content blob / bullets into 2..4 blocks
for multi-block slide layouts.

Inputs:
- slide info dict: may contain content, bullets, structured_content
- desired number of blocks (from layout profile)

Outputs:
- list[str] blocks where each block is either:
  - plain text (paragraphs)
  - bullets as lines starting with "• " (so downstream can detect)

Design goals:
- preserve original order
- balanced block lengths
- avoid empty blocks
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from math import ceil
from typing import Any, Dict, List, Optional, Tuple


def _clean_ws(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip())


def _split_paragraphs(text: str) -> List[str]:
    t = (text or "").strip()
    if not t:
        return []
    paras = [p.strip() for p in re.split(r"\n\s*\n", t) if p.strip()]
    return paras


def _split_sentences(text: str) -> List[str]:
    t = _clean_ws(text)
    if not t:
        return []
    sents = [s.strip() for s in re.split(r"(?<=[\.!?])\s+", t) if s.strip()]
    return sents


def _balanced_group(items: List[str], n: int) -> List[List[str]]:
    if n <= 1:
        return [items]
    items = [x for x in items if (x or "").strip()]
    if not items:
        return [[] for _ in range(n)]
    n = max(1, min(n, len(items)))

    # Greedy balance by current total length
    groups: List[List[str]] = [[] for _ in range(n)]
    lens = [0 for _ in range(n)]
    for it in items:
        i = min(range(n), key=lambda k: lens[k])
        groups[i].append(it)
        lens[i] += len(it)

    # Keep order: groups are balanced but may reorder semantics; to preserve order,
    # do contiguous split if items are paragraphs/sentences.
    return groups


def _contiguous_split(items: List[str], n: int) -> List[List[str]]:
    items = [x for x in items if (x or "").strip()]
    if n <= 1 or len(items) <= 1:
        return [items]
    n = max(1, min(n, len(items)))
    total = sum(len(x) for x in items)
    target = max(1, total // n)

    out: List[List[str]] = []
    buf: List[str] = []
    cur = 0
    for it in items:
        if buf and cur + len(it) > target and len(out) < n - 1:
            out.append(buf)
            buf = [it]
            cur = len(it)
        else:
            buf.append(it)
            cur += len(it)
    if buf:
        out.append(buf)

    # ensure size n by merging or padding
    while len(out) < n:
        out.append([])
    if len(out) > n:
        tail = []
        for g in out[n-1:]:
            tail.extend(g)
        out = out[: n - 1] + [tail]
    return out


def split_bullets_to_blocks(bullets: List[str], n: int) -> List[str]:
    bl = [re.sub(r"^\s*([•\-*]|\d+[\.)])\s+", "", (b or "")).strip() for b in (bullets or []) if (b or "").strip()]
    if not bl:
        return []
    # For bullets we want to *use all blocks* when template expects 2/3/4 cards.
    # Length-based splitting may return fewer than n groups for short bullets.
    # So we do a count-balanced contiguous split (preserves order and yields up to n groups).
    n = max(1, min(int(n or 1), len(bl)))
    base = len(bl) // n
    rem = len(bl) % n
    groups = []
    i = 0
    for k in range(n):
        take = base + (1 if k < rem else 0)
        if take <= 0:
            continue
        groups.append(bl[i : i + take])
        i += take
    out = []
    for g in groups:
        if not g:
            continue
        out.append("\n".join(["• " + x for x in g]))
    return out


def split_text_to_blocks(text: str, n: int) -> List[str]:
    t = (text or "").strip()
    if not t:
        return []

    paras = _split_paragraphs(t)
    if len(paras) >= n:
        groups = _contiguous_split(paras, n)
        return ["\n\n".join(g).strip() for g in groups if "\n\n".join(g).strip()]

    sents = _split_sentences(t)
    if len(sents) >= n:
        groups = _contiguous_split(sents, n)
        return [" ".join(g).strip() for g in groups if " ".join(g).strip()]

    # Fallback: split by length
    step = int(ceil(len(t) / float(n)))
    out = []
    for i in range(0, len(t), step):
        part = t[i : i + step].strip()
        if part:
            out.append(part)
    return out


def build_blocks_for_layout(info: Dict[str, Any], target_blocks: int) -> List[str]:
    """Return up to target_blocks blocks."""
    target_blocks = max(1, min(4, int(target_blocks or 1)))

    structured = info.get("structured_content")
    if isinstance(structured, list):
        sc = [str(x).strip() for x in structured if str(x).strip()]
        if len(sc) >= 2:
            # Normalize to target_blocks
            if len(sc) == target_blocks:
                return sc
            if len(sc) > target_blocks:
                head = sc[: target_blocks - 1]
                tail = "\n\n".join(sc[target_blocks - 1 :]).strip()
                return head + ([tail] if tail else [])
            # len(sc) < target_blocks: don't pad empties
            return sc

    bullets = info.get("bullets")
    if isinstance(bullets, list) and bullets:
        blocks = split_bullets_to_blocks(bullets, target_blocks)
        if len(blocks) >= 2:
            return blocks

    content = (info.get("content") or "").strip()
    if content:
        blocks = split_text_to_blocks(content, target_blocks)
        if len(blocks) >= 2:
            return blocks[:target_blocks]

    return []
