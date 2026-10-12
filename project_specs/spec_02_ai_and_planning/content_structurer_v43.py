# -*- coding: utf-8 -*-
"""Rule-based content structuring for multi-block template slides (v4.3).

Goal: if a chosen slide has 2/3/4 visual text blocks (cards/steps/columns),
try to split a monolithic content/bullet text to fill all blocks instead of only one.
"""
from __future__ import annotations
from typing import Any, Dict, List
import math
import re

_BULLET_RE = re.compile(r"^\s*(?:[•\-*]|\d+[\)\.]|[A-Za-zА-Яа-яЁё]\))\s+")
_SPLIT_SENT_RE = re.compile(r"(?<=[\.!\?])\s+")


def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "").strip())


def _clean_bullet_prefix(line: str) -> str:
    return _BULLET_RE.sub("", (line or "").strip()).strip()


def extract_lines_from_info(info: Dict[str, Any]) -> List[str]:
    bullets = info.get("bullets") if isinstance(info.get("bullets"), list) else []
    bullets = [str(x).strip() for x in bullets if str(x).strip()]
    if bullets:
        return [_clean_bullet_prefix(x) for x in bullets if _clean_bullet_prefix(x)]
    content = (info.get("content") or "").strip()
    if not content:
        return []
    raw_lines = [x.strip() for x in content.splitlines() if x.strip()]
    if len(raw_lines) >= 2 and sum(1 for x in raw_lines if len(x) >= 12) >= 2:
        return raw_lines
    # Try sentence split for long paragraph
    text = _norm(content)
    if not text:
        return []
    sents = [s.strip() for s in _SPLIT_SENT_RE.split(text) if s.strip()]
    if len(sents) >= 2:
        return sents
    return [text]


def split_contiguous(items: List[str], n: int) -> List[List[str]]:
    items = [str(x).strip() for x in items if str(x).strip()]
    if not items:
        return []
    n = max(1, min(int(n or 1), len(items)))
    if n == 1:
        return [items]
    base = len(items) // n
    rem = len(items) % n
    out: List[List[str]] = []
    pos = 0
    for i in range(n):
        take = base + (1 if i < rem else 0)
        if take <= 0:
            continue
        out.append(items[pos:pos+take])
        pos += take
    return [x for x in out if x]


def split_text_to_parts(text: str, n: int) -> List[str]:
    t = (text or "").strip()
    if not t:
        return []
    n = max(1, int(n or 1))
    if n == 1:
        return [t]
    paras = [p.strip() for p in re.split(r"\n\s*\n", t) if p.strip()]
    if len(paras) >= n:
        return ["\n\n".join(chunk) for chunk in split_contiguous(paras, n)]
    lines = [x.strip() for x in t.splitlines() if x.strip()]
    if len(lines) >= n:
        return ["\n".join(chunk) for chunk in split_contiguous(lines, n)]
    sents = [s.strip() for s in _SPLIT_SENT_RE.split(_norm(t)) if s.strip()]
    if len(sents) >= n:
        return [" ".join(chunk) for chunk in split_contiguous(sents, n)]
    # fallback hard split by chars preserving order
    target = max(1, math.ceil(len(t) / float(n)))
    out: List[str] = []
    cur = ""
    for token in t.split():
        cand = (cur + " " + token).strip()
        if cur and len(cand) > target and len(out) < n - 1:
            out.append(cur)
            cur = token
        else:
            cur = cand
    if cur:
        out.append(cur)
    return [x for x in out if x]


def build_blocks_for_layout(info: Dict[str, Any], target_blocks: int) -> List[str]:
    """Return up to target_blocks textual chunks for a multi-block layout.

    Priority:
    1) structured_content if already present
    2) bullets split across blocks
    3) content split by paragraphs/sentences
    """
    target_blocks = max(1, min(int(target_blocks or 1), 6))
    if target_blocks <= 1:
        return []

    structured = info.get("structured_content") if isinstance(info.get("structured_content"), list) else []
    structured = [str(x).strip() for x in structured if str(x).strip()]
    if len(structured) >= 2:
        blocks = structured[:target_blocks]
        if len(blocks) < target_blocks and blocks:
            # pad by splitting the last block if obviously too long
            last = blocks[-1]
            extra = split_text_to_parts(last, target_blocks - len(blocks) + 1)
            if len(extra) >= 2:
                blocks = blocks[:-1] + extra
        return [b for b in blocks[:target_blocks] if b.strip()]

    bullets = info.get("bullets") if isinstance(info.get("bullets"), list) else []
    bullets = [_clean_bullet_prefix(str(x)) for x in bullets if str(x).strip()]
    bullets = [b for b in bullets if b]
    if bullets:
        chunks = split_contiguous(bullets, min(target_blocks, len(bullets)))
        return ["\n".join(chunk) for chunk in chunks if chunk]

    content = (info.get("content") or "").strip()
    if not content:
        return []
    # If content already resembles list with delimiters/semicolons, split first
    parts = [p.strip(" ;—–-") for p in re.split(r"[;•]\s+", content) if p.strip()]
    if len(parts) >= 2:
        chunks = split_contiguous(parts, min(target_blocks, len(parts)))
        return ["\n".join(chunk) for chunk in chunks if chunk]

    return [p for p in split_text_to_parts(content, target_blocks) if p.strip()]
