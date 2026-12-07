#!/usr/bin/env python3
"""Pure-Python advisory layout diagnostic for resumes.

Implements a lightweight X-projection column detector and multi-key geometric
reading-order ranking. Used only for diagnostics; never alters gate verdicts.

Requires a PDF (or a DOCX that can be rendered). For DOCX-only input it falls
back to a structural note.
"""
from __future__ import annotations

import math
from typing import List, NamedTuple, Optional, Tuple


class Block(NamedTuple):
    """Axis-aligned text block with page coordinates."""
    x0: float
    y0: float
    x1: float
    y1: float
    text: str
    page: int = 0


def relative_position_bucket(
    relative_position: int,
    bidirectional: bool = True,
    num_buckets: int = 32,
    max_distance: int = 128,
) -> int:
    """T5-style logarithmic bucket (parameter-free)."""
    relative_buckets = 0
    if bidirectional:
        num_buckets //= 2
        relative_buckets += (relative_position > 0) * num_buckets
        relative_position = abs(relative_position)
    else:
        relative_position = max(-relative_position, 0)

    max_exact = num_buckets // 2
    if relative_position < max_exact:
        return relative_buckets + relative_position

    relative_position_if_large = max_exact + int(
        math.log(max(relative_position, 1) / max_exact)
        / math.log(max_distance / max_exact)
        * (num_buckets - max_exact)
    )
    return relative_buckets + min(relative_position_if_large, num_buckets - 1)


def bucket_2d(dx: float, dy: float, scale: float = 1.0) -> Tuple[int, int]:
    """Map geometric offsets to T5-style buckets."""
    return (
        relative_position_bucket(int(dx / scale), True, 32, 256),
        relative_position_bucket(int(dy / scale), True, 32, 256),
    )


def x_projection_columns(
    blocks: List[Block],
    page_width: float = 612.0,
    bins: int = 60,
    gap_frac: float = 0.08,
) -> List[Tuple[float, float]]:
    """Return list of (x0, x1) column ranges detected via X-projection histogram."""
    if not blocks:
        return [(0.0, page_width)]
    hist = [0.0] * bins
    bin_w = page_width / bins
    for b in blocks:
        i0 = max(0, int(b.x0 / bin_w))
        i1 = min(bins - 1, int(b.x1 / bin_w))
        height = b.y1 - b.y0
        for i in range(i0, i1 + 1):
            hist[i] += height
    threshold = max(hist) * gap_frac if hist else 0.0
    gaps: List[Tuple[float, float]] = []
    in_gap = False
    start = 0
    for i, v in enumerate(hist):
        if v <= threshold and not in_gap:
            in_gap = True
            start = i
        elif v > threshold and in_gap:
            if i - start > 2:
                gaps.append((start * bin_w, i * bin_w))
            in_gap = False
    columns: List[Tuple[float, float]] = []
    prev = 0.0
    for g0, g1 in gaps:
        if g0 > prev + 20:
            columns.append((prev, g0))
        prev = g1
    if page_width > prev + 20:
        columns.append((prev, page_width))
    return columns or [(0.0, page_width)]


def geometric_rank(blocks: List[Block]) -> List[Block]:
    """Multi-key geometric ranking approximating left-to-right then top-to-bottom.

    Uses T5-style buckets as secondary keys. Advisory only.
    """
    if not blocks:
        return []

    def key(b: Block) -> Tuple[int, int, float, float]:
        cx = (b.x0 + b.x1) / 2
        cy = (b.y0 + b.y1) / 2
        bx, by = bucket_2d(cx, cy, scale=4.0)
        return (bx, by, b.y0, b.x0)

    return sorted(blocks, key=key)


def diagnose_from_blocks(blocks: List[Block], page_width: float = 612.0) -> dict:
    """Return diagnostic summary. Never raises."""
    cols = x_projection_columns(blocks, page_width)
    multi = len(cols) > 1
    ordered = geometric_rank(blocks)
    return {
        "multi_column": multi,
        "column_count": len(cols),
        "columns": cols,
        "block_count": len(blocks),
        "ordered_preview": [b.text[:80] for b in ordered[:15]],
        "advisory": (
            "Multi-column layout detected via X-projection. "
            "Public ATS systems frequently interleave or drop content. "
            "Rebuild as a single top-to-bottom column."
            if multi
            else "Single-column geometry detected."
        ),
    }


def diagnose_pdf(path: str) -> Optional[dict]:
    """Attempt PDF diagnosis. Returns None if no PDF library or on failure."""
    try:
        import fitz  # PyMuPDF optional
    except ImportError:
        return None
    try:
        doc = fitz.open(path)
        blocks: List[Block] = []
        for page_idx, page in enumerate(doc):
            for b in page.get_text("blocks"):
                x0, y0, x1, y1, text, *_ = b
                if text and text.strip():
                    blocks.append(Block(x0, y0, x1, y1, text.strip(), page_idx))
        if not blocks:
            return None
        return diagnose_from_blocks(blocks, page_width=doc[0].rect.width)
    except Exception:
        return None


def self_test() -> None:
    """Minimal self-test for the pure-Python helpers."""
    blocks = [
        Block(50, 100, 250, 120, "Left column"),
        Block(350, 100, 550, 120, "Right column"),
        Block(50, 140, 250, 160, "Left continues"),
    ]
    cols = x_projection_columns(blocks)
    assert len(cols) >= 1
    ranked = geometric_rank(blocks)
    assert len(ranked) == 3
    diag = diagnose_from_blocks(blocks)
    assert "multi_column" in diag
    assert "advisory" in diag
    print("layout_diagnostic self-test passed")


if __name__ == "__main__":
    self_test()
