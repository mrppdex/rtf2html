#!/usr/bin/env python3
"""Compare word positions between a Word PDF and a rendered HTML PDF.

Usage:
  python3 tools/measure.py probe/out probe/mine
  python3 tools/measure.py word.pdf mine.pdf

Requires pymupdf.  The metric is deliberately word-level: it tolerates Word's
trailing spaces and different run splitting, and reports both the median and
the maximum absolute origin difference in points.
"""
from __future__ import annotations

import statistics
import sys
from pathlib import Path

import pymupdf


def metric(a_path: Path, b_path: Path) -> str:
    a, b = pymupdf.open(a_path), pymupdf.open(b_path)
    if a.page_count != b.page_count:
        return f"{a_path.name:28} pages {a.page_count}/{b.page_count}"
    dx, dy, count = [], [], 0
    for pi in range(a.page_count):
        wa = a[pi].get_text("words")
        wb = b[pi].get_text("words")
        count += min(len(wa), len(wb))
        for x, y in zip(wa, wb):
            dx.append(abs(x[0] - y[0]))
            dy.append(abs(x[1] - y[1]))
    if not dx:
        return f"{a_path.name:28} (no words)"
    return (
        f"{a_path.name:28} pages={a.page_count} "
        f"dx med={statistics.median(dx):5.2f} max={max(dx):6.2f} "
        f"dy med={statistics.median(dy):5.2f} max={max(dy):6.2f} n={count}"
    )


def main(argv: list[str]) -> int:
    if len(argv) == 3:
        pairs = [(Path(argv[1]), Path(argv[2]))]
    elif len(argv) == 2:
        base = Path(argv[1])
        mine = Path("probe/mine")
        pairs = []
        for f in sorted(base.glob("*.pdf")):
            candidate = mine / ("w_" + f.stem + ".pdf")
            if not candidate.exists():
                candidate = mine / (f.stem + ".pdf")
            if candidate.exists():
                pairs.append((f, candidate))
    else:
        print(__doc__, file=sys.stderr)
        return 2
    for a, b in pairs:
        print(metric(a, b))
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
