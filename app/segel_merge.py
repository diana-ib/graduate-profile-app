# -*- coding: utf-8 -*-
"""Merge multiple Nemala staff Excel exports into one file for database build."""

from __future__ import annotations

from pathlib import Path

import pandas as pd


def merge_segel_exports(paths: list[Path], dest: Path) -> Path:
    """
    Stack Nemala staff exports vertically (same wide layout).
    Uses the first file's header rows; appends data rows from the rest.
    """
    paths = [p for p in paths if p.exists()]
    if not paths:
        raise FileNotFoundError("אין קבצי הערכת סגל למיזוג")
    if len(paths) == 1:
        if paths[0].resolve() != dest.resolve():
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_bytes(paths[0].read_bytes())
        return dest

    frames: list[pd.DataFrame] = []
    header_block: pd.DataFrame | None = None
    for i, path in enumerate(paths):
        raw = pd.read_excel(path, header=None)
        # rows 0 blank, 1 headers, 2 Q-codes, 3+ data — keep first file's top 3
        if i == 0:
            header_block = raw.iloc[:3].copy()
            data = raw.iloc[3:].copy()
        else:
            # find first data row (numeric survey id in col 0)
            start = 0
            for r in range(min(5, len(raw))):
                v = raw.iloc[r, 0]
                try:
                    float(v)
                    start = r
                    break
                except Exception:
                    continue
            else:
                start = 3 if len(raw) > 3 else 0
            data = raw.iloc[start:].copy()
        frames.append(data)

    merged = pd.concat([header_block] + frames, ignore_index=True)
    dest.parent.mkdir(parents=True, exist_ok=True)
    merged.to_excel(dest, index=False, header=False)
    return dest


def collect_segel_paths(uploads_dir: Path) -> list[Path]:
    paths: list[Path] = []
    main = uploads_dir / "segel.xlsx"
    if main.exists():
        paths.append(main)
    extra_dir = uploads_dir / "nemala_segel"
    if extra_dir.exists():
        paths.extend(sorted(extra_dir.glob("*.xlsx")))
    # also accept loose copies
    paths.extend(sorted(uploads_dir.glob("segel_*.xlsx")))
    # unique by resolved path
    seen = set()
    uniq = []
    for p in paths:
        key = str(p.resolve())
        if key in seen:
            continue
        seen.add(key)
        uniq.append(p)
    return uniq
