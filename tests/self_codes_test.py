# -*- coding: utf-8 -*-
"""Self-evaluation answers stay with their question when VAR lists only some questions."""

import sys
import tempfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from app.database_builder import _SELF_CODES, DatabaseBuilder
from app.rikuz_builder import QUESTION_NAMES


def read(tmp: Path, var: list[str], codes: list) -> tuple[dict, list]:
    pd.DataFrame(var).to_excel(tmp / "var.xlsx", index=False, header=False)
    n = len(codes)
    answers = [1 + k % 7 for k in range(n)]
    rows = [[None] * (n + 1), ["מזהה משיב"] + ["הערכה"] * n, [None] + codes]
    rows += [[200000011 + i] + answers for i in range(3)]
    pd.DataFrame(rows).to_excel(tmp / "atzmit.xlsx", index=False, header=False)
    builder = DatabaseBuilder(tmp / "var.xlsx")
    df = builder.read_atzmit(tmp / "atzmit.xlsx")
    one = df[df["id"] == "200000011"]
    return dict(zip(one["question"], one["rate"])), builder.notes


def main():
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        full, _ = read(tmp, QUESTION_NAMES, _SELF_CODES)
        assert full == {q: 1 + k % 7 for k, q in enumerate(QUESTION_NAMES)}
        some = [q for k, q in enumerate(QUESTION_NAMES) if k not in (1, 6, 7)]
        part, notes = read(tmp, some, _SELF_CODES)
        assert part == {q: full[q] for q in some} and not notes
        extra, _ = read(tmp, QUESTION_NAMES + ["שאלה נוספת"], _SELF_CODES + ["Q5"])
        assert extra["שאלה נוספת"] == 1 + 14 % 7
        # unknown codes: by order, with a note when the counts differ
        _r, notes = read(tmp, some, [f"Q{k}" for k in range(1, 15)])
        assert len(notes) == 1
    print("Self codes test passed")


if __name__ == "__main__":
    main()
