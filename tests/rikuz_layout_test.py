# -*- coding: utf-8 -*-
"""Score summary (rikuz) weights for full and partial question lists."""

import sys
import tempfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from app.rikuz_builder import (
    DOMAIN_HEADERS,
    QUESTION_NAMES,
    QUESTION_WEIGHTS,
    SCHOOL_9_10_QUESTIONS,
    build_rikuz_workbook,
    load_start_potential_from_rikuz,
    rikuz_layout,
)


def main():
    full = rikuz_layout(QUESTION_NAMES)
    assert full.weights == QUESTION_WEIGHTS and full.domain_col == 17 and full.potential_col == 22

    ten = [QUESTION_NAMES[i] for i in SCHOOL_9_10_QUESTIONS]
    for layout in (rikuz_layout(ten), rikuz_layout(ten[::-1]), rikuz_layout(QUESTION_NAMES, True)):
        assert layout.questions == ten
        assert round(sum(layout.weights), 3) == 0.54
        assert [d[0] for d in layout.domains] == [DOMAIN_HEADERS[i] for i in (0, 1, 3, 4)]

    # 14 rows in VAR, but not the 14 profile questions
    mixed = rikuz_layout(["שאלה אחרת לגמרי"] + ten + ["משמעת", "הערות", "התאמה"])
    assert mixed.questions == ten and len(mixed.unweighted) == 4

    # a partial start-of-year summary is read back for the end of the year
    scores = pd.DataFrame([[5, None, 3, 4, 5, 6, 2, 3, 0, 5]], columns=ten)
    layout = rikuz_layout(ten)
    used = [(s, w) for s, w in zip(scores.iloc[0], layout.weights) if pd.notna(s) and s]
    expected = sum(s * w for s, w in used) / sum(w for _s, w in used)
    with tempfile.TemporaryDirectory() as t:
        path = Path(t) / "start.xlsx"
        for diff in (False, True):
            wb = build_rikuz_workbook(
                questions=ten, students=[(200000011, "נור אלדוגמה")], scores=scores,
                layout=layout, include_start_diff=diff, start_potential={200000011: 3.0},
            )
            wb.save(path)
            assert abs(load_start_potential_from_rikuz(path)[200000011] - expected) < 1e-9
        ws = wb.active
        assert ws["Q7"].value == '=IFERROR(ROUND(SUMPRODUCT(C7:L7,C$5:L$5)/SUMPRODUCT(--(C7:L7<>0),C$5:L$5),1),"")'
        assert ws["R7"].value == 3.0 and "Q7-R7" in ws["S7"].value
    print("Rikuz layout test passed")


if __name__ == "__main__":
    main()
