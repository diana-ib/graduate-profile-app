# -*- coding: utf-8 -*-
"""Staff questions outside VAR go to the end of the score summary, unweighted."""

import sys
import tempfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from app.extra_questions import extra_staff_questions
from app.rikuz_builder import QUESTION_NAMES, build_rikuz_workbook, rikuz_layout

STUDENTS = [(200000011, "נור אלדוגמה"), (200000022, "סמי מבחן"), (200000033, "רים בדיקה")]
LEAD = QUESTION_NAMES[0]


def staff_file(path: Path, discipline_header) -> None:
    cols = [(f"{n} {i} - {LEAD}", 5, 6) for i, n in STUDENTS]
    cols += [(f"{n} {i} - האם יש בעיות משמעת?", a, b) for (i, n), a, b in zip(STUDENTS, (1, 2, 0), (2, 2, None))]
    cols += [(discipline_header(i, n), v, None) for (i, n), v in zip(STUDENTS, ("כן", "לא", 4))]
    head = ["מזהה משיב", "תפקיד"] + [c[0] for c in cols]
    codes = [None, None] + [f"Q{k}" for k in range(len(cols))]
    raters = [["300000001", "מורה"] + [c[1] for c in cols], ["300000002", "מורה"] + [c[2] for c in cols]]
    pd.DataFrame([[None] * len(head), head, codes] + raters).to_excel(path, index=False, header=False)


def main():
    with tempfile.TemporaryDirectory() as t:
        path = Path(t) / "segel.xlsx"
        staff_file(path, lambda i, n: f"{n} {i} - מומלץ להמשך")
        discipline, advice = extra_staff_questions([path], [LEAD])
        # average of the staff members; 0 and blank are not answers; text stays as it is
        assert discipline.answers == {200000011: 1.5, 200000022: 2.0}
        assert advice.answers == {200000011: "כן", 200000022: "לא", 200000033: 4.0}
        assert not discipline.by_order and not advice.by_order

        # headers with no name or ID: same students, by column order, and flagged
        staff_file(path, lambda i, n: "מומלץ להמשך")
        by_order = extra_staff_questions([path], [LEAD])[1]
        assert by_order.by_order and by_order.answers == advice.answers
        # not one column per student → not guessed
        raw = pd.read_excel(path, header=None)
        raw.iloc[:, :-1].to_excel(path, index=False, header=False)
        assert [q.label for q in extra_staff_questions([path], [LEAD])] == ["האם יש בעיות משמעת?"]

    scores = pd.DataFrame([[5.0] * 14] * 3, columns=QUESTION_NAMES)
    for diff, first in ((False, "W"), (True, "Y")):
        args = dict(questions=QUESTION_NAMES, students=STUDENTS, scores=scores,
                    layout=rikuz_layout(QUESTION_NAMES), include_start_diff=diff)
        plain = build_rikuz_workbook(**args).active
        ws = build_rikuz_workbook(**args, extras=[discipline, advice]).active
        assert ws[f"{first}6"].value == discipline.label and ws[f"{first}7"].value == 1.5
        assert ws[f"{first}9"].value is None  # no answer
        changed = [c.coordinate for r in plain.iter_rows() for c in r
                   if c.value is not None and c.value != ws[c.coordinate].value]
        assert not changed  # weights, formulas and averages are untouched
    print("Extra questions test passed")


if __name__ == "__main__":
    main()
