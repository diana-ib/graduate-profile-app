# -*- coding: utf-8 -*-
"""Name / ID matching, with invented students."""

import sys
import tempfile
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from app.database_builder import DatabaseBuilder, build_database
from app.identity import IGNORE, apply_decisions, find_questions
from app.report_generator import questions_for_cards

ROSTER = {
    200000011: "נור אלדוגמה",
    200000022: "סמי אבו מבחן",
    200000033: "רים אבו מבחן",
    2000000444: "דנה ארוכה",
}
Q = ["ש1 - מנהיגות", "ש2 - נתינה"]


def staff_file(path: Path, people: list[tuple[str, str, int]]) -> None:
    cols = [f"{n} {i} - {q}" for n, i, _s in people for q in Q]
    head = ["מספר סקר", "מזהה משיב"] + cols
    codes = [None, None] + [f"Q{k}" for k in range(len(cols))]
    rows = [[1, "300000001"] + [s for _n, _i, s in people for _ in Q]]
    pd.DataFrame([[None] * len(head), head, codes] + rows).to_excel(path, index=False, header=False)


def self_file(path: Path, ids: list[str]) -> None:
    head = ["מזהה משיב"] + Q
    rows = [[i, 5, 5] for i in ids]
    pd.DataFrame([[None] * 3, head, [None, "Q1", "Q2"]] + rows).to_excel(path, index=False, header=False)


def run(tmp: Path, people, answers):
    up = tmp / "up"
    up.mkdir(exist_ok=True)
    pd.DataFrame(
        [[n.split()[0], " ".join(n.split()[1:]), i] for i, n in ROSTER.items()],
        columns=["שם פרטי", "שם משפחה", "מזהה"],
    ).to_excel(up / "ids.xlsx", index=False)
    pd.DataFrame(Q).to_excel(up / "var_names.xlsx", index=False, header=False)
    self_file(up / "atzmit.xlsx", [str(i) for i in ROSTER])
    staff_file(up / "segel.xlsx", people)
    before = (up / "segel.xlsx").read_bytes()
    questions, strangers = find_questions([("g", up)], ROSTER)
    decisions = {q.key: answers[q.person.pid] for q in questions}
    dirs = apply_decisions([("g", up)], questions, decisions, tmp / "resolved")
    data = tmp / "data"
    data.mkdir(exist_ok=True)
    df = build_database(up, data, group_dirs=dirs)["dataframe"]
    assert (up / "segel.xlsx").read_bytes() == before, "uploaded file was changed"
    staff = df[df["type"] == "סגל"]
    assert not staff.duplicated(["id", "question"]).any()
    return questions, strangers, {int(k): v for k, v in staff.groupby("id")["rate"].mean().items()}


def main():
    good = [("סמי אבו מבחן", "200000022", 4), ("דנה ארוכה", "2000000444", 3)]
    with tempfile.TemporaryDirectory() as t:
        tmp = Path(t)
        # same name, completely different ID
        wrong = good + [("נור אלדוגמה", "318555921", 6)]
        q, _s, r = run(tmp, wrong, {"318555921": "200000011"})
        assert [(x.reason, x.candidates) for x in q] == [("id", [200000011])]
        assert r == {200000011: 6, 200000022: 4, 2000000444: 3}, r
        _q, _s, r = run(tmp, wrong, {"318555921": IGNORE})
        assert 200000011 not in r

        # the right ID and the wrong one in the same file: flagged, and averaged when united
        both = wrong + [("נור אלדוגמה", "200000011", 2)]
        q, _s, r = run(tmp, both, {"318555921": "200000011"})
        assert q[0].already[200000011] == ["הערכת סגל"]
        assert r[200000011] == 4

        # an ID from the list next to another student's name (siblings included)
        q, _s, r = run(tmp, good + [("רים אבו מבחן", "200000011", 5)], {"200000011": "200000033"})
        assert q[0].reason == "name" and q[0].candidates[0] == 200000033
        assert r[200000033] == 5 and 200000011 not in r
        q, _s, r = run(tmp, [good[1], ("רים אבו מבחן", "200000022", 5)], {"200000022": "200000033"})
        assert r[200000033] == 5 and 200000022 not in r

        # spelling variants, word order and full strangers raise no question
        q, s, r = run(tmp, [("אבו מבחן סמי", "200000022", 4), ("זר גמור", "399999999", 7)], {})
        assert not q and [p.pid for p in s] == ["399999999"] and r == {200000022: 4}

        # many columns under one header with no ID: no crash, and they are reported
        path = tmp / "up" / "segel.xlsx"
        staff_file(path, good)
        raw = pd.read_excel(path, header=None).astype(object)
        for c in range(raw.shape[1], raw.shape[1] + 25):
            raw[c] = [None, "שאלה בלי תעודת זהות", None, 7]
        raw.to_excel(path, index=False, header=False)
        res = build_database(tmp / "up", tmp / "data")
        assert res["columns_without_id"] == [("סגל", "שאלה בלי תעודת זהות", 25)]

    # cards: only VAR questions; an unknown VAR question still gets a place
    cards = questions_for_cards({"תחום": ["ש1 - מנהיגות", "ש9 - לא בקובץ"]}, Q)
    assert [q for qs in cards.values() for q in qs] == Q
    assert DatabaseBuilder.get_person_id("דנה 2000000444 - x") == "2000000444"
    print("Identity test passed")


if __name__ == "__main__":
    main()
