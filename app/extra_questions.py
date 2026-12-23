# -*- coding: utf-8 -*-
"""Staff questions that are not in the VAR file, for the end of the score summary.

They carry no weight and take part in no calculation: each student just gets
the answer from the staff file (the average, when several staff members answered).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Union

import pandas as pd

from app.config import COLS_TO_DROP
from app.database_builder import _ATZMIT_META_HINTS, _PERSON_ID_RE, DatabaseBuilder
from app.tabular_io import expand_id_set

Answer = Union[float, str]


@dataclass
class ExtraQuestion:
    label: str
    answers: dict[int, Answer] = field(default_factory=dict)  # by student ID
    by_order: bool = False  # no IDs in the headers: students taken from the column order

    def answer_for(self, sid: int):
        if sid in self.answers:
            return self.answers[sid]
        return next((self.answers[i] for i in expand_id_set([sid]) if i in self.answers), None)


def _key(label: str) -> str:
    tail = label.rsplit(" - ", 1)[-1]
    return re.sub(r"[^א-ת]", "", tail) or re.sub(r"\s+", " ", label).strip()


def _combine(values: list) -> Answer:
    numbers = [pd.to_numeric(v, errors="coerce") for v in values]
    if all(pd.notna(n) for n in numbers):
        return round(float(sum(numbers)) / len(numbers), 1)
    return " / ".join(dict.fromkeys(str(v).strip() for v in values))


def _is_meta(label: str) -> bool:
    names = {re.sub(r"\s*-\s*Q\d+\s*$", "", c).strip() for c in COLS_TO_DROP}
    return label in names or any(h in label for h in _ATZMIT_META_HINTS)


def extra_staff_questions(paths: list[Path], var_names: list[str]) -> list[ExtraQuestion]:
    """Every staff question missing from var_names, in file order, with each student's answer."""
    builder = DatabaseBuilder.__new__(DatabaseBuilder)
    builder.var_names = list(var_names)
    labels: dict[str, ExtraQuestion] = {}
    bags: dict[str, dict[int, list]] = {}

    for path in paths:
        if not path.exists():
            continue
        raw = pd.read_excel(path, header=None)
        rows = [i for i in range(min(12, len(raw))) if raw.iloc[i].astype(str).str.contains("מזהה משיב").any()]
        if not rows:
            continue
        head = rows[0]
        # question → [(column, student ID or None)]
        columns: dict[str, list] = {}
        titles: dict[str, str] = {}
        for c in range(raw.shape[1]):
            text = raw.iat[head, c]
            if pd.isna(text) or not str(text).strip():
                continue
            text = re.sub(r"\s*-\s*Q\d+\s*$", "", str(text).strip(), flags=re.I)
            person, _, rest = text.partition(" - ")
            pid = _PERSON_ID_RE.search(person)
            label = rest.strip() if pid else text
            if not label or (not pid and _is_meta(label)):
                continue
            columns.setdefault(_key(label), []).append((c, int(pid.group(0)) if pid else None))
            titles.setdefault(_key(label), label)

        orders = {
            tuple(pid for _c, pid in cols)
            for cols in columns.values()
            if all(pid is not None for _c, pid in cols)
        }
        for key, cols in columns.items():
            if builder.get_question_heb(titles[key]) in builder.var_names:
                continue
            by_order = False
            if all(pid is None for _c, pid in cols):
                # One column per student but no names: usable only when every other
                # question lists exactly the same students in the same order.
                if len(orders) != 1 or len(cols) < 2 or len(next(iter(orders))) != len(cols):
                    continue
                cols = [(c, pid) for (c, _none), pid in zip(cols, next(iter(orders)))]
                by_order = True
            question = labels.setdefault(key, ExtraQuestion(titles[key]))
            question.by_order = question.by_order or by_order
            bag = bags.setdefault(key, {})
            for c, pid in cols:
                if pid is None:
                    continue
                for v in raw.iloc[head + 2 :, c]:
                    # blank and 0 are "not answered", as everywhere else
                    if pd.notna(v) and str(v).strip() not in ("", "0", "0.0"):
                        bag.setdefault(pid, []).append(v)

    for key, question in labels.items():
        question.answers = {pid: _combine(values) for pid, values in bags[key].items()}
    return [q for q in labels.values() if q.answers]


def by_order_note(questions: list[ExtraQuestion]) -> str:
    names = " · ".join(f"«{q.label}»" for q in questions if q.by_order)
    return (
        f"בשאלות {names} אין שם או ת.ז. בכותרות של קובץ הסגל. בסוף ריכוז הציונים התשובות הותאמו "
        "לתלמידים לפי סדר העמודות של שאר השאלות — כדאי לבדוק כמה תלמידים"
    )
