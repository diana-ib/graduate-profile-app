# -*- coding: utf-8 -*-
"""Build 'ריכוז ציונים' Excel with fixed weights and Excel formulas."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path
from typing import Optional

import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from app.config import TYPE_SEGEL
from app.extra_questions import ExtraQuestion, by_order_note, extra_staff_questions
from app.tabular_io import load_database_frame, load_ids_table, load_var_names, resolve_input_file

# Fixed weights for the 14 profile questions (same order as var_names / vars.txt)
QUESTION_WEIGHTS = [
    0.08,   # רצון להוביל ולהשפיע
    0.08,   # יוזמה ועשיית שינוי
    0.028,  # נתינה ללא תמורה
    0.028,  # קבלת האחר
    0.08,   # שאיפה למצוינות
    0.028,  # אמינות, אחריות ומחויבות
    0.08,   # גיבוש זהות
    0.028,  # מחויבות לארגון
    0.08,   # תכנון וביצוע
    0.08,   # להניע ולשתף פעולה
    0.028,  # גיבוש מסר
    0.08,   # חוסן נפשי
    0.08,   # בטחון עצמי
    0.028,  # רצון ללמוד
]

DOMAIN_HEADERS = [
    "מנהיגות והובלה חברתית",
    "ערכים",
    "זהות ושייכות",
    "מיומנויות חשיבה ",
    "עוצמות",
    "ציון פוטנציאל  (מחושב לפי המשקולות)",
]

# Hebrew names of the 14 profile questions, in QUESTION_WEIGHTS order
QUESTION_NAMES = [
    "רצון להוביל ולהשפיע",
    "יוזמה ועשיית שינוי",
    "נתינה ללא תמורה",
    "קבלת האחר ואמונה בשותפות עמו",
    "שאיפה למצוינות",
    "אמינות, אחריות ומחויבות",
    "בתהליך גיבוש הזהות במעגלי השייכות השונים",
    "מחויבות לארגון כוכבי המדבר ולמשימתו",
    "תכנון וביצוע להשגת המטרות",
    "יכולת להניע ולבנות שיתופי פעולה",
    "גיבוש מסר והעברתו בצורה אפקטיבית",
    "חוסן נפשי, אומץ ונחישות",
    "בטחון עצמי ועצמאות",
    "רצון ללמוד ולהתפתח",
]
# Question numbers (0-based) of each of the first five DOMAIN_HEADERS
_DOMAIN_QUESTIONS = [range(0, 2), range(2, 6), range(6, 8), range(8, 9), range(9, 14)]
# School grades 9-10 are not asked about initiative, identity, commitment and resilience
SCHOOL_9_10_QUESTIONS = [0, 2, 3, 4, 5, 8, 9, 10, 12, 13]

# Excel columns from C on = the questions; the summary columns follow them
_Q_FIRST_COL = 3  # C


@dataclass
class RikuzLayout:
    """Which questions a rikuz has, and the weights and summary columns that follow."""

    weights: list[float]
    domains: list[tuple[str, int, int]]  # header, first and last question (0-based)
    questions: list[str]
    unweighted: list[str] = field(default_factory=list)  # in VAR, but not a profile question

    @property
    def domain_col(self) -> int:
        return _Q_FIRST_COL + len(self.weights)

    @property
    def potential_col(self) -> int:
        return self.domain_col + len(self.domains)

    def last_col(self, include_start_diff: bool) -> int:
        return self.potential_col + (2 if include_start_diff else 0)


def _question_number(label: str) -> Optional[int]:
    """Which of the 14 profile questions this is; tolerant to spacing and small spelling changes."""
    heb = re.sub(r"[^א-ת]", "", _hebrew_tail(str(label)))
    if not heb:
        return None
    best = max(
        range(len(QUESTION_NAMES)),
        key=lambda i: SequenceMatcher(None, heb, re.sub(r"[^א-ת]", "", QUESTION_NAMES[i])).ratio(),
    )
    ratio = SequenceMatcher(None, heb, re.sub(r"[^א-ת]", "", QUESTION_NAMES[best])).ratio()
    return best if ratio >= 0.88 else None


def rikuz_layout(questions: list[str], school_9_10: bool = False) -> RikuzLayout:
    """Layout for the VAR file's questions.

    With all 14 questions this is the regular rikuz. With fewer, or for school
    grades 9-10, every question keeps its own weight and the summary columns are
    built only from the questions that are there.
    """
    numbers = [_question_number(q) for q in questions]
    found = {n for n in numbers if n is not None}
    moved = any(n is not None and n != i for i, n in enumerate(numbers))
    partial = len(found) < len(QUESTION_WEIGHTS) and (len(questions) < len(QUESTION_WEIGHTS) or moved)
    if not found or not (partial or school_9_10):
        qs = list(questions[: len(QUESTION_WEIGHTS)])
        qs += [f"שאלה {i + 1}" for i in range(len(qs), len(QUESTION_WEIGHTS))]
        return RikuzLayout(
            weights=list(QUESTION_WEIGHTS),
            domains=[(h, r[0], r[-1]) for h, r in zip(DOMAIN_HEADERS, _DOMAIN_QUESTIONS)],
            questions=qs,
        )
    by_number: dict[int, str] = {}
    for n, q in zip(numbers, questions):
        if n is not None and (not school_9_10 or n in SCHOOL_9_10_QUESTIONS):
            by_number.setdefault(n, q)
    order = sorted(by_number)
    domains = []
    for header, members in zip(DOMAIN_HEADERS, _DOMAIN_QUESTIONS):
        at = [i for i, n in enumerate(order) if n in members]
        if at:
            domains.append((header, at[0], at[-1]))
    return RikuzLayout(
        weights=[QUESTION_WEIGHTS[n] for n in order],
        domains=domains,
        questions=[by_number[n] for n in order],
        unweighted=[q for n, q in zip(numbers, questions) if n is None],
    )

# Rikuz summary columns only: above the column average by 0.5 = green, below by 0.5 = pink
_GREEN_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
_GREEN_FONT = Font(color="006100")
_PINK_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
_PINK_FONT = Font(color="9C0006")
_DOMAIN_HEADER_FILL = PatternFill(start_color="D6EAF8", end_color="D6EAF8", fill_type="solid")


def _hebrew_tail(q: str) -> str:
    q = (q or "").strip()
    if " - " in q:
        return q.rsplit(" - ", 1)[-1].strip()
    return q


def staff_extras(paths: list[Path], var_names: list[str], layout: RikuzLayout) -> list[ExtraQuestion]:
    """Staff questions with no weight: not in VAR, or in VAR but not a profile question."""
    weighted = [q for q in var_names if q not in layout.unweighted]
    return extra_staff_questions(paths, weighted)


def unweighted_note(layout: RikuzLayout) -> str:
    return (
        f"{len(layout.unweighted)} שאלות ב-VAR אינן משאלות הפרופיל ואין להן משקל. הציונים שלהן מופיעים בסוף ריכוז הציונים ולא נכנסים לחישוב: "
        + " · ".join(_hebrew_tail(q) for q in layout.unweighted)
    )


def staff_score_matrix(
    database_path: Path,
    ids_path: Path,
    var_names_path: Path,
    period: str,
    questions: Optional[list[str]] = None,
) -> tuple[list[str], list[tuple[int, str]], pd.DataFrame]:
    """Return (questions, [(id, name), ...], matrix id×question of staff scores)."""
    if questions is None:
        questions = rikuz_layout(load_var_names(var_names_path)).questions

    name_per_id, all_ids = load_ids_table(ids_path)
    df = load_database_frame(database_path, default_period=period)
    if not df.empty:
        df = df[df["period"].astype(str) == period]
        df = df[df["type"].astype(str).str.strip() == TYPE_SEGEL]

    # Build lookup: (id, heb_tail) -> rate
    lookup: dict[tuple[int, str], float] = {}
    if not df.empty:
        for row in df.itertuples(index=False):
            try:
                sid = int(float(row.id))
            except Exception:
                continue
            q = _hebrew_tail(str(row.question))
            try:
                rate = float(row.rate)
            except Exception:
                continue
            lookup[(sid, q)] = rate
            lookup[(sid, str(row.question).strip())] = rate

    rows: list[tuple[int, str]] = []
    matrix: list[list[Optional[float]]] = []
    for sid in all_ids:
        name = name_per_id.get(sid, "")
        rows.append((sid, name))
        scores: list[Optional[float]] = []
        for q in questions:
            val = lookup.get((sid, q))
            if val is None:
                val = lookup.get((sid, _hebrew_tail(q)))
            scores.append(val)
        matrix.append(scores)

    mat = pd.DataFrame(matrix, columns=questions)
    return questions, rows, mat


def _domain_formula(row: int, weight_row: int, layout: RikuzLayout) -> list[str]:
    """Excel formulas for domain + potential columns, rounded to 1 decimal.

    Weighted mean over answered questions only: empty cells and 0 are left out
    of both the sum and the weights (in Excel a blank cell equals 0). If no
    question in the domain has a score, the cell stays empty.
    """
    wr = weight_row

    def weighted(first_q: int, last_q: int) -> str:
        first = get_column_letter(_Q_FIRST_COL + first_q)
        last = get_column_letter(_Q_FIRST_COL + last_q)
        if first == last:  # a domain of one question is that question's score
            return f'=IF({first}{row}=0,"",ROUND({first}{row},1))'
        vals = f"{first}{row}:{last}{row}"
        weights = f"{first}${wr}:{last}${wr}"
        return (
            f'=IFERROR(ROUND(SUMPRODUCT({vals},{weights})'
            f'/SUMPRODUCT(--({vals}<>0),{weights}),1),"")'
        )

    formulas = [weighted(first, last) for _header, first, last in layout.domains]
    return formulas + [weighted(0, len(layout.weights) - 1)]  # potential, over all questions


def _apply_average_colors(
    ws,
    first_row: int,
    last_row: int,
    avg_row: int,
    first_col: int,
    last_col: int,
) -> None:
    """Color summary columns against that column's average: +0.5 green, −0.5 pink."""
    if last_row < first_row or last_col < first_col:
        return
    for col in range(first_col, last_col + 1):
        letter = get_column_letter(col)
        cell_range = f"{letter}{first_row}:{letter}{last_row}"
        cell = f"{letter}{first_row}"
        avg = f"{letter}${avg_row}"
        # ISNUMBER guards: empty ("") results must not be colored
        both_numbers = f"ISNUMBER({cell}),ISNUMBER({avg})"
        ws.conditional_formatting.add(
            cell_range,
            FormulaRule(
                formula=[f"AND({both_numbers},{cell}>{avg}+0.5)"],
                fill=_GREEN_FILL,
                font=_GREEN_FONT,
            ),
        )
        ws.conditional_formatting.add(
            cell_range,
            FormulaRule(
                formula=[f"AND({both_numbers},{cell}<{avg}-0.5)"],
                fill=_PINK_FILL,
                font=_PINK_FONT,
            ),
        )


def person_order_from_nemala(nemala_paths: list[Path]) -> list[str]:
    """
    Participant order as arranged in Nemala question columns.

    Uses the fullest question (the roster repeated across questions),
    in left-to-right column order. Extra files are appended in upload order.
    """
    from collections import defaultdict

    from app.nemala_exports import iter_nemala_person_columns

    order: list[str] = []
    seen: set[str] = set()
    for path in nemala_paths:
        if not path.exists():
            continue
        entries = iter_nemala_person_columns(path)
        by_q: dict[str, list[str]] = defaultdict(list)
        q_seq: list[str] = []
        for entry in entries:
            q = entry["question"]
            pid = entry["id"]
            if q not in by_q:
                q_seq.append(q)
            if pid not in by_q[q]:
                by_q[q].append(pid)
        if not by_q:
            continue
        best_q = max(q_seq, key=lambda q: len(by_q[q]))
        for pid in by_q[best_q]:
            if pid not in seen:
                seen.add(pid)
                order.append(pid)
        for q in q_seq:
            for pid in by_q[q]:
                if pid not in seen:
                    seen.add(pid)
                    order.append(pid)
    return order


def _sort_students_like_nemala(
    students: list[tuple[int, str]],
    id_order: Optional[list[str]],
) -> list[tuple[int, str]]:
    if not id_order:
        return students
    rank = {pid: i for i, pid in enumerate(id_order)}

    def key(item: tuple[int, str]) -> tuple[int, int]:
        sid = str(item[0])
        alts = [sid, sid[-9:], sid[-8:], sid.zfill(9), sid.lstrip("0")]
        for alt in alts:
            if alt in rank:
                return (0, rank[alt])
        return (1, item[0])

    return sorted(students, key=key)


_GROUP_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
_GROUP_FONT = Font(bold=True, size=16, color="FFFFFF")
_AVG_FILL = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")


def _prepare_rikuz_sheet(ws, include_start_diff: bool, layout: RikuzLayout) -> None:
    ws.sheet_view.rightToLeft = True
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 22
    for col in range(_Q_FIRST_COL, layout.domain_col):
        ws.column_dimensions[get_column_letter(col)].width = 14
    for col in range(layout.domain_col, layout.potential_col + 1):
        ws.column_dimensions[get_column_letter(col)].width = 16
    if include_start_diff:
        ws.column_dimensions[get_column_letter(layout.potential_col + 1)].width = 16
        ws.column_dimensions[get_column_letter(layout.potential_col + 2)].width = 14


def _write_rikuz_block(
    ws,
    start_row: int,
    *,
    layout: RikuzLayout,
    questions: list[str],
    students: list[tuple[int, str]],
    scores: pd.DataFrame,
    start_potential: Optional[dict[int, float]] = None,
    include_start_diff: bool = False,
    group_label: Optional[str] = None,
    extras: Optional[list[ExtraQuestion]] = None,
) -> int:
    """Write one rikuz block. Returns the next free row after a blank separator."""
    row = start_row
    last_col = layout.last_col(include_start_diff)
    domain_col, pot_col = layout.domain_col, layout.potential_col
    pot = get_column_letter(pot_col)
    start = get_column_letter(pot_col + 1)
    last_q = get_column_letter(domain_col - 1)
    bold = Font(bold=True)

    if group_label:
        title = ws.cell(row, 1, group_label)
        title.font = _GROUP_FONT
        title.fill = _GROUP_FILL
        title.alignment = Alignment(horizontal="right", vertical="center")
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
        for col in range(1, last_col + 1):
            ws.cell(row, col).fill = _GROUP_FILL
        ws.row_dimensions[row].height = 28
        row += 1

    weight_row = row
    ws.cell(weight_row, 1, "משקלות")
    for i, w in enumerate(layout.weights):
        ws.cell(weight_row, _Q_FIRST_COL + i, w)
    ws.cell(weight_row, domain_col, "ציונים מסכמים (לפי משקולות)")
    ws.cell(weight_row, pot_col, f"=SUM(C{weight_row}:{last_q}{weight_row})")
    row += 1

    header_row = row
    for i, q in enumerate(questions):
        ws.cell(header_row, _Q_FIRST_COL + i, q)
    for i, h in enumerate([d[0] for d in layout.domains] + DOMAIN_HEADERS[-1:]):
        ws.cell(header_row, domain_col + i, h)
    if include_start_diff:
        ws.cell(header_row, pot_col + 1, "ציון פוטנציאל תחילת שנה")
        ws.cell(header_row, pot_col + 2, "הפרש מתחילת השנה")
    for col in range(1, last_col + 1):
        cell = ws.cell(header_row, col)
        if cell.value is not None:
            cell.font = bold
            cell.alignment = Alignment(wrap_text=True, horizontal="center")
        if col == 1 and ws.cell(weight_row, 1).value:
            ws.cell(weight_row, 1).font = bold
    row += 1

    # questions outside VAR: after all the calculated columns, with no weight
    extras = extras or []
    if extras:
        ws.cell(weight_row, last_col + 1, "שאלות נוספות (ללא משקל)")
    for i, extra in enumerate(extras):
        cell = ws.cell(header_row, last_col + 1 + i, extra.label)
        cell.font = bold
        cell.alignment = Alignment(wrap_text=True, horizontal="center")
        ws.column_dimensions[get_column_letter(last_col + 1 + i)].width = 18

    first_data = row
    for idx, (sid, name) in enumerate(students):
        for i, extra in enumerate(extras):
            answer = extra.answer_for(sid)
            if answer is not None:
                cell = ws.cell(row, last_col + 1 + i, answer)
                if not isinstance(answer, str):
                    cell.number_format = "0.0"
        ws.cell(row, 1, sid)
        ws.cell(row, 2, name)
        for qi in range(len(layout.weights)):
            val = scores.iloc[idx, qi] if qi < scores.shape[1] else None
            if val is not None and pd.notna(val):
                cell = ws.cell(row, _Q_FIRST_COL + qi, round(float(val), 1))
                cell.number_format = "0.0"
        for di, formula in enumerate(_domain_formula(row, weight_row, layout)):
            cell = ws.cell(row, domain_col + di, formula)
            cell.number_format = "0.0"
        if include_start_diff:
            start_val = (start_potential or {}).get(sid)
            if start_val is not None:
                cell = ws.cell(row, pot_col + 1, round(float(start_val), 1))
                cell.number_format = "0.0"
            diff = ws.cell(
                row,
                pot_col + 2,
                f"=IF(AND(ISNUMBER({pot}{row}),ISNUMBER({start}{row}),{start}{row}<>0),"
                f'ROUND({pot}{row}-{start}{row},1),"")',
            )
            diff.number_format = "0.0"
        row += 1
    last_data = row - 1

    for col in range(domain_col, last_col + 1):
        header = ws.cell(header_row, col)
        if header.value is not None:
            header.fill = _DOMAIN_HEADER_FILL
    if students:
        avg_row = row
        label = ws.cell(avg_row, 2, "ממוצע")
        label.font = bold
        label.fill = _AVG_FILL
        for col in range(domain_col, last_col + 1):
            letter = get_column_letter(col)
            cell = ws.cell(
                avg_row,
                col,
                f'=IFERROR(ROUND(AVERAGEIF({letter}{first_data}:{letter}{last_data},"<>0"),1),"")',
            )
            cell.number_format = "0.0"
            cell.font = bold
            cell.fill = _AVG_FILL
        _apply_average_colors(
            ws, first_data, last_data, avg_row, domain_col, last_col
        )
        row = avg_row + 1

    return row + 2


def build_rikuz_workbook(
    *,
    questions: list[str],
    students: list[tuple[int, str]],
    scores: pd.DataFrame,
    start_potential: Optional[dict[int, float]] = None,
    include_start_diff: bool = False,
    group_label: Optional[str] = None,
    layout: Optional[RikuzLayout] = None,
    extras: Optional[list[ExtraQuestion]] = None,
) -> Workbook:
    layout = layout or rikuz_layout(questions)
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    _prepare_rikuz_sheet(ws, include_start_diff, layout)
    _write_rikuz_block(
        ws,
        1 if group_label else 5,
        layout=layout,
        questions=questions,
        students=students,
        scores=scores,
        start_potential=start_potential,
        include_start_diff=include_start_diff,
        group_label=group_label,
        extras=extras,
    )
    return wb


def group_label_from_filename(path: Path) -> str:
    """Group name from a Nemala staff file, e.g. «הערכת הסגל - אסיל» → אסיל."""
    stem = re.sub(r"_מתוקן$", "", path.stem).strip()
    cleaned = re.sub(r"^הערכת\s+ה?סגל\s*[-–—:]\s*", "", stem).strip()
    return cleaned or stem


def load_start_potential_from_rikuz(path: Path) -> dict[int, float]:
    """Read or compute potential score from an existing start-of-year rikuz file."""
    if not path.exists():
        return {}
    df = pd.read_excel(path, header=None)
    out: dict[int, float] = {}
    # Regular rikuz: questions in C..P, potential in V. A rikuz with fewer questions
    # is narrower, so when the header row is recognised the columns come from it.
    pot_col = 21
    weight_cols = [(2 + qi, w) for qi, w in enumerate(QUESTION_WEIGHTS)]
    for i in range(min(12, len(df))):
        labels = ["" if pd.isna(v) else str(v) for v in df.iloc[i]]
        pots = [c for c, v in enumerate(labels) if "ציון פוטנציאל" in v and "תחילת" not in v]
        numbered = [(c, _question_number(v)) for c, v in enumerate(labels[: pots[0]])] if pots else []
        numbered = [(c, n) for c, n in numbered if n is not None]
        if numbered:
            if len(numbered) < len(QUESTION_WEIGHTS):
                pot_col = pots[0]
                weight_cols = [(c, QUESTION_WEIGHTS[n]) for c, n in numbered]
            break
    for i in range(len(df)):
        try:
            sid = int(float(df.iloc[i, 0]))
        except Exception:
            continue
        pot = df.iloc[i, pot_col] if df.shape[1] > pot_col else None
        try:
            if pot is not None and pd.notna(pot) and not isinstance(pot, str) and float(pot) != 0:
                out[sid] = float(pot)
                continue
        except Exception:
            pass
        # Compute from the question columns
        # Empty cells and 0 are left out: divide by the weights of answered questions only.
        total = 0.0
        weight_sum = 0.0
        for col, w in weight_cols:
            if col >= df.shape[1]:
                break
            val = pd.to_numeric(df.iloc[i, col], errors="coerce")
            if pd.isna(val) or float(val) == 0:
                continue
            total += float(val) * w
            weight_sum += w
        if weight_sum:
            out[sid] = total / weight_sum
    return out


def default_questions_from_assets(assets_vars: Optional[Path] = None) -> list[str]:
    """Load the 14 bilingual question labels from vars.txt."""
    path = assets_vars
    if path is None:
        from app.config import ASSETS_DIR

        path = ASSETS_DIR / "vars.txt"
    import json

    data = json.loads(path.read_text(encoding="utf-8-sig"))
    questions: list[str] = []
    for items in data.values():
        questions.extend(items)
    return questions[: len(QUESTION_WEIGHTS)]


def _match_question(label: str, questions: list[str]) -> Optional[str]:
    label = (label or "").strip()
    if not label:
        return None
    heb = _hebrew_tail(label)
    for q in questions:
        if q == label or _hebrew_tail(q) == heb:
            return q
        if heb and heb in q:
            return q
        if heb and heb in _hebrew_tail(q):
            return q
    return None


def staff_matrix_from_nemala(
    nemala_paths: list[Path],
    questions: Optional[list[str]] = None,
) -> tuple[list[str], list[tuple[int, str]], pd.DataFrame, list[dict]]:
    """
    Build staff score matrix directly from Nemala export(s).
    Participants come from column headers (name + ID).
    Returns questions, students, scores, name_errors.
    """
    from app.config import COLS_TO_DROP
    from app.database_builder import DatabaseBuilder
    from app.nemala_exports import _extract_name_from_col, _norm_name

    questions = questions or default_questions_from_assets()

    # Collect names per id across all columns/files
    names_by_id: dict[str, set[str]] = {}
    builder = DatabaseBuilder.__new__(DatabaseBuilder)
    builder.var_names = questions

    score_bags: dict[tuple[str, str], list[float]] = {}

    for path in nemala_paths:
        if not path.exists():
            continue
        df = builder.process_file(path, is_self=False, drop=False)
        df = df.drop(columns=[c for c in COLS_TO_DROP if c in df.columns], errors="ignore")

        for col in df.columns:
            pid = builder.get_person_id(col)
            if not pid:
                continue
            name = _extract_name_from_col(str(col))
            if name:
                names_by_id.setdefault(pid, set()).add(name)

        ids = sorted({builder.get_person_id(c) for c in df.columns[1:] if builder.get_person_id(c)})
        for pid in ids:
            person_df = builder.generate_person_df(
                df, pid, rater_id_col="מזהה משיב", exclude_self=False
            )
            for row in person_df.itertuples(index=False):
                q_raw = str(row.question)
                q_match = _match_question(q_raw, questions) or q_raw
                try:
                    rate = float(row.rate)
                except Exception:
                    continue
                # Empty cells (NaN) and 0 are not part of the average.
                if pd.isna(rate) or rate == 0:
                    continue
                score_bags.setdefault((pid, q_match), []).append(rate)

    name_errors: list[dict] = []
    students: list[tuple[int, str]] = []
    nemala_order = person_order_from_nemala(nemala_paths)
    rank = {pid: i for i, pid in enumerate(nemala_order)}
    ordered_ids = sorted(
        names_by_id,
        key=lambda pid: (0, rank[pid]) if pid in rank else (1, pid),
    )
    for pid in ordered_ids:
        names = names_by_id[pid]
        uniq = sorted({_norm_name(n) for n in names if n})
        display = sorted(names, key=len, reverse=True)[0] if names else ""
        if len(uniq) > 1:
            name_errors.append(
                {
                    "ת.ז.": pid,
                    "שמות": " | ".join(sorted(names)),
                    "סוג": "אותה ת.ז. עם שמות שונים בכותרות השאלות בנמלה",
                }
            )
        try:
            students.append((int(pid), display))
        except Exception:
            continue

    matrix: list[list[Optional[float]]] = []
    for sid, _name in students:
        pid = str(sid)
        row_scores: list[Optional[float]] = []
        for q in questions:
            vals = score_bags.get((pid, q), [])
            if not vals:
                # try hebrew-tail match in bags
                heb = _hebrew_tail(q)
                for (bag_pid, bag_q), bag_vals in score_bags.items():
                    if bag_pid == pid and (_hebrew_tail(bag_q) == heb or heb in bag_q):
                        vals = bag_vals
                        break
            if vals:
                row_scores.append(round(sum(vals) / len(vals), 1))
            else:
                row_scores.append(None)
        matrix.append(row_scores)

    mat = pd.DataFrame(matrix, columns=questions)
    return questions, students, mat, name_errors


def generate_end_year_rikuz_from_nemala(
    *,
    nemala_paths: list[Path],
    start_rikuz_path: Path,
    output_path: Path,
    questions: Optional[list[str]] = None,
) -> dict:
    """
    Standalone end-of-year rikuz: Nemala file(s) + start-of-year rikuz.
    No ids.xlsx required. Raises ValueError on inconsistent names in Nemala.
    """
    if not nemala_paths:
        raise FileNotFoundError("חסר קובץ נמלה (הערכת סגל)")
    if not start_rikuz_path or not Path(start_rikuz_path).exists():
        raise FileNotFoundError(
            "חסר קובץ ריכוז תחילת שנה — נדרש לעמודת «ציון פוטנציאל תחילת שנה»"
        )

    questions, students, scores, name_errors = staff_matrix_from_nemala(
        nemala_paths, questions=questions
    )
    if name_errors:
        details = "; ".join(
            f"ת.ז. {e['ת.ז.']}: {e['שמות']}" for e in name_errors[:10]
        )
        raise ValueError(
            "נמצאו טעויות בשמות המשתתפים בכותרות נמלה (אותה ת.ז. עם שמות שונים): "
            + details
        )
    if not students:
        raise ValueError("לא נמצאו משתתפים בכותרות קובץ הנמלה")

    from app.nemala_exports import detect_orphan_name_typos

    orphan_issues = detect_orphan_name_typos(nemala_paths)
    warnings: list[str] = []
    for iss in orphan_issues:
        msg = iss.get("הודעה") or iss.get("סוג", "")
        warnings.append(msg)

    start_pot = load_start_potential_from_rikuz(Path(start_rikuz_path))
    # Tolerate 8/9/10 digit ID mismatches between Nemala and start rikuz
    expanded: dict[int, float] = dict(start_pot)
    for sid, val in list(start_pot.items()):
        s = str(sid)
        for alt in {s[-9:], s[-8:], s.lstrip("0"), s.zfill(9)}:
            if alt.isdigit():
                expanded[int(alt)] = val
    start_pot = expanded

    missing_start = [sid for sid, _ in students if sid not in start_pot]
    if missing_start:
        warnings.append(
            f"{len(missing_start)} משתתפים בנמלה בלי ציון תחילת שנה בריכוז "
            f"(למשל: {', '.join(str(x) for x in missing_start[:5])})"
        )

    wb = build_rikuz_workbook(
        questions=questions,
        students=students,
        scores=scores,
        start_potential=start_pot,
        include_start_diff=True,
    )
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return {
        "output_path": output_path,
        "student_count": len(students),
        "warnings": warnings,
        "orphan_issues": orphan_issues,
        "missing_start_ids": missing_start,
    }


def generate_grouped_rikuz_from_nemala(
    *,
    nemala_paths: list[Path],
    output_path: Path,
    start_rikuz_path: Optional[Path] = None,
    include_start_diff: bool = False,
    var_names_path: Optional[Path] = None,
    school_9_10: bool = False,
) -> dict:
    """
    One rikuz sheet from one or more Nemala staff files.
    Participants are combined into a single table, in the order they appear
    in the question headers. Names, IDs and questions come from those headers.
    """
    paths = [Path(p) for p in nemala_paths if Path(p).exists()]
    if not paths:
        raise FileNotFoundError("חסר קובץ נמלה (הערכת סגל)")
    if include_start_diff and (not start_rikuz_path or not Path(start_rikuz_path).exists()):
        raise FileNotFoundError(
            "חסר קובץ ריכוז תחילת שנה — נדרש לעמודת «ציון פוטנציאל תחילת שנה»"
        )

    var_names = load_var_names(Path(var_names_path)) if var_names_path else default_questions_from_assets()
    layout = rikuz_layout(var_names, school_9_10=school_9_10)
    extras = staff_extras(paths, var_names, layout)
    questions, students, scores, name_errors = staff_matrix_from_nemala(
        paths, questions=layout.questions
    )
    if name_errors:
        details = "; ".join(
            f"ת.ז. {e['ת.ז.']}: {e['שמות']}" for e in name_errors[:10]
        )
        raise ValueError(
            "נמצאו טעויות בשמות המשתתפים בכותרות נמלה (אותה ת.ז. עם שמות שונים): "
            + details
        )
    if not students:
        raise ValueError("לא נמצאו משתתפים בכותרות קובץ הנמלה")

    from app.nemala_exports import detect_orphan_name_typos

    orphan_issues = detect_orphan_name_typos(paths)
    warnings: list[str] = []
    if layout.unweighted:
        warnings.append(unweighted_note(layout))
    if any(q.by_order for q in extras):
        warnings.append(by_order_note(extras))
    for iss in orphan_issues:
        msg = iss.get("הודעה") or iss.get("סוג", "")
        if msg:
            warnings.append(msg)

    start_pot: dict[int, float] = {}
    missing_start: list[int] = []
    if include_start_diff:
        start_pot = load_start_potential_from_rikuz(Path(start_rikuz_path))
        expanded: dict[int, float] = dict(start_pot)
        for sid, val in list(start_pot.items()):
            s = str(sid)
            for alt in {s[-9:], s[-8:], s.lstrip("0"), s.zfill(9)}:
                if alt.isdigit():
                    expanded[int(alt)] = val
        start_pot = expanded
        missing_start = [sid for sid, _name in students if sid not in start_pot]
        if missing_start:
            warnings.append(
                f"{len(missing_start)} משתתפים בנמלה בלי ציון תחילת שנה בריכוז "
                f"(למשל: {', '.join(str(x) for x in missing_start[:5])})"
            )

    wb = build_rikuz_workbook(
        layout=layout,
        questions=questions,
        students=students,
        scores=scores,
        start_potential=start_pot,
        include_start_diff=include_start_diff,
        extras=extras,
    )
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return {
        "output_path": output_path,
        "student_count": len(students),
        "warnings": warnings,
        "orphan_issues": orphan_issues,
        "missing_start_ids": missing_start,
    }


def _reorder_with_scores(
    students: list[tuple[int, str]],
    scores: pd.DataFrame,
    id_order: Optional[list[str]],
) -> tuple[list[tuple[int, str]], pd.DataFrame]:
    if not id_order:
        return students, scores
    ordered = _sort_students_like_nemala(students, id_order)
    by_sid = {sid: i for i, (sid, _name) in enumerate(students)}
    rows = [scores.iloc[by_sid[sid]].tolist() for sid, _name in ordered]
    return ordered, pd.DataFrame(rows, columns=list(scores.columns))


def generate_rikuz(
    *,
    database_path: Path,
    ids_path: Path,
    var_names_path: Path,
    output_path: Path,
    period: str,
    start_rikuz_path: Optional[Path] = None,
    student_id_order: Optional[list[str]] = None,
    layout: Optional[RikuzLayout] = None,
    extras: Optional[list[ExtraQuestion]] = None,
) -> Path:
    layout = layout or rikuz_layout(load_var_names(var_names_path))
    questions, students, scores = staff_score_matrix(
        database_path, ids_path, var_names_path, period, layout.questions
    )
    students, scores = _reorder_with_scores(students, scores, student_id_order)
    include_diff = period == "END_OF_YEAR"
    start_pot = None
    if include_diff and start_rikuz_path and start_rikuz_path.exists():
        start_pot = load_start_potential_from_rikuz(start_rikuz_path)

    wb = build_rikuz_workbook(
        layout=layout,
        questions=questions,
        students=students,
        scores=scores,
        start_potential=start_pot,
        include_start_diff=include_diff,
        extras=extras,
    )
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path
