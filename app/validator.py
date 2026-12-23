# -*- coding: utf-8 -*-
"""Pre-report data validation."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pandas as pd

from app.config import TYPE_AMITIM, TYPE_ATZMIT, TYPE_SEGEL
from app.tabular_io import load_database_frame, load_ids_table, load_var_names, resolve_input_file


def _normalize_question(q: str) -> str:
    return (q or "").strip()


def load_ids(ids_path: Path) -> dict[int, str]:
    name_per_id, _ = load_ids_table(ids_path)
    return name_per_id


def load_vars(vars_path: Path) -> set[str]:
    if vars_path.suffix.lower() != ".txt":  # the program's own var_names file
        return {_normalize_question(q) for q in load_var_names(vars_path)}
    with open(vars_path, encoding="utf-8-sig") as f:
        data = json.load(f)
    questions: set[str] = set()
    for items in data.values():
        for item in items:
            questions.add(_normalize_question(item))
    return questions


def load_database_csv(database_path: Path, period: str) -> pd.DataFrame:
    df = load_database_frame(database_path, default_period=period)
    if df.empty:
        return pd.DataFrame(columns=["id", "period", "type", "question", "rate"])
    if "period" in df.columns:
        df = df[df["period"].astype(str) == period]
    return df


def _who(ids_: set[int], names: dict[int, str]) -> str:
    """«name – ID» for each participant, so a note can be acted on directly."""
    parts = []
    for sid in sorted(ids_, key=lambda i: (names.get(i, "") or "~", i)):
        name = (names.get(sid) or "").strip()
        parts.append(f"{name} – {sid}" if name else f"ת.ז. {sid}")
    return " · ".join(parts)


def validate_inputs(uploads_dir: Path) -> dict[str, Any]:
    """Validate uploaded files before database build."""
    issues: list[str] = []
    warnings: list[str] = []
    info: dict[str, Any] = {}

    ids_path = resolve_input_file(uploads_dir, "ids")
    var_path = resolve_input_file(uploads_dir, "var_names")
    required = {
        "ids.xlsx": ids_path,
        "var_names.xlsx": var_path,
        "הערכה עצמית.xlsx": uploads_dir / "atzmit.xlsx",
        "הערכת סגל.xlsx": uploads_dir / "segel.xlsx",
    }
    for label, path in required.items():
        if path is None or not path.exists():
            issues.append(f"חסר קובץ חובה: {label}")

    amitim_path = uploads_dir / "amitim.xlsx"
    if not amitim_path.exists():
        warnings.append("קובץ הערכת עמיתים חסר — עמודת עמיתים תישאר ריקה בדוחות")

    if ids_path and ids_path.exists():
        ids = load_ids(ids_path)
        info["student_count"] = len(ids)
        if len(ids) == 0:
            issues.append("קובץ ids.xlsx ריק או לא תקין")

    blocking = len(issues) > 0
    return {
        "blocking": blocking,
        "issues": issues,
        "warnings": warnings,
        "info": info,
    }


def validate_database(
    database_path: Path,
    ids_path: Path,
    vars_path: Path,
    period: str,
) -> dict[str, Any]:
    """Validate database before report generation."""
    issues: list[str] = []
    warnings: list[str] = []

    ids = load_ids(ids_path)
    expected_questions = load_vars(vars_path)
    df = load_database_csv(database_path, period)

    if df.empty:
        issues.append("מאגר הנתונים ריק")
        return {"blocking": True, "issues": issues, "warnings": warnings, "info": {}}

    df["id"] = pd.to_numeric(df["id"], errors="coerce")
    df = df.dropna(subset=["id"])
    df["id"] = df["id"].astype(int)

    students_in_db = set(df["id"].unique())
    students_in_ids = set(ids.keys())

    missing_scores = students_in_ids - students_in_db
    extra_students = students_in_db - students_in_ids

    if missing_scores:
        warnings.append(
            f"{len(missing_scores)} חניכים ב-ids.xlsx ללא ציונים במאגר: {_who(missing_scores, ids)}"
        )
    if extra_students:
        warnings.append(
            f"{len(extra_students)} חניכים בקבצי נמלה אינם ב-ids.xlsx — "
            f"דולגו ולא יופקו להם כרטיסים: {_who(extra_students, ids)}"
        )

    questions_in_db = {_normalize_question(q) for q in df["question"].astype(str)}
    unknown_questions = questions_in_db - expected_questions
    if unknown_questions:
        warnings.append(
            f"{len(unknown_questions)} שאלות בקובצי ההערכה אינן בקובץ שמות השאלות (VAR) — "
            f"לא יופיעו בכרטיסים (שאלות של הסגל מופיעות בסוף ריכוז הציונים, בלי משקל): {' · '.join(sorted(unknown_questions))}"
        )

    missing_by_type: dict[str, set[int]] = {TYPE_ATZMIT: set(), TYPE_SEGEL: set(), TYPE_AMITIM: set()}
    for sid in students_in_ids:
        sub = df[df["id"] == sid]
        for vtype in (TYPE_ATZMIT, TYPE_SEGEL, TYPE_AMITIM):
            if sub[sub["type"] == vtype].empty:
                missing_by_type[vtype].add(sid)
    for vtype, who in missing_by_type.items():
        if vtype == TYPE_AMITIM and who == students_in_ids:
            # the peer file is optional: one line instead of listing everybody
            warnings.append("אין ציוני עמיתים — עמודת העמיתים בכרטיסים תישאר ריקה")
        elif who:
            warnings.append(f"{len(who)} חניכים ללא ציוני {vtype}: {_who(who, ids)}")

    return {
        "blocking": len(issues) > 0,
        "issues": issues,
        "warnings": warnings,
        "info": {
            "students_in_db": len(students_in_db),
            "students_in_ids": len(students_in_ids),
            "question_count": len(questions_in_db),
            "row_count": len(df),
        },
    }
