# -*- coding: utf-8 -*-
"""Build evaluation database from survey Excel files."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Optional

import pandas as pd

from app.config import COLS_TO_DROP, TYPE_AMITIM, TYPE_ATZMIT, TYPE_SEGEL
from app.tabular_io import expand_id_set, load_ids_table, load_var_names, resolve_input_file

_ATZMIT_META_HINTS = (
    "מספר סקר",
    "מועד תחילת",
    "מועד עדכון",
    "מזהה משיב",
    "שם פרטי",
    "שם משפחה",
    "דוא",
    "טלפון",
    "שפה משיב",
    "מדריכה",
    "ערוץ מענה",
    "סטטוס",
    "תפקיד",
)


# Whole number only: a 10-digit ID must not be cut to its first 9 digits.
_PERSON_ID_RE = re.compile(r"(?<!\d)\d{5,10}(?!\d)")


# Self-evaluation exports name no questions, only these fixed Nemala codes
# (in the order of the 14 profile questions; the same in every program).
_SELF_CODES = [
    "Q1098", "Q85", "Q145", "Q233", "Q320", "Q358", "Q462",
    "Q533", "Q571", "Q672", "Q756", "Q827", "Q1058", "Q898",
]


def normalize_person_id(value) -> Optional[str]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    s = str(value).strip()
    match = _PERSON_ID_RE.search(s)
    return match.group(0) if match else None


class DatabaseBuilder:
    def __init__(self, var_names_path: Path):
        self.var_names = load_var_names(var_names_path)
        self.notes: list[str] = []

    @staticmethod
    def safe_mean(row) -> float:
        """Mean of real scores only. Empty cells and 0 are ignored."""
        row = pd.to_numeric(row, errors="coerce")
        row = row.mask(row == 0)
        row = row.dropna()
        if len(row) == 0:
            return float("nan")
        return round(float(row.mean()), 1)

    @staticmethod
    def get_person_id(col_name) -> Optional[str]:
        match = _PERSON_ID_RE.search(str(col_name))
        return match.group(0) if match else None

    @staticmethod
    def get_person_name(col_name) -> str:
        match = re.search(r"[א-ת\s()']+", str(col_name))
        return match.group(0).strip() if match else ""

    def get_question_heb(self, col_name) -> str:
        raw = str(col_name).strip()
        cleaned = re.sub(r"\s*-\s*Q\d+\s*$", "", raw, flags=re.I).strip()
        if _PERSON_ID_RE.fullmatch(cleaned):
            return ""
        best = None
        best_len = 0
        for v in self.var_names:
            heb = v.rsplit(" - ", 1)[-1].strip()
            for token in (v, heb):
                if token and token in cleaned and len(token) > best_len:
                    best = v
                    best_len = len(token)
        if best:
            return best
        if " - " in cleaned:
            return cleaned.split(" - ", 1)[1].strip()
        return cleaned

    def generate_person_df(
        self,
        df: pd.DataFrame,
        pid: str,
        rater_id_col: Optional[str] = None,
        exclude_self: bool = False,
    ) -> pd.DataFrame:
        sub = df.loc[:, [self.get_person_id(c) == str(pid) for c in df.columns]]
        if sub.shape[1] == 0:
            return pd.DataFrame(columns=["id", "question", "rate"])
        if exclude_self and rater_id_col and rater_id_col in df.columns:
            sub = sub[df[rater_id_col].map(normalize_person_id) != str(pid)]

        # One row per question, over all of the student's columns for it: a student
        # written under two IDs has two columns per question once they are united.
        by_question: dict[str, list[int]] = {}
        for i, col in enumerate(sub.columns):
            by_question.setdefault(self.get_question_heb(col), []).append(i)
        p = pd.DataFrame(
            {
                "id": str(pid),
                "question": list(by_question),
                "rate": [
                    self.safe_mean(pd.Series(sub.iloc[:, idx].to_numpy().ravel()))
                    for idx in by_question.values()
                ],
            }
        )
        p = p[p["question"].astype(str).str.len() > 1]
        p = p[p["rate"].notna()]
        return p[["id", "question", "rate"]].reset_index(drop=True)

    @staticmethod
    def read_file(path: Path, is_self: bool = False) -> pd.DataFrame:
        if is_self:
            return pd.read_excel(path)
        return pd.read_excel(path, header=[1, 2])

    @staticmethod
    def process_columns(columns) -> pd.Index:
        return columns.to_flat_index().map(
            lambda x: " - ".join([item for item in x if "Unnamed" not in str(item)])
        )

    def process_file(self, path: Path, is_self: bool = False, drop: bool = False) -> pd.DataFrame:
        df = self.read_file(path, is_self=is_self)
        if not is_self:
            df.columns = self.process_columns(df.columns)
        if drop:
            df = df.drop(columns=COLS_TO_DROP, errors="ignore")
        return df

    def columns_without_id(self, path: Path) -> dict[str, int]:
        """Score columns whose header has no ID, so they belong to no student: {header: count}."""
        df = self.process_file(path, is_self=False, drop=True)
        out: dict[str, int] = {}
        for i, col in enumerate(df.columns):
            label = re.sub(r"\s*-\s*Q\d+\s*$", "", str(col), flags=re.I).strip()
            if not label or self.get_person_id(col) or any(h in label for h in _ATZMIT_META_HINTS):
                continue
            answers = df.iloc[:, i].dropna()
            if len(answers) and pd.to_numeric(answers, errors="coerce").between(0, 10).all():
                out[label] = out.get(label, 0) + 1
        return out

    def read_segel(self, path: Path) -> pd.DataFrame:
        df = self.process_file(path, is_self=False, drop=False)
        df = df.drop(columns=[c for c in COLS_TO_DROP if c in df.columns], errors="ignore")
        ids = list(dict.fromkeys(self.get_person_id(c) for c in df.columns[1:]))
        ids = [i for i in ids if i]
        out = pd.concat(
            [
                self.generate_person_df(df, i, rater_id_col="מזהה משיב", exclude_self=False)
                for i in ids
            ],
            ignore_index=True,
        )
        out["type"] = TYPE_SEGEL
        return out

    def read_amitim(self, path: Path) -> pd.DataFrame:
        df = self.process_file(path, is_self=False, drop=False)
        df = df.drop(columns=[c for c in COLS_TO_DROP if c in df.columns], errors="ignore")
        ids = list({self.get_person_id(c) for c in df.columns[1:]})
        ids = [i for i in ids if i]
        out = pd.concat(
            [
                self.generate_person_df(df, i, rater_id_col="מזהה משיב", exclude_self=True)
                for i in ids
            ],
            ignore_index=True,
        )
        out["type"] = TYPE_AMITIM
        return out

    def _self_questions(self, data: pd.DataFrame, answer_idxs: list[int]) -> list[Optional[str]]:
        """The VAR question of each self-evaluation answer column; None = not in VAR.

        Goes by the question codes, so a VAR file with only some of the questions
        does not shift the answers. Without codes, columns and VAR go by order.
        """
        from app.rikuz_builder import _question_number

        codes = [""] * len(answer_idxs)
        if len(data):
            codes = [str(data.iloc[0, i]).strip().upper() for i in answer_idxs]
        by_number: dict[int, str] = {}
        for q in self.var_names:
            number = _question_number(q)
            if number is not None:
                by_number.setdefault(number, q)
        if by_number and any(c in _SELF_CODES for c in codes):
            out = [by_number.get(_SELF_CODES.index(c)) if c in _SELF_CODES else None for c in codes]
            # questions outside the profile: only when it is clear which is which
            extra_cols = [k for k, c in enumerate(codes) if c not in _SELF_CODES]
            extra_vars = [q for q in self.var_names if q not in by_number.values()]
            if len(extra_cols) == len(extra_vars):
                for k, q in zip(extra_cols, extra_vars):
                    out[k] = q
            return out
        if len(answer_idxs) != len(self.var_names):
            self.notes.append(
                f"בקובץ ההערכה העצמית יש {len(answer_idxs)} שאלות וב-VAR יש {len(self.var_names)}, "
                "ואין בקובץ קודי שאלות מוכרים. השאלות הותאמו לפי הסדר — כדאי לבדוק את הציונים העצמיים"
            )
        return (list(self.var_names) + [None] * len(answer_idxs))[: len(answer_idxs)]

    def read_atzmit(self, path: Path) -> pd.DataFrame:
        df = pd.read_excel(path, header=None)
        df = df.dropna(how="all")
        if df.empty:
            return pd.DataFrame(columns=["id", "question", "rate", "type"])

        header_row = None
        for i in range(min(12, len(df))):
            joined = " ".join(str(v) for v in df.iloc[i].tolist() if pd.notna(v))
            if "מזהה משיב" in joined or ("מזהה" in joined and "שם פרטי" in joined):
                header_row = i
                break

        if header_row is None:
            id_idx = 0
            data = df
            answer_idxs = list(range(1, df.shape[1]))
        else:
            headers = ["" if pd.isna(v) else str(v) for v in df.iloc[header_row].tolist()]
            data = df.iloc[header_row + 1 :].copy()
            id_idx = next((i for i, h in enumerate(headers) if "מזהה משיב" in h), None)
            if id_idx is None:
                best_i, best_n = 0, -1
                for i in range(data.shape[1]):
                    n = sum(1 for v in data.iloc[:, i] if normalize_person_id(v))
                    if n > best_n:
                        best_i, best_n = i, n
                id_idx = best_i
            answer_idxs = []
            for i, h in enumerate(headers):
                if i == id_idx:
                    continue
                if any(hint in h for hint in _ATZMIT_META_HINTS):
                    continue
                col = pd.to_numeric(data.iloc[:, i], errors="coerce")
                valid = col.dropna()
                if len(valid) >= 3 and float((valid.between(1, 10)).mean()) >= 0.7:
                    answer_idxs.append(i)
            if answer_idxs:
                # Answers are matched to questions by position, so a question that few
                # students answered must not be skipped: keep the whole run of columns.
                answer_idxs = [
                    i
                    for i in range(answer_idxs[0], answer_idxs[-1] + 1)
                    if i != id_idx and not any(hint in headers[i] for hint in _ATZMIT_META_HINTS)
                ]
            else:
                answer_idxs = [i for i in range(data.shape[1]) if i != id_idx]

        questions = self._self_questions(data, answer_idxs)
        dfs = []
        for _, row in data.iterrows():
            pid = normalize_person_id(row.iloc[id_idx] if id_idx < len(row) else None)
            if not pid:
                continue
            rates = pd.to_numeric(row.iloc[answer_idxs], errors="coerce")
            for question, rate in zip(questions, rates):
                if question is None or pd.isna(rate) or float(rate) == 0:
                    continue
                dfs.append(
                    {
                        "id": pid,
                        "question": question,
                        "rate": float(rate),
                    }
                )

        out = pd.DataFrame(dfs) if dfs else pd.DataFrame(columns=["id", "question", "rate"])
        out["type"] = TYPE_ATZMIT
        return out

    def build_all(
        self,
        atzmit_path: Path,
        segel_path: Path,
        amitim_path: Optional[Path] = None,
        period: str = "START_OF_YEAR",
    ) -> pd.DataFrame:
        parts = [self.read_atzmit(atzmit_path), self.read_segel(segel_path)]
        if amitim_path and amitim_path.exists():
            parts.append(self.read_amitim(amitim_path))
        df = pd.concat(parts, ignore_index=True)
        df.insert(1, "period", period)
        df = df[["id", "period", "type", "question", "rate"]]
        return df

    def get_table_file(self, segel_path: Path, segel_df: pd.DataFrame) -> pd.DataFrame:
        names = {}
        for c in self.process_file(segel_path, is_self=False, drop=True).columns:
            pid = self.get_person_id(c)
            pname = self.get_person_name(c) if pid else None
            if pid and pname:
                names[pid] = pname
        df = segel_df.copy()
        df["name"] = df["id"].map(names)
        t = df.pivot_table(
            index=["id", "name"],
            columns="question",
            values="rate",
            aggfunc="mean",
        )
        ordered_cols = [q for q in self.var_names if q in t.columns]
        other_cols = [c for c in t.columns if c not in ordered_cols]
        t = t[ordered_cols + other_cols]
        t.index.names = [None, None]
        t.columns.name = None
        return t

    def get_segel_scores_file(self, segel_path: Path) -> pd.DataFrame:
        df = self.process_file(segel_path, is_self=False, drop=False)
        for col in ["שם משפחה משיב", "שם פרטי משיב"]:
            if col not in df.columns:
                df[col] = ""
        df["שם משיב"] = (
            df["שם פרטי משיב"].astype(str).str.strip()
            + " "
            + df["שם משפחה משיב"].astype(str).str.strip()
        )
        df = df.set_index("שם משיב")
        df = df.drop(
            columns=[c for c in COLS_TO_DROP + ["מזהה משיב"] if c in df.columns],
            errors="ignore",
        )
        names = {
            self.get_person_id(c): self.get_person_name(c)
            for c in df.columns
            if self.get_person_id(c)
        }
        detected_questions = list({self.get_question_heb(c) for c in df.columns})
        questions = [q for q in self.var_names if q in detected_questions] + [
            q for q in detected_questions if q not in self.var_names
        ]
        dfs = []
        for q in questions:
            # By position: several columns can carry exactly the same header, and picking
            # them by name would return every one of them once per occurrence.
            q_idx = [
                i
                for i, c in enumerate(df.columns)
                if self.get_person_id(c) and self.get_question_heb(c) == q
            ]
            if not q_idx:
                continue
            q_df = df.iloc[:, q_idx].apply(pd.to_numeric, errors="coerce")
            q_df = q_df.mask(q_df == 0)
            q_df.columns = [self.get_person_id(df.columns[i]) for i in q_idx]
            if q_df.empty:
                continue
            q_df = q_df.T
            q_df = q_df.groupby(level=0).mean()
            q_df["name"] = q_df.index.map(lambda x: names.get(x, ""))
            q_df = q_df.reset_index().drop_duplicates(subset=["index"]).set_index(["index", "name"])
            q_df = pd.concat([q_df], keys=[q], axis=1)
            dfs.append(q_df)
        if not dfs:
            raise ValueError("לא נמצאו נתוני סגל לבניית הקובץ")
        result = pd.concat(dfs, axis=1)
        result.index.names = [None, None]
        result.columns.names = [None, None]
        return result


GROUPS_DIR = "groups"  # uploads/groups/<group>/{atzmit,segel,amitim}.xlsx


def _unique_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Number repeated column labels (two raters with the same name) so tables can be stacked."""
    seen: dict = {}
    cols = []
    for c in df.columns:
        n = seen.get(c, 0)
        seen[c] = n + 1
        if n:
            c = (*c[:-1], f"{c[-1]} ({n + 1})") if isinstance(c, tuple) else f"{c} ({n + 1})"
        cols.append(c)
    out = df.copy()
    out.columns = pd.MultiIndex.from_tuples(cols) if isinstance(df.columns, pd.MultiIndex) else cols
    return out


def list_group_dirs(uploads_dir: Path) -> list[Path]:
    """Group folders of a multi-group program, in name order."""
    root = uploads_dir / GROUPS_DIR
    if not root.exists():
        return []
    def natural(d: Path):  # "קבוצה 10" after "קבוצה 2"
        return [int(x) if x.isdigit() else x for x in re.split(r"(\d+)", d.name)]

    return sorted((d for d in root.iterdir() if d.is_dir()), key=natural)


def build_database(
    uploads_dir: Path,
    data_dir: Path,
    period: str = "START_OF_YEAR",
    include_peers: bool = True,
    group_dirs: Optional[list[Path]] = None,
) -> dict:
    """Build database and auxiliary files; return summary metadata.

    With group_dirs, each group's self/staff/peer files are read on their own
    (their columns differ per group) and the results are combined into one
    program-level database. ids and var_names are shared by all groups.
    """
    var_names_path = resolve_input_file(uploads_dir, "var_names")
    if var_names_path is None:
        raise FileNotFoundError("חסר קובץ var_names.xlsx")
    builder = DatabaseBuilder(var_names_path)

    sets = (
        [(g / "atzmit.xlsx", g / "segel.xlsx", g / "amitim.xlsx") for g in group_dirs]
        if group_dirs
        else [(uploads_dir / "atzmit.xlsx", uploads_dir / "segel.xlsx", uploads_dir / "amitim.xlsx")]
    )
    df = pd.concat(
        [
            builder.build_all(
                atzmit_path=a,
                segel_path=s,
                amitim_path=m if include_peers and m.exists() else None,
                period=period,
            )
            for a, s, m in sets
        ],
        ignore_index=True,
    )

    ids_path = resolve_input_file(uploads_dir, "ids")
    roster: set[int] = set()
    if ids_path is not None:
        _names, all_ids = load_ids_table(ids_path)
        roster = expand_id_set(all_ids)
        if roster and not df.empty:
            df = df.copy()
            df["_id_num"] = pd.to_numeric(df["id"], errors="coerce")
            keep = df["_id_num"].apply(
                lambda v: False if pd.isna(v) else bool(expand_id_set([int(v)]) & roster)
            )
            df = df.loc[keep].drop(columns=["_id_num"])

    tables, score_tables = [], []
    for _a, segel_path, _m in sets:
        segel_df = builder.read_segel(segel_path)
        if roster and not segel_df.empty:
            segel_df = segel_df.copy()
            segel_df["_id_num"] = pd.to_numeric(segel_df["id"], errors="coerce")
            keep = segel_df["_id_num"].apply(
                lambda v: False if pd.isna(v) else bool(expand_id_set([int(v)]) & roster)
            )
            segel_df = segel_df.loc[keep].drop(columns=["_id_num"])
        tables.append(builder.get_table_file(segel_path, segel_df))
        score_tables.append(builder.get_segel_scores_file(segel_path))
    table_df = pd.concat(tables) if len(tables) > 1 else tables[0]
    # Different groups have different staff raters: keep every rater column.
    if len(score_tables) > 1:
        segel_scores_df = pd.concat([_unique_columns(t) for t in score_tables], sort=False)
    else:
        segel_scores_df = score_tables[0]
    if len(tables) > 1:
        ordered = [q for q in builder.var_names if q in table_df.columns]
        table_df = table_df[ordered + [c for c in table_df.columns if c not in ordered]]
    if roster and not segel_scores_df.empty:
        level0 = segel_scores_df.index.get_level_values(0)
        mask = []
        for pid in level0:
            try:
                mask.append(bool(expand_id_set([int(float(pid))]) & roster))
            except (TypeError, ValueError):
                mask.append(False)
        segel_scores_df = segel_scores_df.loc[mask]

    without_id: list[tuple[str, str, int]] = []
    for _a, segel_path, amitim_path in sets:
        for kind, path in ((TYPE_SEGEL, segel_path), (TYPE_AMITIM, amitim_path)):
            if path.exists() and (kind == TYPE_SEGEL or include_peers):
                found = builder.columns_without_id(path)
                without_id += [(kind, label, n) for label, n in found.items()]

    csv_path = data_dir / "database.csv"
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")

    xlsx_path = data_dir / "database.xlsx"
    df.to_excel(xlsx_path, index=False)

    table_df.to_excel(data_dir / "table.xlsx")
    segel_scores_df.to_excel(data_dir / "segel-scores.xlsx")

    type_counts = df["type"].value_counts().to_dict() if not df.empty else {}
    return {
        "dataframe": df,
        "csv_path": csv_path,
        "student_count": df["id"].nunique(),
        "question_count": df["question"].nunique(),
        "type_counts": type_counts,
        "row_count": len(df),
        "columns_without_id": without_id,
        "notes": builder.notes,
    }
