# -*- coding: utf-8 -*-
"""Load ids / var_names from Excel (preferred) or CSV (legacy snapshots)."""

from __future__ import annotations

from pathlib import Path
from typing import Optional

import pandas as pd

_EXCEL_SUFFIXES = {".xlsx", ".xls"}


def resolve_input_file(folder: Path, stem: str) -> Optional[Path]:
    """Prefer .xlsx, then .xls, then legacy .csv."""
    for suffix in (".xlsx", ".xls", ".csv"):
        path = folder / f"{stem}{suffix}"
        if path.exists():
            return path
    return None


def load_var_names(path: Path) -> list[str]:
    if path.suffix.lower() in _EXCEL_SUFFIXES:
        df = pd.read_excel(path, header=None)
        if df.empty:
            return []
        first = str(df.iloc[0, 0]).strip().lower()
        if first in {"var_names", "var_nams", "varnames", "question", "שם שאלה"}:
            df = df.iloc[1:]
        return [
            str(x).strip().strip('"')
            for x in df.iloc[:, 0]
            if pd.notna(x) and str(x).strip()
        ]

    lines = path.read_text(encoding="utf-8-sig").splitlines()
    return [line.strip().strip('"') for line in lines if line.strip()]


TYPE_VALUES = {"עצמית", "סגל", "עמיתים"}
PERIOD_VALUES = {"START_OF_YEAR", "MID_YEAR", "END_OF_YEAR"}
DB_COLUMNS = ["id", "period", "type", "question", "rate"]


def repair_mojibake(text: str) -> str:
    """Fix Hebrew that was decoded with the wrong Windows encoding."""
    if not text:
        return text
    if "א" <= text[0] <= "ת" or any("א" <= c <= "ת" for c in text[:8]):
        return text
    if "׳" not in text and "â" not in text:
        return text
    for enc in ("cp1255", "cp1252", "latin-1"):
        try:
            fixed = text.encode(enc).decode("utf-8")
            if any("א" <= c <= "ת" for c in fixed):
                return fixed
        except Exception:
            continue
    return text


def full_name(first: str, last: str) -> str:
    """Join first + last name without repeating words.

    Some rosters put the full name in both columns (or the last name inside the
    first-name column); those must not show the name twice.
    """
    first = " ".join((first or "").split())
    last = " ".join((last or "").split())
    if not last or last == first or f" {last} " in f" {first} ":
        name = first
    elif not first or f" {first} " in f" {last} ":
        name = last
    else:
        name = f"{first} {last}"
    words = name.split()
    # Collapse a name written twice in a row, e.g. "A B A B" -> "A B".
    n = len(words)
    if n % 2 == 0 and n and words[: n // 2] == words[n // 2 :]:
        words = words[: n // 2]
    return " ".join(words)


def load_ids_table(path: Path) -> tuple[dict[int, str], list[int]]:
    if path.suffix.lower() in _EXCEL_SUFFIXES:
        df = pd.read_excel(path)
    else:
        df = pd.read_csv(path, encoding="utf-8-sig")

    if df.shape[1] < 3:
        return {}, []

    cols = [str(c).strip() for c in df.columns]
    df.columns = cols

    def find_col(needles: list[str], fallback_index: int) -> str:
        for col in cols:
            cl = col.lower()
            for n in needles:
                if n in cl or n in col:
                    return col
        return cols[fallback_index]

    first_col = find_col(["שם פרטי", "first"], 0)
    last_col = find_col(["שם משפחה", "last"], 1)
    id_col = find_col(["מזהה", "ת.ז", "תז", "id"], 2)

    name_per_id: dict[int, str] = {}
    all_ids: list[int] = []
    for row in df.itertuples(index=False, name=None):
        rec = dict(zip(cols, row))
        first = rec.get(first_col)
        last = rec.get(last_col)
        id_raw = rec.get(id_col)
        first = "" if pd.isna(first) else repair_mojibake(str(first).strip())
        last = "" if pd.isna(last) else repair_mojibake(str(last).strip())
        id_raw = "" if pd.isna(id_raw) else str(id_raw).strip().split(".")[0]
        if not id_raw.isdigit():
            continue
        sid = int(id_raw)
        name_per_id[sid] = full_name(first, last)
        all_ids.append(sid)
    return name_per_id, all_ids


def expand_id_set(ids) -> set[int]:
    """Accept 8/9-digit ID variants so roster matching is stable."""
    out: set[int] = set()
    for sid in ids or []:
        try:
            s = str(int(float(sid)))
        except Exception:
            continue
        for alt in {s, s[-9:], s[-8:], s.lstrip("0") or "0", s.zfill(9), s.zfill(8)}:
            if alt.isdigit():
                out.add(int(alt))
    return out


def id_in_roster(sid, roster_ids: set[int]) -> bool:
    return bool(expand_id_set([sid]) & roster_ids)


def read_csv_flexible(path: Path, header="infer") -> pd.DataFrame:
    """Read CSV trying common encodings and separators (comma / semicolon / tab)."""
    encodings = ("utf-8-sig", "utf-8", "cp1255", "cp1252", "latin-1")
    seps = (",", ";", "\t")
    best: Optional[pd.DataFrame] = None
    best_cols = -1
    last_err: Optional[Exception] = None
    for enc in encodings:
        for sep in seps:
            try:
                df = pd.read_csv(path, encoding=enc, sep=sep, header=header)
            except Exception as exc:
                last_err = exc
                continue
            ncols = int(df.shape[1])
            if ncols > best_cols:
                best = df
                best_cols = ncols
    if best is None:
        raise ValueError(f"לא ניתן לקרוא את הקובץ {path.name}") from last_err
    return best


def csv_var_names_to_xlsx(src: Path, dest: Path) -> None:
    names = load_var_names(src)
    dest.parent.mkdir(parents=True, exist_ok=True)
    pd.DataFrame(names).to_excel(dest, index=False, header=False)


def csv_ids_to_xlsx(src: Path, dest: Path) -> None:
    df = read_csv_flexible(src)
    dest.parent.mkdir(parents=True, exist_ok=True)
    df.to_excel(dest, index=False)


def convert_csv_to_xlsx(src: Path, dest: Path, kind: str) -> None:
    """Convert an uploaded CSV into the Excel file the pipeline expects."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    stem = kind.replace(".xlsx", "").replace(".csv", "")
    if stem == "var_names":
        csv_var_names_to_xlsx(src, dest)
        return
    if stem == "ids":
        csv_ids_to_xlsx(src, dest)
        return
    if stem == "database":
        df = load_database_frame(src)
        df.to_excel(dest, index=False)
        return
    # Survey files: keep every row, including the original header rows
    df = read_csv_flexible(src, header=None)
    df.to_excel(dest, index=False, header=False)


def _col_looks_like_types(series: pd.Series) -> bool:
    vals = {str(v).strip() for v in series.dropna().head(30)}
    return len(vals & TYPE_VALUES) > 0


def _col_looks_like_period(series: pd.Series) -> bool:
    vals = {str(v).strip() for v in series.dropna().head(30)}
    return len(vals & PERIOD_VALUES) > 0


def normalize_database_columns(df: pd.DataFrame, default_period: str = "START_OF_YEAR") -> pd.DataFrame:
    """Force a stable column order: id, period, type, question, rate."""
    if df.empty:
        return pd.DataFrame(columns=DB_COLUMNS)

    df = df.copy()
    lower = [str(c).strip().lower() for c in df.columns]
    named = {name: df.columns[i] for i, name in enumerate(lower)}

    if {"id", "question", "rate"}.issubset(named) and "type" in named:
        type_series = df[named["type"]]
        if _col_looks_like_types(type_series):
            out = pd.DataFrame(
                {
                    "id": df[named["id"]],
                    "period": df[named["period"]] if "period" in named else default_period,
                    "type": df[named["type"]],
                    "question": df[named["question"]],
                    "rate": df[named["rate"]],
                }
            )
            return out
        # Header names don't match the data — detect by values instead.

    n = df.shape[1]
    if n == 4:
        # Classic export: id, question, rate, type
        if _col_looks_like_types(df.iloc[:, 3]):
            df.columns = ["id", "question", "rate", "type"]
        elif _col_looks_like_types(df.iloc[:, 2]):
            df.columns = ["id", "question", "type", "rate"]
        else:
            df.columns = ["id", "question", "rate", "type"]
        df.insert(1, "period", default_period)
        return df[["id", "period", "type", "question", "rate"]]

    if n >= 5:
        c0, c1, c2, c3, c4 = (df.iloc[:, i] for i in range(5))
        if _col_looks_like_period(c1) and _col_looks_like_types(c4):
            df = df.iloc[:, :5].copy()
            df.columns = ["id", "period", "question", "rate", "type"]
        elif _col_looks_like_period(c1) and _col_looks_like_types(c2):
            df = df.iloc[:, :5].copy()
            df.columns = ["id", "period", "type", "question", "rate"]
        else:
            df = df.iloc[:, :5].copy()
            df.columns = DB_COLUMNS
        return df[DB_COLUMNS]

    return df


def load_database_frame(path: Path, default_period: str = "START_OF_YEAR") -> pd.DataFrame:
    columns = DB_COLUMNS
    if not path.exists():
        return pd.DataFrame(columns=columns)
    if path.suffix.lower() in _EXCEL_SUFFIXES:
        df = pd.read_excel(path)
        return normalize_database_columns(df, default_period=default_period)
    peek = path.read_text(encoding="utf-8-sig", errors="ignore")[:80].lstrip().lower()
    if peek.startswith("id"):
        df = pd.read_csv(path, encoding="utf-8-sig")
    else:
        df = pd.read_csv(path, header=None, encoding="utf-8-sig")
    return normalize_database_columns(df, default_period=default_period)


def ensure_xlsx_copy(src_dir: Path, dest_dir: Path, stem: str) -> Optional[str]:
    """Copy stem.xlsx, or convert legacy stem.csv → xlsx. Returns dest filename or None."""
    dest_dir.mkdir(parents=True, exist_ok=True)
    xlsx_src = src_dir / f"{stem}.xlsx"
    csv_src = src_dir / f"{stem}.csv"
    dest = dest_dir / f"{stem}.xlsx"
    if xlsx_src.exists():
        if xlsx_src.resolve() != dest.resolve():
            dest.write_bytes(xlsx_src.read_bytes())
        return dest.name
    if not csv_src.exists():
        return None
    if stem == "var_names":
        csv_var_names_to_xlsx(csv_src, dest)
    elif stem == "ids":
        csv_ids_to_xlsx(csv_src, dest)
    else:
        convert_csv_to_xlsx(csv_src, dest, stem)
    return dest.name
