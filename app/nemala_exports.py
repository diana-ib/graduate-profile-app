# -*- coding: utf-8 -*-
"""Nemala end-of-year exports: participant list, staff list, name validation."""

from __future__ import annotations

import re
import shutil
from collections import defaultdict
from pathlib import Path
from typing import Any, Optional

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

from app.config import COLS_TO_DROP
from app.database_builder import DatabaseBuilder, normalize_person_id
from app.tabular_io import load_ids_table, load_var_names

_HEB_NAME_RE = re.compile(r"[א-ת][א-ת\s()'\u05F3\-]*")
_META_HINTS = ("מזהה משיב", "מספר סקר", "שם פרטי משיב", "שם משפחה משיב", "דוא", "טלפון", "שפה משיב")


def _norm_name(s: str) -> str:
    s = (s or "").strip()
    s = s.replace("׳", "'").replace("'", "").replace("-", " ")
    s = re.sub(r"\s+", " ", s)
    return s


def _extract_name_from_col(col: str) -> str:
    m = _HEB_NAME_RE.search(str(col))
    return m.group(0).strip() if m else ""


def _extract_id_from_col(col: str) -> Optional[str]:
    m = re.search(r"\d{8,10}", str(col))
    return m.group(0) if m else None


def _extract_question_key(col: str) -> str:
    """Stable question key from a Nemala wide column header."""
    parts = [p.strip() for p in str(col).split(" - ") if p.strip()]
    # drop Q-codes and segments that contain the person id
    kept = []
    for p in parts:
        if re.fullmatch(r"Q\d+", p, flags=re.I):
            continue
        if re.search(r"\d{8,10}", p):
            continue
        if any(h in p for h in _META_HINTS):
            continue
        kept.append(p)
    if not kept:
        return str(col)
    # prefer Hebrew tail if bilingual
    for p in reversed(kept):
        if re.search(r"[א-ת]{4,}", p):
            return p
    return kept[-1]


def _last_name_token(name: str) -> str:
    parts = _norm_name(name).split()
    return parts[-1] if parts else ""


def _names_similar_family(a: str, b: str) -> bool:
    """True if last names look related (אבו/אבי סבית etc.)."""
    na, nb = _norm_name(a), _norm_name(b)
    if not na or not nb:
        return False
    la, lb = _last_name_token(a), _last_name_token(b)
    if la and lb and (la == lb or la in lb or lb in la):
        return True
    # shared distinctive token like סבית / אלסאנע
    ta, tb = set(na.split()), set(nb.split())
    shared = ta & tb
    shared -= {"אבו", "אבי", "אל", "בן", "בת"}
    return len(shared) >= 1


def iter_nemala_person_columns(path: Path) -> list[dict[str, str]]:
    """Return [{id, name, question, column}, ...] from a Nemala staff export."""
    raw = pd.read_excel(path, header=None)
    header_row = 1
    for i in range(min(5, len(raw))):
        joined = " ".join(str(v) for v in raw.iloc[i].tolist() if pd.notna(v))
        if "מזהה משיב" in joined:
            header_row = i
            break
    df = pd.read_excel(path, header=[header_row, header_row + 1])
    flat_cols = []
    for a, b in df.columns:
        parts = [str(x) for x in (a, b) if "Unnamed" not in str(x)]
        flat_cols.append(" - ".join(parts) if parts else str(a))

    rows: list[dict[str, str]] = []
    for col in flat_cols:
        if any(h in str(col) for h in _META_HINTS):
            continue
        pid = _extract_id_from_col(col)
        if not pid:
            continue
        name = _extract_name_from_col(col)
        if not name:
            continue
        rows.append(
            {
                "id": pid,
                "name": name,
                "question": _extract_question_key(col),
                "column": str(col)[:120],
            }
        )
    return rows


def apply_orphan_name_fixes(
    nemala_paths: list[Path],
    issues: list[dict[str, Any]],
    output_dir: Path,
) -> dict[str, Any]:
    """
    Auto-fix suspected name typos in Nemala headers.

    For each issue with a suggested name/ID:
    - rewrite the rare (wrong) column header to the suggested name + ID
    - if the suggested person already has a column for that question, merge
      numeric values into it and drop the rare column

    Returns fixed file paths + log of applied fixes.
    """
    fixable = [
        i
        for i in issues
        if i.get("ת.ז. מוצעת") and i.get("שם מוצע") and i.get("ת.ז. חשודה")
    ]
    if not fixable:
        return {"fixed_paths": list(nemala_paths), "applied": [], "message": "אין תיקונים להחיל"}

    output_dir.mkdir(parents=True, exist_ok=True)
    applied: list[str] = []
    fixed_paths: list[Path] = []

    # group fixes by rare id for quick lookup
    by_rare: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for iss in fixable:
        by_rare[str(iss["ת.ז. חשודה"])].append(iss)

    for src in nemala_paths:
        if not src.exists():
            continue
        raw = pd.read_excel(src, header=None)
        header_row = 1
        for i in range(min(5, len(raw))):
            joined = " ".join(str(v) for v in raw.iloc[i].tolist() if pd.notna(v))
            if "מזהה משיב" in joined:
                header_row = i
                break

        # Build map of existing (id, question) -> column index after planned rewrites
        headers = ["" if pd.isna(v) else str(v) for v in raw.iloc[header_row].tolist()]
        qcode_row = header_row + 1 if header_row + 1 < len(raw) else None

        # First pass: rewrite rare headers to suggested
        cols_to_drop: set[int] = set()
        file_applied = 0
        for col_idx, header in enumerate(headers):
            rare_pid = _extract_id_from_col(header)
            if not rare_pid or rare_pid not in by_rare:
                continue
            name = _extract_name_from_col(header)
            qkey = _extract_question_key(header)
            for iss in by_rare[rare_pid]:
                sug_pid = str(iss["ת.ז. מוצעת"])
                sug_name = str(iss["שם מוצע"])
                # match question loosely
                iss_q = str(iss.get("שאלה") or "")
                if iss_q and iss_q not in qkey and qkey not in iss_q:
                    # still allow if this rare id only appears once overall
                    if len(by_rare[rare_pid]) > 1:
                        continue
                # Does suggested already have a column for this question?
                existing_col = None
                for j, h2 in enumerate(headers):
                    if j == col_idx or j in cols_to_drop:
                        continue
                    if _extract_id_from_col(h2) == sug_pid and (
                        _extract_question_key(h2) == qkey
                        or iss_q in _extract_question_key(h2)
                        or _extract_question_key(h2) in iss_q
                    ):
                        existing_col = j
                        break

                new_header = header
                # replace id then name (name may contain spaces)
                new_header = re.sub(re.escape(rare_pid), sug_pid, new_header, count=1)
                if name:
                    new_header = new_header.replace(name, sug_name, 1)
                else:
                    new_header = f"{sug_name} {sug_pid}" + (
                        f" - {qkey}" if qkey else ""
                    )

                if existing_col is not None:
                    # merge values into existing column, drop rare
                    for r in range(qcode_row + 1 if qcode_row is not None else header_row + 1, len(raw)):
                        rare_val = raw.iloc[r, col_idx]
                        exist_val = raw.iloc[r, existing_col]
                        rare_num = pd.to_numeric(rare_val, errors="coerce")
                        exist_num = pd.to_numeric(exist_val, errors="coerce")
                        if pd.isna(exist_num) and not pd.isna(rare_num):
                            raw.iat[r, existing_col] = rare_val
                        elif not pd.isna(exist_num) and not pd.isna(rare_num):
                            raw.iat[r, existing_col] = round((float(exist_num) + float(rare_num)) / 2, 1)
                    cols_to_drop.add(col_idx)
                    applied.append(
                        f"{src.name}: אוחד «{name or rare_pid}» → «{sug_name}» "
                        f"(ת.ז. {sug_pid}) בשאלה «{qkey}»"
                    )
                else:
                    raw.iat[header_row, col_idx] = new_header
                    headers[col_idx] = new_header
                    applied.append(
                        f"{src.name}: תוקן כותרת «{name or rare_pid}» → «{sug_name}» "
                        f"(ת.ז. {sug_pid}) בשאלה «{qkey}»"
                    )
                file_applied += 1
                break

        if cols_to_drop:
            keep = [c for c in range(raw.shape[1]) if c not in cols_to_drop]
            raw = raw.iloc[:, keep]

        dest = output_dir / f"{src.stem}_מתוקן.xlsx"
        if file_applied:
            raw.to_excel(dest, index=False, header=False)
        else:
            shutil.copy2(src, dest)
        fixed_paths.append(dest)

    return {
        "fixed_paths": fixed_paths,
        "applied": applied,
        "message": f"הוחלו {len(applied)} תיקונים" if applied else "לא הוחל תיקון",
    }


def detect_orphan_name_typos(nemala_paths: list[Path]) -> list[dict[str, Any]]:
    """
    Detect likely name typos in Nemala headers:
    - A name/ID that appears in only 1 (or very few) questions
    - While another participant is missing exactly from that question
      (and usually has a similar family name)

    Example: «זינב אבי סבית» only on «גיבוש מסר», while «סלאם אבו סבית»
    appears on every other question but is missing there.
    """
    entries: list[dict[str, str]] = []
    for path in nemala_paths:
        if path.exists():
            entries.extend(iter_nemala_person_columns(path))
    if not entries:
        return []

    # id -> questions, id -> names
    id_questions: dict[str, set[str]] = defaultdict(set)
    id_names: dict[str, set[str]] = defaultdict(set)
    # question -> ids
    q_ids: dict[str, set[str]] = defaultdict(set)
    # (id, question) -> name used
    id_q_name: dict[tuple[str, str], str] = {}

    for e in entries:
        pid, name, q = e["id"], e["name"], e["question"]
        id_questions[pid].add(q)
        id_names[pid].add(name)
        q_ids[q].add(pid)
        id_q_name[(pid, q)] = name

    if not id_questions:
        return []

    counts = [len(qs) for qs in id_questions.values()]
    typical = max(counts) if counts else 0
    if typical < 3:
        return []

    # rare = appears in at most 1 question, or < 30% of typical
    rare_threshold = max(1, int(typical * 0.3))
    issues: list[dict[str, Any]] = []

    for rare_pid, qs in sorted(id_questions.items()):
        if len(qs) > rare_threshold:
            continue
        rare_name = sorted(id_names[rare_pid], key=len, reverse=True)[0]
        for q in qs:
            # candidates: people present in many questions but missing from this one
            candidates = []
            for other_pid, other_qs in id_questions.items():
                if other_pid == rare_pid:
                    continue
                if len(other_qs) < typical - 1:
                    continue
                if q in other_qs:
                    continue
                other_name = sorted(id_names[other_pid], key=len, reverse=True)[0]
                score = 0
                if _names_similar_family(rare_name, other_name):
                    score += 3
                # missing from exactly one question among typical set strengthens signal
                if len(other_qs) == typical - 1:
                    score += 2
                elif len(other_qs) >= typical - 2:
                    score += 1
                candidates.append((score, other_pid, other_name))

            candidates.sort(reverse=True)
            if candidates and candidates[0][0] >= 3:
                _, sug_pid, sug_name = candidates[0]
                issues.append(
                    {
                        "סוג": "חשד לטעות בשם בכותרת נמלה",
                        "חומרה": "שגיאה",
                        "שאלה": q,
                        "ת.ז. חשודה": rare_pid,
                        "שם חשוד": rare_name,
                        "מופיע בשאלות": len(qs),
                        "ת.ז. מוצעת": sug_pid,
                        "שם מוצע": sug_name,
                        "הודעה": (
                            f"בשאלה «{q}» מופיע «{rare_name}» (ת.ז. {rare_pid}) "
                            f"רק ב־{len(qs)} שאלה/ות, בעוד «{sug_name}» (ת.ז. {sug_pid}) "
                            f"מופיע כמעט בכל השאלות וחסר דווקא כאן. "
                            f"כדאי לבדוק אם צריך «{sug_name}» במקום «{rare_name}»."
                        ),
                    }
                )
            else:
                issues.append(
                    {
                        "סוג": "שם/ת.ז. נדירים בכותרות נמלה",
                        "חומרה": "אזהרה",
                        "שאלה": q,
                        "ת.ז. חשודה": rare_pid,
                        "שם חשוד": rare_name,
                        "מופיע בשאלות": len(qs),
                        "ת.ז. מוצעת": "",
                        "שם מוצע": "",
                        "הודעה": (
                            f"«{rare_name}» (ת.ז. {rare_pid}) מופיע רק ב־{len(qs)} שאלה/ות "
                            f"(מתוך ~{typical}). כדאי לבדוק אם יש טעות בשם או בת.ז. בכותרת."
                        ),
                    }
                )

    # de-dupe by rare id + question
    seen = set()
    unique = []
    for iss in issues:
        key = (iss.get("ת.ז. חשודה"), iss.get("שאלה"), iss.get("ת.ז. מוצעת"))
        if key in seen:
            continue
        seen.add(key)
        unique.append(iss)
    return unique


def parse_nemala_staff_file(path: Path) -> dict[str, Any]:
    """
    Parse a Nemala staff/peer wide export.
    Returns participants {id: set(names)}, staff rows, and flattened frame info.
    """
    raw = pd.read_excel(path, header=None)
    # Find header row with מזהה משיב
    header_row = 1
    for i in range(min(5, len(raw))):
        joined = " ".join(str(v) for v in raw.iloc[i].tolist() if pd.notna(v))
        if "מזהה משיב" in joined:
            header_row = i
            break

    df = pd.read_excel(path, header=[header_row, header_row + 1])
    flat_cols = []
    for a, b in df.columns:
        parts = [str(x) for x in (a, b) if "Unnamed" not in str(x)]
        flat_cols.append(" - ".join(parts) if parts else str(a))
    df.columns = flat_cols

    participants: dict[str, set[str]] = defaultdict(set)

    for col in df.columns:
        pid = _extract_id_from_col(col)
        if not pid:
            continue
        if any(h in str(col) for h in _META_HINTS):
            continue
        name = _extract_name_from_col(col)
        if name:
            participants[pid].add(name)

    # Staff (raters)
    staff: list[dict[str, Any]] = []
    id_col = next((c for c in df.columns if "מזהה משיב" in str(c)), None)
    first_col = next((c for c in df.columns if "שם פרטי משיב" in str(c)), None)
    last_col = next((c for c in df.columns if "שם משפחה משיב" in str(c)), None)
    phone_col = next((c for c in df.columns if "טלפון משיב" in str(c)), None)
    email_col = next((c for c in df.columns if "דוא" in str(c)), None)
    lang_col = next((c for c in df.columns if "שפה משיב" in str(c)), None)

    seen_staff: set[str] = set()
    if id_col is not None:
        for _, row in df.iterrows():
            pid = normalize_person_id(row.get(id_col))
            if not pid or pid in seen_staff:
                continue
            seen_staff.add(pid)
            first = "" if first_col is None or pd.isna(row.get(first_col)) else str(row.get(first_col)).strip()
            last = "" if last_col is None or pd.isna(row.get(last_col)) else str(row.get(last_col)).strip()
            phone = "" if phone_col is None or pd.isna(row.get(phone_col)) else str(row.get(phone_col)).strip()
            email = "" if email_col is None or pd.isna(row.get(email_col)) else str(row.get(email_col)).strip()
            lang = "" if lang_col is None or pd.isna(row.get(lang_col)) else str(row.get(lang_col)).strip()
            staff.append(
                {
                    "מזהה": pid,
                    "שם פרטי": first,
                    "שם משפחה": last,
                    'דוא"ל': email,
                    "טלפון": phone,
                    "שפה": lang,
                }
            )

    return {
        "participants": {k: set(v) for k, v in participants.items()},
        "staff": staff,
        "path": path,
        "dataframe": df,
    }


def validate_participant_names(
    participants: dict[str, set[str]],
    ids_path: Path,
) -> list[dict[str, Any]]:
    """Compare Nemala column names to ids roster; also flag ID with multiple names."""
    name_per_id, _ = load_ids_table(ids_path)
    roster = {str(k): v for k, v in name_per_id.items()}
    issues: list[dict[str, Any]] = []
    skipped: list[str] = []

    for pid, names in sorted(participants.items()):
        expected = roster.get(pid)
        if expected is None:
            # try truncated / padded
            for alt in (pid.lstrip("0"), pid[-9:], pid.zfill(9)):
                if alt in roster:
                    expected = roster[alt]
                    break

        if expected is None:
            skipped.append(pid)
            continue

        uniq = sorted({_norm_name(n) for n in names if n})
        if len(uniq) > 1:
            issues.append(
                {
                    "סוג": "שמות שונים לאותה ת.ז. בשאלות שונות",
                    "ת.ז.": pid,
                    "בנמלה": " | ".join(sorted(names)),
                    "ב־ids": expected or "",
                    "חומרה": "שגיאה",
                }
            )

        exp_n = _norm_name(expected)
        for n in names:
            nn = _norm_name(n)
            if not nn:
                continue
            if nn != exp_n and nn.replace(" ", "") != exp_n.replace(" ", ""):
                # allow substring soft match only if very close
                if nn not in exp_n and exp_n not in nn:
                    issues.append(
                        {
                            "סוג": "שם בנמלה שונה מ־ids",
                            "ת.ז.": pid,
                            "בנמלה": n,
                            "ב־ids": expected,
                            "חומרה": "שגיאה",
                        }
                    )

    # ids missing from Nemala
    for pid, name in roster.items():
        if pid not in participants and not any(pid in p or p in pid for p in participants):
            issues.append(
                {
                    "סוג": "חניך ב־ids לא מופיע בנמלה",
                    "ת.ז.": pid,
                    "בנמלה": "",
                    "ב־ids": name,
                    "חומרה": "אזהרה",
                }
            )

    if skipped:
        issues.append(
            {
                "סוג": "ת.ז. בנמלה שאינה ב־ids — דולגה",
                "ת.ז.": ", ".join(skipped[:12]) + ("…" if len(skipped) > 12 else ""),
                "בנמלה": f"{len(skipped)} משתתפים",
                "ב־ids": "",
                "חומרה": "אזהרה",
                "הודעה": (
                    f"{len(skipped)} משתתפים מופיעים בנמלה אבל לא ב־ids.xlsx — "
                    "לא יופקו להם כרטיסים ולא ייכנסו לריכוז/רשימת משתתפים."
                ),
            }
        )

    # de-dupe
    seen = set()
    unique = []
    for iss in issues:
        key = (iss["סוג"], iss["ת.ז."], iss["בנמלה"], iss["ב־ids"])
        if key in seen:
            continue
        seen.add(key)
        unique.append(iss)
    return unique


def write_participants_xlsx(
    participants: dict[str, set[str]],
    ids_path: Path,
    dest: Path,
) -> Path:
    name_per_id, all_ids = load_ids_table(ids_path)
    wb = Workbook()
    ws = wb.active
    ws.title = "גיליון1"
    headers = ["מזהה", "שם פרטי", "שם משפחה", 'דוא"ל', "טלפון", "שפה"]
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h)
        ws.cell(1, c).font = Font(bold=True)

    # Prefer roster order; fill names from ids, fallback Nemala
    rows_done: set[str] = set()
    r = 2
    for sid in all_ids:
        pid = str(sid)
        full = name_per_id.get(sid, "")
        parts = full.split(None, 1)
        first = parts[0] if parts else ""
        last = parts[1] if len(parts) > 1 else ""
        ws.cell(r, 1, sid)
        ws.cell(r, 2, first)
        ws.cell(r, 3, last)
        rows_done.add(pid)
        r += 1

    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest


def write_staff_xlsx(staff: list[dict[str, Any]], dest: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "רשימת משיבים"
    headers = ["מזהה", "שם פרטי", "שם משפחה", 'דוא"ל', "טלפון", "שפה"]
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h)
        ws.cell(1, c).font = Font(bold=True)
    for i, person in enumerate(staff, start=2):
        for c, h in enumerate(headers, 1):
            ws.cell(i, c, person.get(h, ""))
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest


def write_validation_xlsx(issues: list[dict[str, Any]], dest: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "בדיקת שמות"
    headers = [
        "חומרה",
        "סוג",
        "הודעה",
        "ת.ז.",
        "בנמלה",
        "ב־ids",
        "שאלה",
        "ת.ז. חשודה",
        "שם חשוד",
        "ת.ז. מוצעת",
        "שם מוצע",
    ]
    red = PatternFill("solid", fgColor="FFCCCC")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h)
        ws.cell(1, c).font = Font(bold=True)
    for i, iss in enumerate(issues, start=2):
        row = {
            "חומרה": iss.get("חומרה", ""),
            "סוג": iss.get("סוג", ""),
            "הודעה": iss.get("הודעה")
            or (
                f"{iss.get('בנמלה', '')} ↔ {iss.get('ב־ids', '')}".strip(" ↔")
                if iss.get("בנמלה") or iss.get("ב־ids")
                else ""
            ),
            "ת.ז.": iss.get("ת.ז.", "") or iss.get("ת.ז. חשודה", ""),
            "בנמלה": iss.get("בנמלה", "") or iss.get("שם חשוד", ""),
            "ב־ids": iss.get("ב־ids", "") or iss.get("שם מוצע", ""),
            "שאלה": iss.get("שאלה", ""),
            "ת.ז. חשודה": iss.get("ת.ז. חשודה", ""),
            "שם חשוד": iss.get("שם חשוד", ""),
            "ת.ז. מוצעת": iss.get("ת.ז. מוצעת", ""),
            "שם מוצע": iss.get("שם מוצע", ""),
        }
        for c, h in enumerate(headers, 1):
            ws.cell(i, c, row.get(h, ""))
        fill = red if iss.get("חומרה") == "שגיאה" else yellow
        for c in range(1, len(headers) + 1):
            ws.cell(i, c).fill = fill
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return dest


def merge_nemala_files(paths: list[Path]) -> dict[str, Any]:
    """Merge several Nemala staff exports (e.g. different groups)."""
    all_participants: dict[str, set[str]] = defaultdict(set)
    all_staff: dict[str, dict[str, Any]] = {}
    sources: list[Path] = []
    for path in paths:
        if not path.exists():
            continue
        parsed = parse_nemala_staff_file(path)
        sources.append(path)
        for pid, names in parsed["participants"].items():
            all_participants[pid].update(names)
        for person in parsed["staff"]:
            all_staff[str(person["מזהה"])] = person
    return {
        "participants": dict(all_participants),
        "staff": list(all_staff.values()),
        "sources": sources,
    }


def export_end_year_lists(
    *,
    nemala_paths: list[Path],
    ids_path: Path,
    output_dir: Path,
) -> dict[str, Any]:
    """Write participant list, staff list, validation report, copy raw Nemala files."""
    output_dir.mkdir(parents=True, exist_ok=True)
    merged = merge_nemala_files(nemala_paths)
    issues = validate_participant_names(merged["participants"], ids_path)
    orphan_issues = detect_orphan_name_typos(nemala_paths)
    issues = issues + orphan_issues

    participants_path = write_participants_xlsx(
        merged["participants"], ids_path, output_dir / "רשימת משתתפים.xlsx"
    )
    staff_path = write_staff_xlsx(merged["staff"], output_dir / "רשימת אנשי צוות.xlsx")
    validation_path = write_validation_xlsx(issues, output_dir / "בדיקת_שמות_נמלה.xlsx")

    raw_dir = output_dir / "יצוא_נתונים_מקורי"
    raw_dir.mkdir(parents=True, exist_ok=True)
    copied_raw = []
    for src in merged["sources"]:
        dest = raw_dir / src.name
        shutil.copy2(src, dest)
        copied_raw.append(dest)

    errors = [i for i in issues if i.get("חומרה") == "שגיאה"]
    warnings = [i for i in issues if i.get("חומרה") != "שגיאה"]
    return {
        "participants_path": participants_path,
        "staff_path": staff_path,
        "validation_path": validation_path,
        "raw_copies": copied_raw,
        "issues": issues,
        "orphan_issues": orphan_issues,
        "error_count": len(errors),
        "warning_count": len(warnings),
        "errors": errors,
        "participant_count": len(load_ids_table(ids_path)[1]),
        "staff_count": len(merged["staff"]),
    }
