# -*- coding: utf-8 -*-
"""Match people in the evaluation files to the IDS list by ID *and* name.

Survey exports sometimes carry a wrong ID or a misspelled name. Anything that
looks like such a mistake becomes a question for the user; the answers are then
applied to copies of the evaluation files, so every later step sees one
consistent ID per student. The uploaded files themselves are never changed.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path
from typing import Optional

import pandas as pd

IGNORE = "ignore"
DECISIONS_FILE = "identity_decisions.json"
KIND_LABELS = {
    "atzmit.xlsx": "הערכה עצמית",
    "segel.xlsx": "הערכת סגל",
    "amitim.xlsx": "הערכת עמיתים",
}

_ID_RE = re.compile(r"(?<!\d)\d{5,10}(?!\d)")
_HEADER_NAME_RE = re.compile(r"[א-ת][א-ת\s()'\"׳״\-]*")

EXACT_NAME = 0.95  # the same name, give or take a letter
SAME_NAME = 0.80  # at or above: spelling variants of one name
CLOSE_NAME = 0.60  # below this, a matching ID with this name is suspicious


@dataclass
class Person:
    """Someone as written in the evaluation files."""

    pid: str
    name: str
    sources: list[str] = field(default_factory=list)  # e.g. "הערכת סגל · קבוצה 2"
    members: list[tuple[str, str]] = field(default_factory=list)  # (id, name) spellings


@dataclass
class Question:
    key: str
    person: Person
    reason: str  # "id" = ID not in IDS, "name" = ID belongs to someone with another name
    candidates: list[int]
    already: dict[int, list[str]] = field(default_factory=dict)  # candidate → files with own scores


# ── Names and IDs ────────────────────────────────────────────────────────────
def norm_name(name: str) -> str:
    s = re.sub(r"[׳״'\"`’]", "", str(name or ""))
    s = re.sub(r"[()\-–_.,]", " ", s)
    return " ".join(s.split())


def _readable(name: str) -> bool:
    """Hebrew, and not text whose encoding was broken on the way here."""
    return bool(re.search(r"[א-ת]", name)) and not re.search(r"[\x80-\x9f]", name)


def _comparable(a: str, b: str) -> bool:
    return _readable(a) and _readable(b)


def name_similarity(a: str, b: str) -> float:
    """0..1, ignoring word order, spacing and punctuation."""
    ta, tb = norm_name(a).split(), norm_name(b).split()
    if not ta or not tb:
        return 0.0
    direct = SequenceMatcher(None, "".join(ta), "".join(tb)).ratio()
    ordered = SequenceMatcher(None, "".join(sorted(ta)), "".join(sorted(tb))).ratio()
    # one spelling leaves out a middle or family name
    short, long_ = sorted((set(ta), set(tb)), key=len)
    if len(short - {"אבו", "אבן", "אל"}) >= 2 and short <= long_:
        return max(direct, ordered, 0.9)
    return max(direct, ordered)


def id_distance(a, b) -> int:
    """Edits between two IDs; swapping two neighbouring digits counts as one."""
    a, b = str(a).lstrip("0"), str(b).lstrip("0")
    prev2: list[int] = []
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            best = min(prev[j] + 1, cur[-1] + 1, prev[j - 1] + (ca != cb))
            if i > 1 and j > 1 and ca == b[j - 2] and a[i - 2] == cb:
                best = min(best, prev2[j - 2] + 1)
            cur.append(best)
        prev2, prev = prev, cur
    return prev[-1]


# ── Reading people out of the files ──────────────────────────────────────────
def _header_row(raw: pd.DataFrame) -> Optional[int]:
    for i in range(min(12, len(raw))):
        if any("מזהה משיב" in str(v) for v in raw.iloc[i] if pd.notna(v)):
            return i
    return None


def _split_header(text) -> tuple[str, str]:
    """(id, name) from «name 123456789 - question»; ("", "") when it is no person column."""
    first = str(text).split(" - ", 1)[0]
    m = _ID_RE.search(first)
    if not m:
        return "", ""
    n = _HEADER_NAME_RE.search(first)
    return m.group(0), (n.group(0).strip() if n else "")


def _cell_id(value) -> str:
    if value is None or pd.isna(value):
        return ""
    m = _ID_RE.search(str(value))
    return m.group(0) if m else ""


def _self_columns(headers: list[str]) -> tuple[Optional[int], Optional[int], Optional[int]]:
    def find(text):
        return next((i for i, h in enumerate(headers) if text in h), None)

    return find("מזהה משיב"), find("שם פרטי"), find("שם משפחה")


def _self_name(row, first: Optional[int], last: Optional[int]) -> str:
    from app.tabular_io import full_name

    parts = ["" if i is None or pd.isna(row.iloc[i]) else str(row.iloc[i]).strip() for i in (first, last)]
    return full_name(*parts)


def read_people(path: Path) -> list[tuple[str, str]]:
    """Distinct (id, name) pairs evaluated in one file."""
    raw = pd.read_excel(path, header=None)
    hr = _header_row(raw)
    if hr is None:
        return []
    out: dict[tuple[str, str], None] = {}
    if path.name == "atzmit.xlsx":
        headers = ["" if pd.isna(v) else str(v) for v in raw.iloc[hr]]
        id_col, first, last = _self_columns(headers)
        for _, row in raw.iloc[hr + 1 :].iterrows():
            pid = _cell_id(row.iloc[id_col])
            if pid:
                out[(pid, _self_name(row, first, last))] = None
    else:
        for v in raw.iloc[hr]:
            if pd.notna(v):
                pid, name = _split_header(v)
                if pid:
                    out[(pid, name)] = None
    return list(out)


# ── Finding suspected mistakes ───────────────────────────────────────────────
def _exact_owners(name: str, roster: dict[int, str]) -> set[int]:
    """Students in IDS whose name is this one (brothers and sisters have similar names)."""
    return {
        sid for sid, rname in roster.items()
        if _comparable(rname, name) and name_similarity(rname, name) >= EXACT_NAME
    }


def _collect(
    sets: list[tuple[str, Path]], roster: dict[int, str], include_peers: bool
) -> list[Person]:
    people: list[Person] = []

    def same_person(a: str, b: str) -> bool:
        if not a or not b:
            return True
        if name_similarity(a, b) < SAME_NAME:
            return False
        oa, ob = _exact_owners(a, roster), _exact_owners(b, roster)
        return not (oa and ob) or bool(oa & ob)

    for group, folder in sets:
        for fname, label in KIND_LABELS.items():
            path = folder / fname
            if not path.exists() or (fname == "amitim.xlsx" and not include_peers):
                continue
            source = f"{label} · {group}" if len(sets) > 1 else label
            for pid, name in read_people(path):
                match = next(
                    (
                        p
                        for p in people
                        if int(p.pid) == int(pid) and same_person(p.name, name)
                    ),
                    None,
                )
                if match is None:
                    match = Person(pid, name)
                    people.append(match)
                match.name = match.name or name
                if source not in match.sources:
                    match.sources.append(source)
                if (pid, name) not in match.members:
                    match.members.append((pid, name))
    return people


def find_questions(
    sets: list[tuple[str, Path]], roster: dict[int, str], include_peers: bool = True
) -> tuple[list[Question], list[Person]]:
    """(questions for the user, people who are simply not in the IDS list)."""
    people = _collect(sets, roster, include_peers)

    def verified(p: Person) -> bool:
        owner = roster.get(int(p.pid))
        if owner is None:
            return False
        if not _comparable(owner, p.name):
            return True  # nothing to compare the ID against
        # the name is exactly another student's → the ID may be theirs
        exact = _exact_owners(p.name, roster)
        if exact:
            return int(p.pid) in exact
        return name_similarity(owner, p.name) >= CLOSE_NAME

    own_files: dict[int, list[str]] = {}
    for p in people:
        if verified(p):
            own_files.setdefault(int(p.pid), []).extend(p.sources)

    questions: list[Question] = []
    strangers: list[Person] = []
    for p in people:
        if verified(p):
            continue
        owner_id = int(p.pid) if int(p.pid) in roster else None
        ranked = []
        for sid, rname in roster.items():
            sim = name_similarity(p.name, rname) if _comparable(p.name, rname) else 0.0
            dist = id_distance(p.pid, sid)
            if sid == owner_id or sim >= SAME_NAME or dist <= 1 or (dist <= 2 and sim >= 0.5):
                ranked.append((-(sim + max(0, 3 - dist) * 0.2), sid))
        candidates = [sid for _score, sid in sorted(ranked)][:4]
        if owner_id is not None and owner_id not in candidates:
            candidates = candidates[:3] + [owner_id]
        if not candidates:
            strangers.append(p)
            continue
        questions.append(
            Question(
                key=f"{int(p.pid)}|{norm_name(p.name)}",
                person=p,
                reason="name" if owner_id is not None else "id",
                candidates=candidates,
                already={
                    sid: [f for f in own_files.get(sid, []) if f in p.sources] for sid in candidates
                },
            )
        )
    return questions, strangers


# ── Decisions ────────────────────────────────────────────────────────────────
def load_decisions(folder: Path) -> dict[str, str]:
    path = folder / DECISIONS_FILE
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return {str(k): str(v) for k, v in data.items()}
    except (OSError, ValueError, AttributeError):
        return {}


def save_decisions(folder: Path, decisions: dict[str, str]) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    (folder / DECISIONS_FILE).write_text(
        json.dumps(decisions, ensure_ascii=False, indent=2), encoding="utf-8"
    )


def valid_answer(q: Question, decisions: dict[str, str]) -> Optional[str]:
    """The saved answer, unless it no longer fits this question."""
    ans = decisions.get(q.key)
    return ans if ans == IGNORE or ans in {str(c) for c in q.candidates} else None


def apply_decisions(
    sets: list[tuple[str, Path]], questions: list[Question], decisions: dict[str, str], dest: Path
) -> list[Path]:
    """Write copies of the evaluation files with the answers applied; returns the new folders."""
    actions: dict[tuple[int, str], str] = {}
    for q in questions:
        ans = valid_answer(q, decisions)
        if ans is None:
            raise ValueError(f"לא נענתה השאלה על {q.person.name or q.person.pid}")
        for pid, name in q.person.members:
            actions[(int(pid), name)] = ans

    # a rater whose own ID was corrected must still be recognised as self-rating
    rater_ids: dict[int, str] = {}
    for q in questions:
        if q.reason == "id" and valid_answer(q, decisions) != IGNORE:
            rater_ids[int(q.person.pid)] = str(valid_answer(q, decisions))

    folders = []
    for n, (_group, folder) in enumerate(sets):
        out = dest / str(n)
        out.mkdir(parents=True, exist_ok=True)
        for fname in KIND_LABELS:
            src = folder / fname
            if src.exists():
                _rewrite(src, out / fname, actions, rater_ids)
        folders.append(out)
    return folders


def _rewrite(src: Path, dest: Path, actions: dict, rater_ids: dict[int, str]) -> None:
    raw = pd.read_excel(src, header=None)
    hr = _header_row(raw)
    if hr is None or not actions:
        dest.write_bytes(src.read_bytes())
        return
    raw = raw.astype(object)
    headers = ["" if pd.isna(v) else str(v) for v in raw.iloc[hr]]
    id_col, first, last = _self_columns(headers)
    if src.name == "atzmit.xlsx":
        drop = []
        for i in range(hr + 1, len(raw)):
            pid = _cell_id(raw.iat[i, id_col])
            if not pid:
                continue
            ans = actions.get((int(pid), _self_name(raw.iloc[i], first, last)))
            if ans == IGNORE:
                drop.append(raw.index[i])
            elif ans:
                raw.iat[i, id_col] = ans
        raw = raw.drop(index=drop)
    else:
        drop = []
        for c, text in enumerate(headers):
            pid, name = _split_header(text)
            ans = actions.get((int(pid), name)) if pid else None
            if ans == IGNORE:
                drop.append(raw.columns[c])
            elif ans:
                raw.iat[hr, c] = text.replace(pid, ans, 1)
        for i in range(hr + 1, len(raw)):
            rater = _cell_id(raw.iat[i, id_col])
            if rater and int(rater) in rater_ids:
                raw.iat[i, id_col] = rater_ids[int(rater)]
        raw = raw.drop(columns=drop)
    raw.to_excel(dest, index=False, header=False)
