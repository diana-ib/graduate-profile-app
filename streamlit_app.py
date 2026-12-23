# -*- coding: utf-8 -*-
"""
Graduate Profile Report Generator — Streamlit UI.

Two workflows:
  * Cards (full pipeline): choose program + year + period, upload the survey
    files, generate all report cards + data files as one ZIP.
  * Rikuz only: upload Nemala staff exports, get one score-summary Excel.

Run: streamlit run streamlit_app.py
"""

from __future__ import annotations

import base64
import html
import io
import json
import re
import shutil
import time
import zipfile
from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components


def _reload_stale_app_modules() -> None:
    """Reload app/*.py when their files are newer than the copies in memory.

    Streamlit Cloud pulls a new commit and reruns this script, but keeps the
    previously imported app modules — new code would then run against old helpers.
    """
    import importlib
    import sys

    import app as app_pkg

    root = Path(app_pkg.__file__).parent
    loaded_at = getattr(app_pkg, "LOADED_AT", 0.0)
    if all(f.stat().st_mtime <= loaded_at for f in root.glob("*.py")):
        return
    # dependencies first; a second pass settles any remaining order issues
    order = [
        "app.config", "app.file_map", "app.tabular_io", "app.identity", "app.scoring_rules", "app.pdf_render",
        "app.segel_merge", "app.validator", "app.input_loader", "app.database_builder",
        "app.nemala_exports", "app.extra_questions", "app.rikuz_builder", "app.report_generator",
    ]
    for _ in range(2):
        for name in order:
            if name in sys.modules:
                importlib.reload(sys.modules[name])
    importlib.reload(app_pkg)


_reload_stale_app_modules()

from app.config import (
    ASSETS_DIR,
    DEFAULT_PERIOD,
    INPUT_DIR,
    PERIOD_OPTIONS,
    ensure_run_dirs,
    new_run_id,
)
from app.database_builder import GROUPS_DIR, build_database, list_group_dirs
from app.file_map import (
    INPUT_DISPLAY_ORDER,
    INPUT_FILE_HELP,
    OUTPUT_DISPLAY_ORDER,
    resolve_upload_name,
)
from app.identity import (
    DECISIONS_FILE,
    IGNORE,
    apply_decisions,
    find_questions,
    load_decisions,
    save_decisions,
    valid_answer,
)
from app.pdf_render import pdf_engine
from app.input_loader import PROGRAMS_DIR, list_programs, program_dir
from app.nemala_exports import (
    apply_orphan_name_fixes,
    detect_orphan_name_typos,
    export_end_year_lists,
)
from app.report_generator import generate_all_reports
from app.rikuz_builder import (
    generate_grouped_rikuz_from_nemala,
    by_order_note,
    generate_rikuz,
    rikuz_layout,
    staff_extras,
    unweighted_note,
    person_order_from_nemala,
)
from app.segel_merge import merge_segel_exports
from app.tabular_io import convert_csv_to_xlsx, ensure_xlsx_copy, load_ids_table, load_var_names, resolve_input_file
from app.validator import validate_database

st.set_page_config(
    page_title="פרופיל הבוגר — מחולל כרטיסים",
    page_icon=":material/badge:",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Constants ────────────────────────────────────────────────────────────────
PROGRAM_LABELS = {
    "hamama": "חממה",
    "meitz": "מאיץ",
    "raidat": "ראידאת",
    "school_t1": "בית ספר ט",
    "school_y": "בית ספר י",
    "school_yayb": "בית ספר יא",  # folder name from when יא-יב was one program
    "school_yb": "בית ספר יב",
}
# Grades with 10 profile questions; every other program has 14
SCHOOL_9_10 = {"בית ספר ט", "בית ספר י"}
PERIOD_HE = {
    "START_OF_YEAR": "תחילת שנה",
    "MID_YEAR": "אמצע שנה",
    "END_OF_YEAR": "סוף שנה",
}
NEW_PROGRAM = "＋ תוכנית חדשה…"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
SEGEL_DIR = "nemala_segel"  # original staff (Nemala) exports, one or more

DEFAULTS = {
    "run_id": None,
    "period": DEFAULT_PERIOD,
    "include_peers": True,
    "workflow_mode": "full",
    "selected_program_label": "חממה",
    "selected_year": "2025",
    "last_result": None,
    "last_package_bytes": None,
    "last_package_name": None,
    "last_rikuz_bytes": None,
    "rikuz_only_bytes": None,
    "rikuz_only_name": None,
    "rikuz_only_result": None,
    "nemala_fix_log": None,
    "nemala_upload_epoch": 0,
    "processed_uploads": [],
    "rikuz_upload_sig": None,
    "flash": [],
}
for key, val in DEFAULTS.items():
    if key not in st.session_state:
        st.session_state[key] = val


# ── Styling ──────────────────────────────────────────────────────────────────
st.markdown(
    """
<style>
@import url('https://fonts.googleapis.com/css2?family=Heebo:wght@400;500;600;700;800&display=swap');

.stApp, .stApp p, .stApp label, .stApp input, .stApp textarea, .stApp button,
.stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp li, .stApp td, .stApp th {
  font-family: 'Heebo', 'Segoe UI', sans-serif;
}
[data-testid="stSidebar"], [data-testid="stMain"] { direction: rtl; text-align: right; }
[data-testid="stMainBlockContainer"] { max-width: 1120px; padding-top: 2.2rem; }
[data-testid="stSidebarHeader"] { direction: ltr; }
[data-testid="stHeader"] { background: transparent; }

/* hero */
.gp-hero { display:flex; justify-content:space-between; align-items:flex-end; gap:1rem;
  flex-wrap:wrap; margin-bottom:1.3rem; }
.gp-eyebrow { color:#0F766E; font-weight:700; font-size:.82rem; letter-spacing:.04em; }
.gp-title { font-size:2.05rem; font-weight:800; line-height:1.15; margin:.15rem 0 0; color:#14201E; }
.gp-chips { display:flex; gap:.4rem; flex-wrap:wrap; }
.gp-chip { background:#fff; border:1px solid #DCE3E0; border-radius:999px; padding:.28rem .8rem;
  font-size:.85rem; color:#33413E; }
.gp-chip b { color:#0F766E; font-weight:700; }

/* stepper */
.gp-steps { display:flex; gap:.5rem; margin:0 0 1.2rem; flex-wrap:wrap; }
.gp-step { flex:1 1 180px; display:flex; align-items:center; gap:.6rem; padding:.65rem .85rem;
  border-radius:.7rem; background:#fff; border:1px solid #E1E7E4; color:#6B7774; font-size:.92rem; }
.gp-step .n { width:1.75rem; height:1.75rem; border-radius:50%; display:grid; place-items:center;
  font-weight:700; background:#EDF1EF; color:#6B7774; flex:none; }
.gp-step.done { color:#0F5F58; }
.gp-step.done .n { background:#0F766E; color:#fff; }
.gp-step.current { border-color:#0F766E; color:#14201E; box-shadow:0 0 0 3px rgba(15,118,110,.10); }
.gp-step.current .n { background:#CCE7E3; color:#0F5F58; }
.gp-step b { display:block; font-weight:700; }
.gp-step small { color:#7A8683; }

/* section cards */
[class*="st-key-card_"] { background:#fff; border:1px solid #E1E7E4; border-radius:.9rem;
  padding:1.3rem 1.4rem 1.2rem; box-shadow:0 1px 2px rgba(20,32,30,.04); }
.gp-sec { display:flex; align-items:center; gap:.65rem; margin-bottom:.15rem; }
.gp-sec .n { width:1.9rem; height:1.9rem; border-radius:.55rem; background:#0F766E; color:#fff;
  display:grid; place-items:center; font-weight:800; flex:none; }
.gp-sec h3 { margin:0 !important; padding:0 !important; font-size:1.22rem !important; font-weight:700; }
.gp-sub { color:#66726F; font-size:.92rem; margin:0 0 .4rem; }

/* file tiles */
.gp-files { display:grid; grid-template-columns:repeat(auto-fill,minmax(190px,1fr)); gap:.6rem; margin:.3rem 0 .2rem; }
.gp-file { border:1px solid #E1E7E4; border-radius:.7rem; padding:.7rem .8rem; background:#FAFBFA; }
.gp-file .t { display:flex; justify-content:space-between; align-items:center; gap:.4rem; }
.gp-file .name { font-weight:700; font-size:.95rem; color:#14201E; }
.gp-file .fn { font-size:.78rem; color:#7A8683; unicode-bidi:plaintext; text-align:right; margin-top:.15rem;
  overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
.gp-badge { font-size:.72rem; font-weight:700; padding:.12rem .5rem; border-radius:999px; white-space:nowrap; }
.gp-file.ok { border-color:#A7D7D0; background:#F1FAF8; }
.gp-file.ok .gp-badge { background:#0F766E; color:#fff; }
.gp-file.miss .gp-badge { background:#FDECEC; color:#B42318; }
.gp-file.opt .gp-badge { background:#EEF1F0; color:#66726F; }

/* metrics */
[data-testid="stMetric"] { background:#F6F9F8; border:1px solid #E1E7E4; border-radius:.7rem; padding:.7rem .9rem; }
[data-testid="stMetricLabel"] p { color:#5E6B68; }

/* sidebar */
.gp-brand { display:flex; align-items:center; gap:.6rem; margin:-.6rem 0 .3rem; }
.gp-brand .logo { width:2.3rem; height:2.3rem; border-radius:.65rem; background:#0F766E; color:#fff;
  display:grid; place-items:center; font-weight:800; font-size:1.05rem; }
.gp-brand b { font-size:1.15rem; display:block; line-height:1.1; }
.gp-brand small { color:#7A8683; }
.gp-side-h { font-size:.76rem; font-weight:700; color:#7A8683; letter-spacing:.05em; margin:.9rem 0 .2rem; }
.gp-sys { font-size:.85rem; padding:.5rem .7rem; border-radius:.55rem; }
.gp-sys.ok { background:#F1FAF8; color:#0F5F58; border:1px solid #CCE7E3; }
.gp-sys.warn { background:#FFF7E6; color:#8A5A00; border:1px solid #F4DDA8; }

[data-testid="stFileUploaderDropzone"] { background:#F6F9F8; border:1.5px dashed #B9C9C5; }
.stDownloadButton button[kind="primary"], .stButton button[kind="primary"] { font-weight:700; }
</style>
""",
    unsafe_allow_html=True,
)


# ── Small helpers ────────────────────────────────────────────────────────────
def esc(text) -> str:
    return html.escape(str(text if text is not None else ""))


def display_program_label(label: str) -> str:
    text = re.sub(r"\s+קוד\s*$", "", (label or "").strip())
    if text.startswith("בית ספר"):
        # the first grade named («בית ספר יא-יב» → יא); older runs without one are grade 9
        rest = re.sub(r"[\"'׳״]", "", text.removeprefix("בית ספר"))
        grade = re.search(r"(?<![א-ת])(יא|יב|י|ט)(?![א-ת])", rest)
        return f"בית ספר {grade.group(1) if grade else 'ט'}"
    return text


def slugify(text: str) -> str:
    text = display_program_label(text)
    known = {v: k for k, v in PROGRAM_LABELS.items()}
    if text in known:
        return known[text]
    slug = re.sub(r"\s+", "_", text)
    slug = re.sub(r"[^\w֐-׿\-]", "", slug, flags=re.UNICODE)
    return slug or "program"


def get_paths() -> dict[str, Path]:
    if not st.session_state.run_id:
        st.session_state.run_id = new_run_id()
    return ensure_run_dirs(st.session_state.run_id)


def flash(kind: str, msg: str) -> None:
    """Queue a message that survives the next st.rerun()."""
    st.session_state.flash = list(st.session_state.flash) + [(kind, msg)]


def show_flash() -> None:
    for kind, msg in st.session_state.flash:
        getattr(st, kind, st.info)(msg)
    st.session_state.flash = []


def section_header(num: str, title: str, sub: str | None = None) -> None:
    st.markdown(
        f'<div class="gp-sec"><div class="n">{esc(num)}</div><h3>{esc(title)}</h3></div>'
        + (f'<p class="gp-sub">{esc(sub)}</p>' if sub else ""),
        unsafe_allow_html=True,
    )


def file_tiles(rows: list[dict]) -> None:
    """rows: {name, fn, state: ok|miss|opt, badge}"""
    tiles = "".join(
        f'<div class="gp-file {r["state"]}"><div class="t"><span class="name">{esc(r["name"])}</span>'
        f'<span class="gp-badge">{esc(r["badge"])}</span></div>'
        f'<div class="fn" title="{esc(r["fn"])}">{esc(r["fn"])}</div></div>'
        for r in rows
    )
    st.markdown(f'<div class="gp-files">{tiles}</div>', unsafe_allow_html=True)


def stepper(steps: list[tuple[str, str, str]]) -> None:
    """steps: (title, subtitle, state: done|current|todo)"""
    items = "".join(
        f'<div class="gp-step {state}"><div class="n">{"✓" if state == "done" else i}</div>'
        f"<div><b>{esc(title)}</b><small>{esc(sub)}</small></div></div>"
        for i, (title, sub, state) in enumerate(steps, start=1)
    )
    st.markdown(f'<div class="gp-steps">{items}</div>', unsafe_allow_html=True)


def save_upload(uploaded, dest: Path) -> None:
    dest.parent.mkdir(parents=True, exist_ok=True)
    with open(dest, "wb") as f:
        f.write(uploaded.getbuffer())


def safe_stem(name: str) -> str:
    return re.sub(r'[\/\\:*?"<>|]', "_", Path(name).stem) or "file"


# ── Staff (Nemala) file handling ─────────────────────────────────────────────
# All original staff exports live in uploads/nemala_segel/. uploads/segel.xlsx is
# always derived from them (a merge when there are several), so re-running never
# merges an already-merged file twice.
def segel_dir(uploads: Path) -> Path:
    return uploads / SEGEL_DIR


def segel_sources(uploads: Path) -> list[Path]:
    d = segel_dir(uploads)
    parts = sorted(d.glob("*.xlsx")) if d.exists() else []
    if parts:
        return parts
    main = uploads / "segel.xlsx"
    return [main] if main.exists() else []


def rebuild_segel(uploads: Path) -> None:
    d = segel_dir(uploads)
    parts = sorted(d.glob("*.xlsx")) if d.exists() else []
    if parts:
        merge_segel_exports(parts, uploads / "segel.xlsx")


def clear_segel(uploads: Path) -> None:
    d = segel_dir(uploads)
    if d.exists():
        shutil.rmtree(d)
    (uploads / "segel.xlsx").unlink(missing_ok=True)


# ── Additional groups ────────────────────────────────────────────────────────
# Group 1 is the normal upload (ids + var_names + its 3 evaluation files in
# uploads/). Each added group has only its own self / staff / peer files in
# uploads/groups/<group>/; ids and var_names are shared. Outputs are program-wide.
FIRST_GROUP = "קבוצה 1"
GROUP_FILES = [
    ("atzmit.xlsx", "הערכה עצמית"),
    ("segel.xlsx", "הערכת סגל"),
    ("amitim.xlsx", "הערכת עמיתים"),
]


def groups_root(uploads: Path) -> Path:
    return uploads / GROUPS_DIR


def group_missing(gdir: Path) -> list[str]:
    need = ["atzmit.xlsx", "segel.xlsx"]  # the peer file is always optional
    return [lbl for f, lbl in GROUP_FILES if f in need and not (gdir / f).exists()]


def hebrew_group_files() -> set[str]:
    return {f for f, _ in GROUP_FILES}


def all_segel_sources(uploads: Path) -> list[Path]:
    """Staff files of group 1 (one or more Nemala exports) followed by each added group's."""
    return segel_sources(uploads) + [
        g / "segel.xlsx" for g in list_group_dirs(uploads) if (g / "segel.xlsx").exists()
    ]


def next_group_name(uploads: Path) -> str:
    taken = {g.name for g in list_group_dirs(uploads)} | {FIRST_GROUP}
    n = 2
    while f"קבוצה {n}" in taken:
        n += 1
    return f"קבוצה {n}"


def render_groups_panel(uploads: Path) -> None:
    """One box per group with its own self / staff / peer uploads."""
    root = groups_root(uploads)
    epoch = st.session_state.nemala_upload_epoch
    done = set(st.session_state.processed_uploads)
    groups = list_group_dirs(uploads)
    if groups:
        st.markdown(f"##### קבוצות נוספות ({len(groups)})")
        st.caption(
            f"הקבצים שלמעלה הם של {FIRST_GROUP}. לכל קבוצה נוספת מעלים הערכה עצמית והערכת סגל, ואפשר גם הערכת עמיתים (רשות) — "
            "רשימת החניכים ושמות השאלות משותפים לכל הקבוצות."
        )
    for g in groups:
        with st.container(border=True):
            h1, h2 = st.columns([5, 1])
            title_slot = h1.empty()  # filled after the uploads below are saved
            if h2.button("מחק", key=f"del_group_{g.name}", icon=":material/delete:", width="stretch"):
                shutil.rmtree(g, ignore_errors=True)
                st.rerun()
            cols = st.columns(3)
            for col, (fname, label) in zip(cols, GROUP_FILES):
                with col:
                    optional = fname == "amitim.xlsx"
                    have = (g / fname).exists()
                    up = st.file_uploader(
                        label + (" (רשות)" if optional else ""),
                        type=["xlsx", "xls", "csv"],
                        key=f"g_{g.name}_{fname}_{epoch}",
                    )
                    if up is not None and up.file_id not in done:
                        try:
                            save_uploaded_input(up, g / fname)
                            done.add(up.file_id)
                            st.session_state.processed_uploads = list(done)
                            have = True
                            st.toast(f"{g.name}: נשמר {label}", icon=":material/check_circle:")
                        except Exception as e:
                            st.error(f"לא הצלחתי לשמור את {up.name}: {e}")
                    st.caption("✓ נשמר" if have else ("לא הועלה — לא חובה" if optional else "חסר"))
            miss = group_missing(g)
            title_slot.markdown(
                f"**{esc(g.name)}** · "
                + (":green[:material/check_circle: מוכנה]" if not miss else ":orange[חסר: " + ", ".join(miss) + "]")
            )
    a1, a2 = st.columns([3, 1], vertical_alignment="bottom")
    new_name = a1.text_input(
        "שם לקבוצה הבאה (רשות)", placeholder=next_group_name(uploads), key=f"new_group_{epoch}",
        help="לתוכנית עם כמה קבוצות. בלי שם — הקבוצה תיקרא לפי המספר שלה.",
    )
    if a2.button("הוסף קבוצה", icon=":material/add:", width="stretch"):
        typed = (new_name or "").strip()
        name = safe_stem(typed + ".x").strip() if typed else next_group_name(uploads)
        if name == FIRST_GROUP or (root / name).exists():
            st.toast(f"כבר יש קבוצה בשם {name}", icon=":material/info:")
        else:
            (root / name).mkdir(parents=True, exist_ok=True)
            st.session_state.nemala_upload_epoch += 1
            st.rerun()


# ── Same student? (names and IDs that don't match the IDS list) ──────────────
def evaluation_sets(uploads: Path) -> list[tuple[str, Path]]:
    return [(FIRST_GROUP, uploads)] + [(g.name, g) for g in list_group_dirs(uploads)]


@st.cache_data(show_spinner="בודק התאמת שמות ותעודות זהות...", max_entries=20)
def _scan_identities(signature: tuple, sets: list[tuple[str, str]], ids_path: str, include_peers: bool):
    roster, _ids = load_ids_table(Path(ids_path))
    questions, strangers = find_questions([(g, Path(d)) for g, d in sets], roster, include_peers)
    return roster, questions, strangers


def scan_identities(uploads: Path, include_peers: bool):
    """(roster, questions, people not in IDS); rescanned only when an input file changes."""
    ids_path = resolve_input_file(uploads, "ids")
    if ids_path is None:
        return {}, [], []
    sets = evaluation_sets(uploads)
    files = [ids_path] + [d / f for _g, d in sets for f, _l in GROUP_FILES if (d / f).exists()]
    signature = tuple((str(f), f.stat().st_mtime_ns, f.stat().st_size) for f in files)
    return _scan_identities(signature, [(g, str(d)) for g, d in sets], str(ids_path), include_peers)


def render_identity_questions(uploads: Path, include_peers: bool) -> int:
    """Ask about every suspected name / ID mistake. Returns how many are unanswered."""
    try:
        roster, questions, _strangers = scan_identities(uploads, include_peers)
    except Exception as e:
        st.error(f"בדיקת השמות ותעודות הזהות נכשלה: {e}")
        return 0
    if not questions:
        return 0
    decisions = load_decisions(uploads)
    with st.container(border=True, key="identity_questions"):
        title_slot = st.empty()
        st.caption(
            "השם או תעודת הזהות בקובצי ההערכה לא תואמים לרשימת החניכים (IDS). "
            "«אותו תלמיד» — הציונים ייכנסו לחישובים לפי ת.ז. שב-IDS. "
            "«לא אותו תלמיד» — הציונים האלה לא ייכנסו לחישובים. הקבצים שהעלית לא משתנים."
        )
        open_count = 0
        for q in questions:
            p = q.person
            options = [str(c) for c in q.candidates] + [IGNORE]
            single = len(q.candidates) == 1

            def label(o, single=single):
                if o == IGNORE:
                    return "לא אותו תלמיד — לא להכניס לחישובים"
                who = f"{roster.get(int(o)) or 'ללא שם'} – {o}"
                return ("כן, אותו תלמיד: " if single else "זה התלמיד: ") + who + " — להכניס לחישובים"

            with st.container(border=True):
                st.markdown(f"**{esc(p.name or 'ללא שם')} – {p.pid}** · {esc(' , '.join(p.sources))}")
                if q.reason == "id":
                    st.caption("תעודת הזהות הזו לא נמצאת ב-IDS. האם זה אחד מהתלמידים ברשימה?")
                else:
                    st.caption(
                        f"ב-IDS תעודת הזהות הזו שייכת ל«{roster.get(int(p.pid))}», אבל השם בקובץ שונה. מי התלמיד?"
                    )
                for c in q.candidates:
                    if q.already.get(c):
                        st.caption(
                            f":orange[שימו לב: ל{roster.get(c)} כבר יש ציונים משלו ב{', '.join(q.already[c])} — "
                            "ייתכן שאלה שני תלמידים שונים.]"
                        )
                saved = valid_answer(q, decisions)
                answer = st.radio(
                    "אותו תלמיד?", options, format_func=label,
                    index=options.index(saved) if saved else None,
                    key=f"identity_{st.session_state.run_id}_{st.session_state.nemala_upload_epoch}_{q.key}",
                    label_visibility="collapsed",
                )
            if answer is None:
                open_count += 1
            elif answer != saved:
                decisions[q.key] = answer
                save_decisions(uploads, decisions)
        title_slot.markdown(
            f"**:orange[:material/help: אותו תלמיד? שאלות שמחכות לתשובה: {open_count}]**" if open_count
            else f"**:green[:material/check_circle: כל השאלות על שמות ות.ז. נענו ({len(questions)})]**"
        )
    return open_count


def install_fixed_group_files(sources: list[Path], fixed_paths: list[Path], dest_dir: Path) -> None:
    """Replace Nemala files with the auto-fixed copies, keeping original names."""
    dest_dir.mkdir(parents=True, exist_ok=True)
    for old in dest_dir.glob("*.xlsx"):
        old.unlink()
    for src, fixed in zip(sources, fixed_paths):
        if fixed.exists():
            shutil.copy2(fixed, dest_dir / src.name)


def render_orphan_fix_panel(nemala_paths: list[Path], fix_dir: Path, on_fixed) -> list[dict]:
    """Show name-typo warnings in Nemala headers with an optional auto-fix button."""
    if not nemala_paths:
        return []
    try:
        issues = detect_orphan_name_typos(nemala_paths)
    except Exception as e:  # never block the page on a detector failure
        st.warning(f"בדיקת שמות בנמלה נכשלה: {e}")
        return []
    fixable = [i for i in issues if i.get("ת.ז. מוצעת") and i.get("שם מוצע")]
    if issues:
        with st.container(border=True):
            st.markdown(f"**:red[:material/error:] זוהו {len(issues)} חשדות לטעות בשם בכותרות נמלה**")
            for iss in issues:
                st.markdown(f"- {iss.get('הודעה') or iss.get('סוג')}")
            if fixable:
                st.caption(
                    "תיקון אוטומטי: השם שמופיע ברוב השאלות ייחשב לנכון, "
                    "והעמודה החשודה תאוחד תחתיו (או שכותרתה תוחלף)."
                )
                if st.button("תקן אוטומטית לפי ההצעה", icon=":material/build:", key="btn_fix_orphan_names"):
                    try:
                        with st.spinner("מתקן כותרות בנמלה..."):
                            res = apply_orphan_name_fixes(nemala_paths, issues, fix_dir)
                        on_fixed(nemala_paths, res.get("fixed_paths") or [])
                        st.session_state.nemala_fix_log = res.get("applied", [])
                        st.session_state.nemala_upload_epoch += 1
                        st.session_state.processed_uploads = []
                        flash("success", res.get("message", "התיקון הוחל"))
                        st.rerun()
                    except Exception as e:
                        st.error(f"התיקון נכשל: {e}")
    if st.session_state.nemala_fix_log:
        with st.expander("תיקונים שהוחלו בנמלה"):
            for line in st.session_state.nemala_fix_log:
                st.write(f"• {line}")
    return issues


# ── Saving inputs ────────────────────────────────────────────────────────────
def save_uploaded_input(uploaded, dest_xlsx: Path) -> str:
    """Save Excel as-is, or convert CSV → Excel."""
    dest_xlsx.parent.mkdir(parents=True, exist_ok=True)
    if (uploaded.name or "").lower().endswith(".csv"):
        tmp = dest_xlsx.with_suffix(".csv")
        save_upload(uploaded, tmp)
        convert_csv_to_xlsx(tmp, dest_xlsx, dest_xlsx.name)
        tmp.unlink(missing_ok=True)
        return "CSV → Excel"
    save_upload(uploaded, dest_xlsx)
    return "Excel"


def process_card_uploads(uploaded_files, paths: dict) -> None:
    """Save each newly uploaded file once (tracked by file_id)."""
    done = set(st.session_state.processed_uploads)
    segel_changed = False
    for uf in uploaded_files or []:
        if uf.file_id in done:
            continue
        done.add(uf.file_id)
        internal = resolve_upload_name(uf.name)
        if not internal or internal == "logo.png":
            st.toast(f"לא זוהה קובץ: {uf.name} — דילגתי", icon=":material/help:")
            continue
        try:
            if internal == "segel.xlsx":
                if not segel_dir(paths["uploads"]).exists() and (paths["uploads"] / "segel.xlsx").exists():
                    # a previously loaded single file is replaced by fresh uploads
                    (paths["uploads"] / "segel.xlsx").unlink()
                dest = segel_dir(paths["uploads"]) / f"{safe_stem(uf.name)}.xlsx"
                save_uploaded_input(uf, dest)
                segel_changed = True
            elif internal == "database.xlsx":
                save_uploaded_input(uf, paths["data"] / "database.xlsx")
            else:
                save_uploaded_input(uf, paths["uploads"] / internal)
            st.toast(f"נשמר: {uf.name}", icon=":material/check_circle:")
        except Exception as e:
            st.error(f"לא הצלחתי לשמור את {uf.name}: {e}")
    if segel_changed:
        try:
            rebuild_segel(paths["uploads"])
        except Exception as e:
            st.error(f"מיזוג קבצי הסגל נכשל: {e}")
    st.session_state.processed_uploads = list(done)


def load_inputs_from(src: Path, paths: dict) -> list[str]:
    """Copy a saved set of input files (programs/<slug>/<year> or input/) into this run."""
    uploads, data = paths["uploads"], paths["data"]
    copied: list[str] = []
    for stem in ("ids", "var_names"):
        name = ensure_xlsx_copy(src, uploads, stem)
        if name:
            copied.append(name)
    for fname in ("atzmit.xlsx", "amitim.xlsx", "start_rikuz.xlsx"):
        if (src / fname).exists():
            shutil.copy2(src / fname, uploads / fname)
            copied.append(fname)
        elif fname == "amitim.xlsx":
            # optional: don't mix in a peer file left from other inputs
            (uploads / fname).unlink(missing_ok=True)
    if (src / "segel.xlsx").exists():
        clear_segel(uploads)
        shutil.copy2(src / "segel.xlsx", uploads / "segel.xlsx")
        copied.append("segel.xlsx")
    # answers about names / IDs belong to the files they were given for
    (uploads / DECISIONS_FILE).unlink(missing_ok=True)
    if (src / DECISIONS_FILE).exists():
        shutil.copy2(src / DECISIONS_FILE, uploads / DECISIONS_FILE)
    # the loaded program's added groups replace any groups of this run
    shutil.rmtree(groups_root(uploads), ignore_errors=True)
    src_groups = src / GROUPS_DIR
    if src_groups.exists() and any(src_groups.iterdir()):
        shutil.copytree(src_groups, groups_root(uploads))
        copied += [f"{g.name}/{f.name}" for g in list_group_dirs(uploads) for f in g.glob("*.xlsx")]
    if not copied:
        raise FileNotFoundError(str(src))
    return copied


def save_program_snapshot(slug: str, label: str, year: str, uploads: Path, data: Path) -> Path:
    """Save this run's inputs into programs/<slug>/<year>/ for reuse next time."""
    dest = program_dir(slug, year)
    dest.mkdir(parents=True, exist_ok=True)
    copied = []
    for name in ("ids.xlsx", "var_names.xlsx", "atzmit.xlsx", "segel.xlsx", "amitim.xlsx"):
        if (uploads / name).exists():
            shutil.copy2(uploads / name, dest / name)
            copied.append(name)
        elif name == "amitim.xlsx":
            (dest / name).unlink(missing_ok=True)  # this run had no peer file
    if (uploads / DECISIONS_FILE).exists():
        shutil.copy2(uploads / DECISIONS_FILE, dest / DECISIONS_FILE)
    else:
        (dest / DECISIONS_FILE).unlink(missing_ok=True)
    if (data / "database.xlsx").exists():
        shutil.copy2(data / "database.xlsx", dest / "database.xlsx")
        copied.append("database.xlsx")
    shutil.rmtree(dest / GROUPS_DIR, ignore_errors=True)
    groups = list_group_dirs(uploads)
    if groups:
        shutil.copytree(groups_root(uploads), dest / GROUPS_DIR)
    meta = {"slug": slug, "label": label, "year": year, "files": copied,
            "groups": [g.name for g in groups]}
    (dest / "meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    catalog = [p for p in list_programs() if not (p.get("slug") == slug and p.get("year") == year)]
    catalog.append(meta)
    (PROGRAMS_DIR / "catalog.json").write_text(json.dumps(catalog, ensure_ascii=False, indent=2), encoding="utf-8")
    return dest


# ── Pipeline ─────────────────────────────────────────────────────────────────
def build_delivery_zip(*, program_label, year, period, uploads_dir, data_dir, output_dir) -> tuple[bytes, str]:
    root_name = f"{program_label}_{year}_{period}".replace(" ", "_")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        group_dirs = list_group_dirs(uploads_dir)
        hebrew = {i: h for i, _l, h, _r in INPUT_DISPLAY_ORDER}
        for internal, _label, hebrew_name, _req in INPUT_DISPLAY_ORDER:
            src = uploads_dir / internal
            if src.exists():
                # with added groups, group 1's evaluation files get their own folder too
                sub = f"{FIRST_GROUP}/" if group_dirs and internal in hebrew_group_files() else ""
                zf.write(src, f"{root_name}/01_input/{sub}{hebrew_name}")
        for g in group_dirs:
            for f, _lbl in GROUP_FILES:
                if (g / f).exists():
                    zf.write(g / f, f"{root_name}/01_input/{g.name}/{hebrew[f]}")
        for fname in ("database.xlsx", "table.xlsx", "segel-scores.xlsx", "ריכוז_ציונים.xlsx"):
            src = data_dir / fname
            if src.exists():
                zf.write(src, f"{root_name}/02_data/{fname}")
        end_dir = output_dir / "end-year"
        if end_dir.exists():
            for fp in end_dir.rglob("*"):
                if fp.is_file():
                    zf.write(fp, f"{root_name}/05_end_year/{fp.relative_to(end_dir).as_posix()}")
        for folder, zip_folder in (
            ("reports-output-segel", "03_reports-segel"),
            ("reports-output-students", "04_reports-students"),
        ):
            base = output_dir / folder
            if base.exists():
                for fp in base.rglob("*"):
                    if fp.is_file() and fp.name != "logo.png":
                        zf.write(fp, f"{root_name}/{zip_folder}/{fp.relative_to(base).as_posix()}")
        readme = (
            f"פרופיל הבוגר — {program_label} — {year} — {period}\n\n"
            "מבנה ה-ZIP:\n\n"
            "01_input/     = הקבצים שהעלית (בתוכנית עם קבוצות: תת-תיקייה לכל קבוצה)\n"
            "02_data/      = database, table, segel-scores, ריכוז_ציונים\n"
            "03_reports-segel/     = כרטיסים לצוות\n"
            "04_reports-students/  = כרטיסים לחניכים\n"
            "05_end_year/  = (רק בסוף שנה) רשימות, בדיקת שמות, יצוא מקורי\n"
        )
        zf.writestr(f"{root_name}/README.txt", readme.encode("utf-8"))
    return buf.getvalue(), f"{root_name}.zip"


def run_full_pipeline(paths, program_label, year, period, include_peers, gen_pdf, step, on_progress) -> dict:
    uploads, data, output = paths["uploads"], paths["data"], paths["output"]

    if output.exists():
        shutil.rmtree(output)
    output.mkdir(parents=True, exist_ok=True)

    step("מכין את קבצי הסגל")
    rebuild_segel(uploads)
    extra_groups = list_group_dirs(uploads)
    for g in extra_groups:
        miss = group_missing(g)
        if miss:
            raise FileNotFoundError(f"בקבוצה «{g.name}» חסר: " + ", ".join(miss))
    if extra_groups:
        step(f"{len(extra_groups) + 1} קבוצות: " + " · ".join([FIRST_GROUP] + [g.name for g in extra_groups]))
    sources = all_segel_sources(uploads)

    ids_path = resolve_input_file(uploads, "ids")
    var_names_path = resolve_input_file(uploads, "var_names")
    if ids_path is None:
        raise FileNotFoundError("חסר ids.xlsx")
    if var_names_path is None:
        raise FileNotFoundError("חסר var_names.xlsx")

    warnings: list[str] = []
    end_year_info = None
    if period == "END_OF_YEAR" and sources:
        step("סוף שנה: מפיק רשימות ובדיקת שמות")
        end_year_info = export_end_year_lists(
            nemala_paths=sources, ids_path=ids_path, output_dir=output / "end-year"
        )

    has_surveys = (uploads / "atzmit.xlsx").exists() and (uploads / "segel.xlsx").exists()
    order_sources = sources
    if has_surveys:
        step("מתאים שמות ותעודות זהות לרשימת החניכים")
        roster, questions, strangers = scan_identities(uploads, include_peers)
        resolved = data / "resolved"
        shutil.rmtree(resolved, ignore_errors=True)
        # copies of each group's files with the user's answers applied (group 1 first)
        group_dirs = apply_decisions(
            evaluation_sets(uploads), questions, load_decisions(uploads), resolved
        )
        order_sources = [g / "segel.xlsx" for g in group_dirs]
        decisions = load_decisions(uploads)
        for q in questions:
            ans = valid_answer(q, decisions)
            who = f"{q.person.name or 'ללא שם'} – {q.person.pid}"
            warnings.append(
                f"לפי תשובתך, הציונים של {who} לא נכנסו לחישובים ({', '.join(q.person.sources)})"
                if ans == IGNORE else
                f"לפי תשובתך, הציונים של {who} נכנסו לחישובים של {roster.get(int(ans))} – {ans} "
                f"({', '.join(q.person.sources)})"
            )
        if strangers:
            warnings.append(
                f"{len(strangers)} מופיעים בקובצי ההערכה אבל לא ב-IDS, ולכן לא נכנסו לחישובים: "
                + " · ".join(f"{p.name or 'ללא שם'} – {p.pid}" for p in strangers)
            )
        step("בונה מאגר ציונים מהשאלונים" + (" של כל הקבוצות" if extra_groups else ""))
        summary = build_database(
            uploads_dir=uploads,
            data_dir=data,
            period=period,
            include_peers=include_peers,  # each group's peer file is used if it was uploaded
            group_dirs=group_dirs,
        )
        warnings.extend(summary["notes"])
        for kind, label, n in summary["columns_without_id"]:
            warnings.append(
                f"בקובץ הערכת {kind} יש {n} עמודות ציונים בלי ת.ז. בכותרת, ולכן הן לא נכנסו לחישובים: «{label}»"
            )
    elif resolve_input_file(data, "database"):
        summary = {"row_count": None, "student_count": None, "type_counts": {}}
    else:
        raise FileNotFoundError("חסרים קבצי הערכה עצמית/סגל או database.xlsx")
    db_path = resolve_input_file(data, "database")
    if db_path is None:
        raise FileNotFoundError("לא נוצר database.xlsx")

    step("בודק את איכות הנתונים")
    val = validate_database(
        database_path=db_path, ids_path=ids_path, vars_path=var_names_path, period=period
    )
    if val["blocking"]:
        raise ValueError("בדיקת נתונים נכשלה: " + "; ".join(val["issues"]))
    warnings.extend(val.get("warnings", []))

    if end_year_info is not None:
        for err in end_year_info.get("errors", [])[:20]:
            warnings.append(
                err.get("הודעה")
                or (
                    f"שגיאת שם בנמלה: ת.ז. {err.get('ת.ז.') or err.get('ת.ז. חשודה')} — "
                    f"בנמלה «{err.get('בנמלה') or err.get('שם חשוד')}» / "
                    f"ב-ids «{err.get('ב־ids') or err.get('שם מוצע')}» ({err.get('סוג')})"
                )
            )

    step("מחשב ריכוז ציונים")
    rikuz_path = data / "ריכוז_ציונים.xlsx"
    start_rikuz = uploads / "start_rikuz.xlsx"
    layout = rikuz_layout(
        load_var_names(var_names_path),
        school_9_10=display_program_label(program_label) in SCHOOL_9_10,
    )
    if layout.unweighted:
        warnings.append(unweighted_note(layout))
    extras = staff_extras(order_sources, load_var_names(var_names_path), layout)
    if any(q.by_order for q in extras):
        warnings.append(by_order_note(extras))
    generate_rikuz(
        extras=extras,
        layout=layout,
        database_path=db_path,
        ids_path=ids_path,
        var_names_path=var_names_path,
        output_path=rikuz_path,
        period=period,
        start_rikuz_path=start_rikuz if start_rikuz.exists() else None,
        student_id_order=person_order_from_nemala(order_sources),
    )
    if period == "END_OF_YEAR":
        (output / "end-year").mkdir(parents=True, exist_ok=True)
        shutil.copy2(rikuz_path, output / "end-year" / "ריכוז_ציונים.xlsx")

    step("מפיק כרטיסים")
    rep = generate_all_reports(
        ids_path=ids_path,
        database_path=db_path,
        output_dir=output,
        period=period,
        report_types=["segel", "students"],
        generate_pdf=gen_pdf,
        var_names_path=var_names_path,  # cards show only the questions in VAR
        progress_callback=on_progress,
    )

    step("שומר ואורז ZIP")
    save_program_snapshot(slugify(program_label), program_label, year, uploads, data)
    zip_bytes, zip_name = build_delivery_zip(
        program_label=program_label, year=year, period=period,
        uploads_dir=uploads, data_dir=data, output_dir=output,
    )
    return {
        "build": summary,
        "reports": rep,
        "rikuz_path": rikuz_path,
        "end_year": end_year_info,
        "zip_bytes": zip_bytes,
        "zip_name": zip_name,
        "warnings": warnings,
    }


def preview_html(path: Path) -> str:
    """Report HTML with its relative logo inlined so it renders inside the preview frame."""
    content = path.read_text(encoding="utf-8")
    logo = path.parent / "logo.png"
    if not logo.exists():
        logo = ASSETS_DIR / "logo.png"
    if logo.exists():
        data_uri = "data:image/png;base64," + base64.b64encode(logo.read_bytes()).decode("ascii")
        content = content.replace('src="logo.png"', f'src="{data_uri}"')
    return content


def reset_run() -> None:
    st.session_state.run_id = new_run_id()
    for k in ("last_result", "last_package_bytes", "last_package_name", "last_rikuz_bytes",
              "rikuz_only_bytes", "rikuz_only_name", "rikuz_only_result", "nemala_fix_log",
              "rikuz_upload_sig"):
        st.session_state[k] = None
    st.session_state.processed_uploads = []
    st.session_state.nemala_upload_epoch += 1


# ── Sidebar ──────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown(
        '<div class="gp-brand"><div class="logo">פ</div><div><b>פרופיל הבוגר</b>'
        "<small>מחולל כרטיסים וריכוזי ציונים</small></div></div>",
        unsafe_allow_html=True,
    )

    st.markdown('<div class="gp-side-h">מה להפיק</div>', unsafe_allow_html=True)
    if st.session_state.workflow_mode not in ("full", "rikuz_only"):
        st.session_state.workflow_mode = "full"
    mode = st.segmented_control(
        "מה להפיק",
        options=["full", "rikuz_only"],
        format_func={"full": "כרטיסים", "rikuz_only": "ריכוז ציונים בלבד"}.get,
        default=st.session_state.workflow_mode,
        label_visibility="collapsed",
        width="stretch",
        required=True,
    )
    if mode:
        st.session_state.workflow_mode = mode
    rikuz_mode = st.session_state.workflow_mode == "rikuz_only"

    st.markdown('<div class="gp-side-h">תוכנית ומועד</div>', unsafe_allow_html=True)
    catalog = list_programs()
    labels = sorted({display_program_label(p["label"]) for p in catalog} | set(PROGRAM_LABELS.values()))
    current_label = display_program_label(st.session_state.selected_program_label)
    if current_label and current_label not in labels:
        labels = [current_label] + labels
    choice = st.selectbox(
        "תוכנית",
        labels + [NEW_PROGRAM],
        index=(labels.index(current_label) if current_label in labels else 0),
    )
    if choice == NEW_PROGRAM:
        program_label = st.text_input("שם התוכנית החדשה", placeholder="למשל: מאיץ צפון").strip()
    else:
        program_label = choice
    if display_program_label(program_label) in SCHOOL_9_10:
        st.caption("שכבות ט ו-י: ריכוז הציונים מחושב לפי 10 שאלות, בלי «זהות ושייכות»")

    year = st.text_input("שנה", value=st.session_state.selected_year).strip()
    saved_years = sorted(
        {str(p.get("year")) for p in catalog if display_program_label(p.get("label", "")) == program_label}
    )
    if saved_years:
        st.caption("שנים שמורות: " + " · ".join(saved_years))

    period_opts = ["START_OF_YEAR", "END_OF_YEAR"] if rikuz_mode else PERIOD_OPTIONS
    if st.session_state.period not in period_opts:
        st.session_state.period = "START_OF_YEAR"
    st.session_state.period = st.selectbox(
        "מועד",
        options=period_opts,
        format_func=PERIOD_HE.get,
        index=period_opts.index(st.session_state.period),
        key=f"period_{'rikuz' if rikuz_mode else 'full'}",
    )

    if not rikuz_mode:
        st.session_state.include_peers = st.toggle(
            "כלול הערכת עמיתים", value=st.session_state.include_peers
        )

    if program_label:
        st.session_state.selected_program_label = program_label
    st.session_state.selected_year = year

    st.markdown('<div class="gp-side-h">מערכת</div>', unsafe_allow_html=True)
    wkhtml = pdf_engine()
    if wkhtml:
        st.markdown(f'<div class="gp-sys ok">✓ PDF זמין ({wkhtml})</div>', unsafe_allow_html=True)
    else:
        st.markdown(
            '<div class="gp-sys warn">אין מנוע PDF — יופקו כרטיסי HTML בלבד</div>',
            unsafe_allow_html=True,
        )
    st.write("")
    if st.button("התחלה מחדש", icon=":material/restart_alt:", width="stretch",
                 help="מנקה את הקבצים והתוצאות של ההרצה הנוכחית"):
        reset_run()
        st.rerun()

# ── Main ─────────────────────────────────────────────────────────────────────
paths = get_paths()
period = st.session_state.period
period_he = PERIOD_HE.get(period, period)
is_end = period == "END_OF_YEAR"
include_peers = st.session_state.include_peers

st.markdown(
    f"""
<div class="gp-hero">
  <div>
    <div class="gp-eyebrow">{"ריכוז ציונים" if rikuz_mode else "כרטיסי פרופיל הבוגר"}</div>
    <h1 class="gp-title">{"הפקת ריכוז ציונים מנמלה" if rikuz_mode else "הכנת כרטיסים לתוכנית"}</h1>
  </div>
  <div class="gp-chips">
    <span class="gp-chip">תוכנית <b>{esc(program_label or "—")}</b></span>
    <span class="gp-chip">שנה <b>{esc(year or "—")}</b></span>
    <span class="gp-chip">מועד <b>{esc(period_he)}</b></span>
  </div>
</div>
""",
    unsafe_allow_html=True,
)
show_flash()

if not program_label or not year:
    st.warning("בחרי תוכנית והקלידי שנה בסרגל הצד כדי להמשיך.", icon=":material/arrow_forward:")
    st.stop()


# ═════════════════════════════ Rikuz-only mode ═══════════════════════════════
if rikuz_mode:
    uploads = paths["uploads"]
    group_dir = uploads / "rikuz_groups"
    start_rikuz = uploads / "start_rikuz.xlsx"
    rikuz_vars = uploads / "rikuz_var_names.xlsx"  # optional: only these questions

    nemala_paths = sorted(group_dir.glob("*.xlsx")) if group_dir.exists() else []
    can_rikuz = bool(nemala_paths) and (start_rikuz.exists() if is_end else True)
    rikuz_stepper_slot = st.empty()

    with st.container(key="card_rikuz_upload"):
        section_header(
            "1", "העלאת קבצים",
            "תהליך נפרד מהכרטיסים — לא צריך ids. קובץ שמות שאלות (VAR) הוא רשות: אם מעלים אותו, הריכוז מחושב רק לפי השאלות שבו. השם, ת.ז. והשאלה נלקחים מכותרות העמודות בנמלה; "
            "כמה קבצי סגל נכנסים לאותה טבלה.",
        )
        rikuz_uploads = st.file_uploader(
            "קבצי הערכת סגל (נמלה)" + (" וריכוז תחילת שנה" if is_end else ""),
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            key=f"rikuz_only_upload_{st.session_state.nemala_upload_epoch}",
            help="אפשר לגרור כמה קבצי סגל יחד (למשל קובץ לכל קבוצה).",
        )
        sig = tuple(sorted(uf.file_id for uf in rikuz_uploads)) if rikuz_uploads else None
        if sig and sig != st.session_state.rikuz_upload_sig:
            st.session_state.rikuz_upload_sig = sig
            group_dir.mkdir(parents=True, exist_ok=True)
            for old in group_dir.glob("*.xlsx"):
                old.unlink()
            rikuz_vars.unlink(missing_ok=True)
            for uf in rikuz_uploads:
                internal = resolve_upload_name(uf.name)
                if internal == "start_rikuz.xlsx" or ("ריכוז" in uf.name and "תחילת" in uf.name):
                    save_upload(uf, start_rikuz)
                elif internal == "var_names.xlsx":
                    save_upload(uf, rikuz_vars)
                elif internal == "segel.xlsx" or "סגל" in uf.name:
                    dest = group_dir / f"{safe_stem(uf.name)}.xlsx"
                    n = 2
                    while dest.exists():
                        dest = group_dir / f"{safe_stem(uf.name)}_{n}.xlsx"
                        n += 1
                    save_upload(uf, dest)
                else:
                    st.toast(f"לא זוהה: {uf.name}", icon=":material/help:")
            st.session_state.rikuz_only_bytes = None
            st.rerun()

        tiles = [{
            "name": "הערכת סגל (נמלה)",
            "fn": ", ".join(p.name for p in nemala_paths) if nemala_paths else "שם הקובץ צריך לכלול «סגל»",
            "state": "ok" if nemala_paths else "miss",
            "badge": f"{len(nemala_paths)} קבצים" if nemala_paths else "חסר",
        }]
        if is_end:
            tiles.append({
                "name": "ריכוז תחילת שנה",
                "fn": "start_rikuz.xlsx" if start_rikuz.exists() else "ריכוז תחילת שנה.xlsx",
                "state": "ok" if start_rikuz.exists() else "miss",
                "badge": "מוכן" if start_rikuz.exists() else "חסר",
            })
        tiles.append({
            "name": "שמות שאלות (VAR)",
            "fn": "var_names.xlsx",
            "state": "ok" if rikuz_vars.exists() else "opt",
            "badge": "מוכן" if rikuz_vars.exists() else "רשות",
        })
        file_tiles(tiles)

        def _fix_groups(sources, fixed):
            install_fixed_group_files(sources, fixed, group_dir)
            st.session_state.rikuz_upload_sig = None

        render_orphan_fix_panel(nemala_paths, uploads / "nemala_fixed", _fix_groups)

    st.write("")
    with st.container(key="card_rikuz_run"):
        section_header("2", "הפקה והורדה", f"ריכוז ציונים — {period_he}" + (" כולל הפרש מתחילת השנה" if is_end else ""))
        if not can_rikuz:
            st.caption(
                "חסרים קבצים: " + ("קובץ הערכת סגל אחד לפחות, וגם ריכוז תחילת שנה." if is_end
                                  else "העלי לפחות קובץ אחד של הערכת סגל.")
            )
        if st.button(f"הפק ריכוז ציונים — {period_he}", type="primary", icon=":material/table_chart:",
                     disabled=not can_rikuz, width="stretch"):
            try:
                out_path = paths["data"] / ("ריכוז_ציונים_סוף_שנה.xlsx" if is_end else "ריכוז_ציונים_תחילת_שנה.xlsx")
                with st.spinner("מחשב ריכוז ציונים..."):
                    result = generate_grouped_rikuz_from_nemala(
                        nemala_paths=nemala_paths,
                        output_path=out_path,
                        start_rikuz_path=start_rikuz if is_end else None,
                        include_start_diff=is_end,
                        var_names_path=rikuz_vars if rikuz_vars.exists() else None,
                        school_9_10=display_program_label(program_label) in SCHOOL_9_10,
                    )
                st.session_state.rikuz_only_bytes = out_path.read_bytes()
                st.session_state.rikuz_only_name = (
                    f"ריכוז_ציונים_{program_label}_{year}_{period}.xlsx".replace(" ", "_")
                )
                orphans = result.get("orphan_issues") or []
                orphan_msgs = {o.get("הודעה") or "" for o in orphans}
                st.session_state.rikuz_only_result = {
                    "period": period,
                    "student_count": result.get("student_count"),
                    "orphans": [o.get("הודעה") or o.get("סוג") for o in orphans],
                    "warnings": [w for w in result.get("warnings", []) if w not in orphan_msgs],
                }
            except Exception as e:
                st.error(f"שגיאה: {e}")

        res = st.session_state.rikuz_only_result
        if res and res.get("period") != period:  # result belongs to another period
            st.session_state.rikuz_only_result = res = None
            st.session_state.rikuz_only_bytes = None
        if st.session_state.rikuz_only_bytes and res:
            st.success(f"נוצר ריכוז אחד ל־{res['student_count']} משתתפים")
            st.download_button(
                f"הורד ריכוז ציונים ({period_he})",
                data=st.session_state.rikuz_only_bytes,
                file_name=st.session_state.rikuz_only_name or "rikuz.xlsx",
                mime=XLSX_MIME, type="primary", icon=":material/download:", width="stretch",
            )
            if res["orphans"]:
                st.error(f"{len(res['orphans'])} חשדות לטעות בשם בכותרות נמלה — בדקי לפני שימוש בריכוז")
            if res["orphans"] or res["warnings"]:
                with st.expander(f"הערות ({len(res['orphans']) + len(res['warnings'])})"):
                    for w in res["orphans"] + res["warnings"]:
                        st.markdown(f"- {w}")
    with rikuz_stepper_slot:
        stepper([
            ("העלאת קבצי נמלה", "הערכת סגל" + (" + ריכוז תחילת שנה" if is_end else ""),
             "done" if can_rikuz else "current"),
            ("הפקה והורדה", "קובץ Excel אחד",
             "done" if st.session_state.rikuz_only_bytes else ("current" if can_rikuz else "todo")),
        ])
    st.stop()


# ═══════════════════════════════ Cards mode ══════════════════════════════════
uploads, data, output = paths["uploads"], paths["data"], paths["output"]

required = {"ids.xlsx", "var_names.xlsx", "atzmit.xlsx", "segel.xlsx"}  # peers are optional

# Card 1 is rendered first so uploads are saved before readiness is computed.
card1 = st.container()
st.write("")
card2 = st.container(key="card_generate")
st.write("")
card3 = st.container(key="card_results")

with card1:
    stepper_slot = st.empty()
    with st.container(key="card_files"):
        section_header(
            "1", "קבצי הקלט",
            "גררי את כל הקבצים יחד — Excel או CSV, בשמות בעברית או באנגלית. "
            "בתוכנית עם כמה קבוצות: כאן מעלים את קבוצה 1, ולכל קבוצה נוספת לוחצים «הוסף קבוצה» למטה "
            "ומעלים לה רק את קובצי ההערכה. קובץ הערכת עמיתים הוא רשות — אפשר להפיק כרטיסים בלעדיו."
            + (" לסוף שנה אפשר להוסיף גם «ריכוז תחילת שנה.xlsx» לחישוב הפרש." if is_end else ""),
        )
        uploaded_files = st.file_uploader(
            "קבצי הקלט",
            type=["xlsx", "xls", "csv"],
            accept_multiple_files=True,
            key=f"multi_upload_{st.session_state.nemala_upload_epoch}",
            label_visibility="collapsed",
        )
        process_card_uploads(uploaded_files, paths)

        slug = slugify(program_label)
        snap = program_dir(slug, year)
        has_snapshot = snap.exists() and any(snap.glob("*.xlsx"))
        b1, b2 = st.columns(2)
        with b1:
            if st.button(
                f"טען קבצים שמורים · {program_label} {year}",
                icon=":material/folder_open:", width="stretch", disabled=not has_snapshot,
                help=("טוען את הקבצים שנשמרו בהרצה קודמת של התוכנית והשנה" if has_snapshot
                      else f"אין שמירה בשם programs/{slug}/{year}"),
            ):
                try:
                    copied = load_inputs_from(snap, paths)
                    flash("success", f"נטענו {len(copied)} קבצים מהשמירה של {program_label} {year}")
                except Exception as e:
                    flash("error", f"הטעינה נכשלה: {e}")
                st.rerun()
        with b2:
            if st.button("טען מתיקיית input", icon=":material/drive_folder_upload:", width="stretch",
                         disabled=not any(INPUT_DIR.glob("*.xls*")) if INPUT_DIR.exists() else True,
                         help=f"טוען את הקבצים שנמצאים ב-{INPUT_DIR}"):
                try:
                    copied = load_inputs_from(INPUT_DIR, paths)
                    flash("success", f"נטענו {len(copied)} קבצים מתיקיית input")
                except Exception as e:
                    flash("error", f"הטעינה נכשלה: {e}")
                st.rerun()

        sources = segel_sources(uploads)
        tiles = []
        for internal, label, heb, _req in INPUT_DISPLAY_ORDER:
            req = internal in required
            exists = (uploads / internal).exists()
            fn = heb
            badge = "מוכן" if exists else ("חסר" if req else "רשות")
            if internal == "segel.xlsx" and len(sources) > 1:
                fn = " + ".join(p.name for p in sources)
                badge = f"{len(sources)} קבצים"
            tiles.append({"name": label, "fn": fn, "badge": badge,
                          "state": "ok" if exists else ("miss" if req else "opt")})
        if is_end:
            ok = (uploads / "start_rikuz.xlsx").exists()
            tiles.append({"name": "ריכוז תחילת שנה", "fn": "ריכוז תחילת שנה.xlsx",
                          "state": "ok" if ok else "opt", "badge": "מוכן" if ok else "רשות"})
        file_tiles(tiles)
        render_groups_panel(uploads)
        identity_slot = st.empty()  # filled once all required files are in
        sources = all_segel_sources(uploads)

        with st.expander("מה כל קובץ, ומה מקבלים ב-ZIP", icon=":material/info:"):
            c1, c2 = st.columns(2)
            with c1:
                st.markdown("##### קלט — מה שמעלים")
                for internal, label, heb, _req in INPUT_DISPLAY_ORDER:
                    st.markdown(f"**{label}** · `{heb}`")
                    st.caption(INPUT_FILE_HELP.get(internal, ""))
            with c2:
                st.markdown("##### פלט — מה שמקבלים")
                for p, desc in OUTPUT_DISPLAY_ORDER:
                    st.markdown(f"`{p}`")
                    st.caption(desc)
            st.info(
                "קבצי הפלט (database, table, כרטיסים) נוצרים מהשאלונים ואינם הקבצים שהעלית. "
                "ציונים ריקים ו־0 לא נכנסים לממוצע. הלוגו קבוע בכרטיס."
            )

        if is_end:
            def _fix_segel(srcs, fixed):
                # fix each staff file in place (group 1's Nemala exports and every added
                # group's segel.xlsx), then rebuild group 1's merged staff file
                for src, fx in zip(srcs, fixed):
                    if fx.exists():
                        shutil.copy2(fx, src)
                rebuild_segel(uploads)

            render_orphan_fix_panel(sources, uploads / "nemala_fixed", _fix_segel)

missing = [lbl for internal, lbl, _h, _r in INPUT_DISPLAY_ORDER
           if internal in required and not (uploads / internal).exists()]
for _g in list_group_dirs(uploads):
    _m = group_missing(_g)
    if _m:
        missing.append(f"{_g.name}: " + ", ".join(_m))
open_questions = 0
if not missing:
    with card1, identity_slot.container():
        open_questions = render_identity_questions(uploads, include_peers)
ready = not missing and not open_questions
has_result = bool(st.session_state.last_package_bytes)

with card2:
    section_header("2", "הפקה", "בונה מאגר ציונים, בודק את הנתונים, מחשב ריכוז ציונים ומפיק כרטיס לצוות וכרטיס לחניכה.")
    gen_pdf = st.toggle("הפק גם PDF", value=wkhtml is not None, disabled=wkhtml is None,
                        help=None if wkhtml else "אין מנוע PDF זמין בשרת הזה")
    if missing:
        st.caption("חסרים: " + " · ".join(missing))
    if open_questions:
        st.caption(f"לפני ההפקה צריך לענות על השאלות «אותו תלמיד?» למעלה ({open_questions})")
    if st.button("הכן את כל הכרטיסים והקבצים", type="primary", icon=":material/rocket_launch:",
                 disabled=not ready, width="stretch"):
        t0 = time.time()
        status = st.status("מפיק...", expanded=True)
        with status:
            bar = st.progress(0.0)
            line = st.empty()

            def step(msg):
                st.write(f"• {msg}")

            def on_progress(done, total, sid):
                bar.progress(done / total if total else 0.0)
                line.caption(f"כרטיס {done} מתוך {total} · {sid}")

            try:
                result = run_full_pipeline(
                    paths, program_label, year, period, include_peers,
                    gen_pdf and wkhtml is not None, step, on_progress,
                )
            except Exception as e:
                status.update(label="ההפקה נכשלה", state="error", expanded=True)
                st.error(f"שגיאה: {e}")
                result = None
        if result:
            ey = result.get("end_year") or None
            st.session_state.last_result = {
                "program": program_label, "year": year, "period": period,
                "report_count": result["reports"]["report_count"],
                "pdf_count": result["reports"].get("pdf_count", 0),
                "student_count": result["reports"]["student_count"],
                "row_count": result["build"].get("row_count"),
                "type_counts": result["build"].get("type_counts") or {},
                "end_year": {k: ey.get(k) for k in ("participant_count", "staff_count", "error_count", "warning_count")} if ey else None,
                "warnings": result["warnings"],
                "seconds": round(time.time() - t0, 1),
            }
            st.session_state.last_package_bytes = result["zip_bytes"]
            st.session_state.last_package_name = result["zip_name"]
            rp = result.get("rikuz_path")
            st.session_state.last_rikuz_bytes = Path(rp).read_bytes() if rp and Path(rp).exists() else None
            status.update(label=f"הושלם · {result['reports']['report_count']} כרטיסים", state="complete", expanded=False)
            has_result = True

with card3:
    res = st.session_state.last_result
    section_header("3", "תוצאות והורדה")
    if not (has_result and res):
        st.caption("אחרי ההפקה יופיעו כאן כפתור ההורדה ותצוגה מקדימה של הכרטיסים.")
    else:
        stale = (res["program"], res["year"], res["period"]) != (program_label, year, period)
        if stale:
            st.warning(
                f"התוצאות הבאות הן של {res['program']} {res['year']} · {PERIOD_HE.get(res['period'])} — "
                "ההגדרות בסרגל הצד השתנו מאז.", icon=":material/history:",
            )
        m = st.columns(5)
        m[0].metric("חניכים", res["student_count"])
        m[1].metric("כרטיסים", res["report_count"])
        m[2].metric("קובצי PDF", res.get("pdf_count", 0))
        m[3].metric("שורות במאגר", res["row_count"] if res["row_count"] is not None else "—")
        m[4].metric("הערות", len(res["warnings"]))

        d1, d2 = st.columns([2, 1])
        with d1:
            st.download_button(
                "הורד ZIP — כרטיסים וקבצי נתונים",
                data=st.session_state.last_package_bytes,
                file_name=st.session_state.last_package_name or "reports.zip",
                mime="application/zip", type="primary", icon=":material/download:", width="stretch",
            )
        with d2:
            if st.session_state.last_rikuz_bytes:
                st.download_button(
                    "ריכוז ציונים (Excel)",
                    data=st.session_state.last_rikuz_bytes,
                    file_name=f"ריכוז_ציונים_{res['program']}_{res['year']}_{res['period']}.xlsx".replace(" ", "_"),
                    mime=XLSX_MIME, icon=":material/table_chart:", width="stretch",
                )

        ey = res.get("end_year")
        if ey:
            st.info(
                f"סוף שנה: {ey.get('participant_count', 0)} משתתפים · {ey.get('staff_count', 0)} אנשי צוות · "
                f"שגיאות שם: {ey.get('error_count', 0)} · אזהרות: {ey.get('warning_count', 0)}"
            )
        if res["warnings"]:
            with st.expander(f"הערות מבדיקת הנתונים ({len(res['warnings'])})", icon=":material/warning:"):
                for w in res["warnings"]:
                    st.markdown(f"- {w}")

        st.markdown("##### תצוגה מקדימה")
        rp = res["period"]
        version = st.segmented_control(
            "גרסה", ["segel", "students"], default="segel",
            format_func={"segel": "כרטיס לצוות", "students": "כרטיס לחניכה"}.get,
            label_visibility="collapsed", key="preview_version", required=True,
        ) or "segel"
        folder = output / f"reports-output-{version}" / rp
        files = sorted(folder.rglob("*.html")) if folder.exists() else []
        if files:
            names = {f: f.stem.replace("_", " ") for f in files}
            pick = st.selectbox("חניכה", files, format_func=names.get, key=f"preview_pick_{version}")
            components.html(preview_html(pick), height=760, scrolling=True)
        else:
            st.caption("לא נמצאו כרטיסים לתצוגה (ייתכן שההרצה אופסה).")

# Stepper reflects the state after this run's actions.
with stepper_slot:
    stepper([
        ("קבצי קלט", "כל הקבצים מוכנים" if ready else (f"חסרים {len(missing)}" if missing else f"שאלות פתוחות: {open_questions}"), "done" if ready else "current"),
        ("הפקה", "כרטיסים, מאגר וריכוז", "done" if has_result else ("current" if ready else "todo")),
        ("הורדה", "ZIP ותצוגה מקדימה", "current" if has_result else "todo"),
    ])
