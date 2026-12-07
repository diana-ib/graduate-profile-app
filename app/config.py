# -*- coding: utf-8 -*-
"""Application paths and external tool configuration."""

from __future__ import annotations

import os
import shutil
import uuid
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parents[1]
ASSETS_DIR = ROOT_DIR / "assets" / "report-card"
INPUT_DIR = ROOT_DIR / "input"
WORKSPACE_ROOT = ROOT_DIR / "workspace"

# Expected filenames inside input/
INPUT_FILES = {
    "ids.xlsx": "רשימת חניכים",
    "var_names.xlsx": "שמות שאלות",
    "atzmit.xlsx": "הערכה עצמית",
    "segel.xlsx": "הערכת סגל",
    "amitim.xlsx": "הערכת עמיתים",
    "database.xlsx": "מאגר מוכן (דילוג על בנייה)",
}

TYPE_ATZMIT = "עצמית"
TYPE_SEGEL = "סגל"
TYPE_AMITIM = "עמיתים"

DEFAULT_PERIOD = "START_OF_YEAR"
PERIOD_OPTIONS = ["START_OF_YEAR", "MID_YEAR", "END_OF_YEAR"]

COLS_TO_DROP = [
    "מספר סקר",
    "מועד תחילת מענה",
    "מועד עדכון אחרון",
    "שם פרטי משיב",
    "שם משפחה משיב",
    'דוא"ל משיב',
    "טלפון משיב",
    "שפה משיב",
    "תפקיד",
    "ערוץ מענה",
    "סטטוס",
    "מה תפקידך בתוכנית: - Q3673",
    "מדריכה",
]

WKHTMLTOPDF_CANDIDATES = [
    Path(r"C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe"),
    Path(r"C:\Program Files (x86)\wkhtmltopdf\bin\wkhtmltopdf.exe"),
]


def find_wkhtmltopdf() -> Path | None:
    for candidate in WKHTMLTOPDF_CANDIDATES:
        if candidate.exists():
            return candidate
    found = shutil.which("wkhtmltopdf")
    return Path(found) if found else None


def new_run_id() -> str:
    return uuid.uuid4().hex[:12]


def ensure_run_dirs(run_id: str) -> dict[str, Path]:
    base = WORKSPACE_ROOT / run_id
    paths = {
        "base": base,
        "uploads": base / "uploads",
        "data": base / "data",
        "output": base / "output",
    }
    for path in paths.values():
        path.mkdir(parents=True, exist_ok=True)
    return paths


def get_pdfkit_config():
    import pdfkit

    wkhtml = find_wkhtmltopdf()
    if wkhtml is None:
        return None
    if os.name != "nt":
        # Linux servers (e.g. Streamlit Cloud) have no display; render offscreen.
        os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
    return pdfkit.configuration(wkhtmltopdf=str(wkhtml))
