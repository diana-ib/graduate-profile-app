# -*- coding: utf-8 -*-
"""Load project input files from graduate-profile-app/input/ or programs/."""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any

from app.config import INPUT_DIR, INPUT_FILES, ROOT_DIR
from app.tabular_io import ensure_xlsx_copy

PROGRAMS_DIR = ROOT_DIR / "programs"


def list_programs() -> list[dict[str, Any]]:
    """Return available program/year combinations from programs/."""
    catalog_path = PROGRAMS_DIR / "catalog.json"
    if catalog_path.exists():
        return json.loads(catalog_path.read_text(encoding="utf-8"))

    programs: list[dict[str, Any]] = []
    if not PROGRAMS_DIR.exists():
        return programs
    for slug_dir in sorted(PROGRAMS_DIR.iterdir()):
        if not slug_dir.is_dir():
            continue
        for year_dir in sorted(slug_dir.iterdir()):
            if not year_dir.is_dir():
                continue
            meta_path = year_dir / "meta.json"
            if meta_path.exists():
                programs.append(json.loads(meta_path.read_text(encoding="utf-8")))
            else:
                programs.append(
                    {
                        "slug": slug_dir.name,
                        "label": slug_dir.name,
                        "year": year_dir.name,
                        "files": [p.name for p in year_dir.iterdir() if p.is_file()],
                    }
                )
    return programs


def program_dir(slug: str, year: str) -> Path:
    return PROGRAMS_DIR / slug / year


def copy_program_to_input(slug: str, year: str) -> dict[str, Any]:
    """Copy a program/year snapshot into input/ for active use (Excel files)."""
    src = program_dir(slug, year)
    if not src.exists():
        raise FileNotFoundError(f"Program folder not found: {src}")

    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    copied: list[str] = []
    for stem in ("ids", "var_names", "database"):
        name = ensure_xlsx_copy(src, INPUT_DIR, stem)
        if name:
            copied.append(name)
    for filename in ("atzmit.xlsx", "segel.xlsx", "amitim.xlsx"):
        src_file = src / filename
        if src_file.exists():
            shutil.copy2(src_file, INPUT_DIR / filename)
            copied.append(filename)

    return {"slug": slug, "year": year, "copied": copied, "source": str(src)}


def input_dir_status() -> list[dict[str, Any]]:
    """Return presence/status for each expected file under input/."""
    rows = []
    for filename, label in INPUT_FILES.items():
        path = INPUT_DIR / filename
        rows.append(
            {
                "file": filename,
                "label": label,
                "exists": path.exists(),
                "path": str(path),
            }
        )
    return rows


def load_input_to_workspace(uploads_dir: Path, data_dir: Path) -> dict[str, Any]:
    """
    Copy files from input/ into the session workspace.
    Returns summary of what was loaded.
    """
    uploads_dir.mkdir(parents=True, exist_ok=True)
    data_dir.mkdir(parents=True, exist_ok=True)

    loaded: list[str] = []
    missing: list[str] = []

    for stem in ("ids", "var_names"):
        name = ensure_xlsx_copy(INPUT_DIR, uploads_dir, stem)
        if name:
            loaded.append(name)
        else:
            missing.append(f"{stem}.xlsx")

    for src_name in ("atzmit.xlsx", "segel.xlsx", "amitim.xlsx"):
        src = INPUT_DIR / src_name
        if src.exists():
            shutil.copy2(src, uploads_dir / src_name)
            loaded.append(src_name)
        else:
            missing.append(src_name)

    db_name = ensure_xlsx_copy(INPUT_DIR, data_dir, "database")
    if db_name:
        loaded.append(db_name)
        if (INPUT_DIR / "database.csv").exists() and not (data_dir / "database.csv").exists():
            shutil.copy2(INPUT_DIR / "database.csv", data_dir / "database.csv")

    optional_missing: list[str] = []

    has_excel = (uploads_dir / "atzmit.xlsx").exists() and (uploads_dir / "segel.xlsx").exists()
    has_id_files = (uploads_dir / "ids.xlsx").exists() and (uploads_dir / "var_names.xlsx").exists()
    has_database = (data_dir / "database.xlsx").exists() or (data_dir / "database.csv").exists()

    return {
        "loaded": loaded,
        "missing_required": missing,
        "optional_missing": optional_missing,
        "can_build": has_id_files and has_excel,
        "can_report": has_id_files and has_database,
        "database_preloaded": has_database,
    }


def apply_summary_to_session(summary: dict[str, Any]) -> None:
    """Update Streamlit session state after loading from input/."""
    import streamlit as st

    if summary.get("database_preloaded"):
        st.session_state.database_built = True
    if summary.get("can_report") or summary.get("can_build"):
        st.session_state.uploads_saved = True
    st.session_state.input_load_summary = summary
