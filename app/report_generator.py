# -*- coding: utf-8 -*-
"""Generate HTML/PDF graduate profile report cards."""

from __future__ import annotations

import json
import re
import shutil
from collections import defaultdict
from datetime import date
from pathlib import Path
from typing import Callable, Optional

import pandas as pd
from yattag import Doc

from app.config import (
    ASSETS_DIR,
    TYPE_AMITIM,
    TYPE_ATZMIT,
    TYPE_SEGEL,
)
from app.pdf_render import html_to_pdf
from app.tabular_io import (
    expand_id_set,
    load_database_frame,
    load_ids_table,
    load_var_names,
    repair_mojibake,
)
from app.scoring_rules import (
    DEFAULT_THRESHOLDS,
    ScoringThresholds,
    format_score,
    group_average,
    self_vs_staff_arrow,
    staff_css_class,
)


def normalize_question(q: str) -> str:
    return (q or "").strip()


def _question_match_key(q: str) -> str:
    return normalize_question(q).replace(" ", "")


def load_ids(ids_path: Path) -> tuple[dict[int, str], list[int]]:
    return load_ids_table(ids_path)


def _hebrew_tokens(q: str) -> list[str]:
    q = normalize_question(q)
    q = re.sub(r"\s*-\s*Q\d+\s*$", "", q, flags=re.I)
    return [m.strip() for m in re.findall(r"[א-ת][א-ת\s,'()]+", q) if len(m.strip()) >= 6]


EXTRA_QUESTIONS_TITLE = "أسئلة إضافية - שאלות נוספות"


def _question_tail(q: str) -> str:
    """Hebrew half of a bilingual question, without spaces and punctuation."""
    return re.sub(r"[^א-ת]", "", normalize_question(q).rsplit(" - ", 1)[-1]) or _question_match_key(q)


def questions_for_cards(allvars: dict, var_names: list[str]) -> dict[str, list[str]]:
    """The VAR file's questions, arranged under the card's domains.

    Questions that are not in VAR are left off the card; a VAR question the card
    template does not know goes under a domain of its own at the end.
    """
    domain_of = {_question_tail(q): title for title, qs in allvars.items() for q in qs}
    order = {tail: i for i, tail in enumerate(domain_of)}
    out: dict[str, list[str]] = {title: [] for title in allvars}
    out[EXTRA_QUESTIONS_TITLE] = []
    known = [q for q in var_names if _question_tail(q) in domain_of]
    for q in sorted(known, key=lambda q: order[_question_tail(q)]):
        out[domain_of[_question_tail(q)]].append(q)
    out[EXTRA_QUESTIONS_TITLE] = [q for q in var_names if _question_tail(q) not in domain_of]
    return {title: qs for title, qs in out.items() if qs}


def load_database(database_path: Path, period: str) -> dict:
    database: dict = {}
    df = load_database_frame(database_path, default_period=period)
    if df.empty:
        return database

    for vals in df.itertuples(index=False, name=None):
        rec = dict(zip(df.columns, vals))
        try:
            id_ = int(float(rec["id"]))
            row_period = str(rec.get("period") or period).strip()
            vartype = str(rec.get("type") or "").strip()
            var = normalize_question(str(rec.get("question") or ""))
            rate = rec.get("rate")
            if rate is None or (isinstance(rate, float) and pd.isna(rate)):
                rate = ""
            else:
                rate = str(rate).strip()
            if rate in {"nan", "None"}:
                rate = ""
            database[(id_, row_period, vartype, var)] = rate
            database[(id_, row_period, vartype, _question_match_key(var))] = rate
            for tok in _hebrew_tokens(var):
                database[(id_, row_period, vartype, tok)] = rate
        except Exception:
            continue
    return database


def _lookup(database: dict, id_: int, period: str, vartype: str, question: str) -> str:
    clean = normalize_question(question)
    for key in (clean, _question_match_key(clean), *_hebrew_tokens(clean)):
        val = database.get((id_, period, vartype, key))
        if val not in (None, ""):
            return val
    want = set(_hebrew_tokens(clean))
    if not want:
        return ""
    for (db_id, db_period, db_type, db_q), val in database.items():
        if db_id == id_ and db_period == period and db_type == vartype:
            have = set(_hebrew_tokens(str(db_q)))
            if want & have and val not in (None, ""):
                return val
    return ""


def compute_group_staff_averages(
    database: dict,
    period: str,
    allowed_ids: Optional[set[int]] = None,
) -> dict[str, str]:
    """Mean staff score per question across roster students only."""
    allowed = expand_id_set(allowed_ids) if allowed_ids else None
    buckets: dict[str, list] = defaultdict(list)
    seen: set[tuple] = set()
    for (id_, row_period, vartype, question), rate in database.items():
        if vartype != TYPE_SEGEL or row_period != period:
            continue
        if allowed is not None and expand_id_set([id_]).isdisjoint(allowed):
            continue
        if question == _question_match_key(question):
            continue
        key = (id_, question)
        if key in seen:
            continue
        seen.add(key)
        buckets[normalize_question(question)].append(rate)
    return {q: group_average(vals) for q, vals in buckets.items()}


def _build_legend(strings: dict) -> str:
    doc, tag, text = Doc().tagtext()
    with tag("p", klass="legend"):
        text(strings.get("MIKRA_TITLE", "מקרא - تفسير"))
    with tag("p"):
        with tag("span", klass="arrow"):
            text(strings.get("MIKRA_UP_ARROW", "▲"))
        text(" " + strings.get("MIKRA_UP_ARROW_MEANING", ""))
    with tag("p"):
        with tag("span", klass="arrow"):
            text(strings.get("MIKRA_DOWN_ARROW", "▼"))
        text(" " + strings.get("MIKRA_DOWN_ARROW_MEANING", ""))
    with tag("p"):
        with tag("span", klass="green"):
            text(strings.get("MIKRA_GREEN", ""))
        text(" " + strings.get("MIKRA_GREEN_MEANING", ""))
    with tag("p"):
        with tag("span", klass="red"):
            text(strings.get("MIKRA_RED", ""))
        text(" " + strings.get("MIKRA_RED_MEANING", ""))
    return doc.getvalue()


def gen_report(
    id_: int,
    path: Path,
    *,
    period: str,
    include_group_avg: bool,
    template_html: str,
    titles: list,
    allvars: dict,
    strings: dict,
    database: dict,
    group_avgs: dict,
    name_per_id: dict,
    assets_dir: Path,
    thresholds: ScoringThresholds = DEFAULT_THRESHOLDS,
    generate_pdf: bool = True,
) -> Path:
    html = template_html
    html = html.replace("{DATE}", date.today().strftime("%d/%m/%Y"))
    html = html.replace("{ID}", str(id_))
    display_name = repair_mojibake(name_per_id.get(id_, "") or "")
    html = html.replace("{NAME}", display_name)
    heading = f"{display_name} – {id_}" if display_name else str(id_)
    html = html.replace("{HEADING}", heading)

    doc, tag, text = Doc().tagtext()
    headers = titles if include_group_avg else titles[:-1]
    for h in headers:
        with tag("th"):
            text(h)
    html = html.replace("{TABLE_HEAD}", doc.getvalue())

    doc, tag, text = Doc().tagtext()
    for group_title, vars_list in allvars.items():
        for i, var in enumerate(vars_list):
            clean_var = normalize_question(var)
            self_val = _lookup(database, id_, period, TYPE_ATZMIT, clean_var)
            staff_val = _lookup(database, id_, period, TYPE_SEGEL, clean_var)
            peer_val = _lookup(database, id_, period, TYPE_AMITIM, clean_var)
            arrow = self_vs_staff_arrow(self_val, staff_val, thresholds)
            staff_class = staff_css_class(staff_val, thresholds)
            group_val = group_avgs.get(clean_var, "")
            if not group_val:
                want = set(_hebrew_tokens(clean_var))
                for gq, gv in group_avgs.items():
                    if want and want & set(_hebrew_tokens(gq)):
                        group_val = gv
                        break

            row_class = "group_start" if i == 0 else ""
            with tag("tr", klass=row_class):
                if i == 0:
                    with tag("td", rowspan=str(len(vars_list)), klass="text"):
                        text(group_title)
                with tag("td", klass="text"):
                    text(clean_var)
                with tag("td"):
                    text(format_score(self_val))
                with tag("td", klass=staff_class):
                    text(format_score(staff_val))
                with tag("td"):
                    text(format_score(peer_val))
                with tag("td"):
                    text(arrow)
                if include_group_avg:
                    with tag("td"):
                        text(group_val)

    html = html.replace("{TABLE_BODY}", doc.getvalue())
    html = html.replace("{LEGEND}", _build_legend(strings))

    path.parent.mkdir(parents=True, exist_ok=True)
    logo_src = assets_dir / "logo.png"
    if logo_src.exists():
        shutil.copyfile(logo_src, path.parent / "logo.png")

    html_path = path.with_suffix(".html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)

    if generate_pdf:
        html_to_pdf(html_path, path.with_suffix(".pdf"))

    return html_path


def generate_all_reports(
    *,
    ids_path: Path,
    database_path: Path,
    output_dir: Path,
    period: str,
    report_types: list[str],
    assets_dir: Path = ASSETS_DIR,
    generate_pdf: bool = True,
    progress_callback: Optional[Callable[[int, int, int], None]] = None,
    thresholds: ScoringThresholds = DEFAULT_THRESHOLDS,
    var_names_path: Optional[Path] = None,
) -> dict:
    """Generate reports for all students. report_types: 'segel', 'students', or both."""
    with open(assets_dir / "titles.txt", encoding="utf-8-sig") as f:
        titles = json.load(f)
    with open(assets_dir / "vars.txt", encoding="utf-8-sig") as f:
        allvars = json.load(f)
    if var_names_path is not None:
        allvars = questions_for_cards(allvars, load_var_names(var_names_path))
    with open(assets_dir / "strings.txt", encoding="utf-8-sig") as f:
        strings = json.load(f)
    with open(assets_dir / "template.html", encoding="utf-8") as f:
        template_html = f.read()

    name_per_id, all_ids = load_ids(ids_path)
    database = load_database(database_path, period)
    group_avgs = compute_group_staff_averages(
        database, period, allowed_ids=set(all_ids)
    )

    generated: list[Path] = []
    total = len(all_ids) * len(report_types)
    done = 0

    for id_ in all_ids:
        name = repair_mojibake(name_per_id.get(id_, "") or "")
        if any("א" <= c <= "ת" for c in name):
            safe_name = re.sub(r'[\/\\:*?"<>|]', "_", f"{id_}_{name.replace(' ', '_')}")
        else:
            safe_name = str(id_)

        if "segel" in report_types:
            out_path = output_dir / "reports-output-segel" / period / safe_name
            generated.append(
                gen_report(
                    id_,
                    out_path,
                    period=period,
                    include_group_avg=True,
                    template_html=template_html,
                    titles=titles,
                    allvars=allvars,
                    strings=strings,
                    database=database,
                    group_avgs=group_avgs,
                    name_per_id=name_per_id,
                    assets_dir=assets_dir,
                    thresholds=thresholds,
                    generate_pdf=generate_pdf,
                )
            )
            done += 1
            if progress_callback:
                progress_callback(done, total, id_)

        if "students" in report_types:
            out_path = output_dir / "reports-output-students" / period / safe_name
            generated.append(
                gen_report(
                    id_,
                    out_path,
                    period=period,
                    include_group_avg=False,
                    template_html=template_html,
                    titles=titles,
                    allvars=allvars,
                    strings=strings,
                    database=database,
                    group_avgs=group_avgs,
                    name_per_id=name_per_id,
                    assets_dir=assets_dir,
                    thresholds=thresholds,
                    generate_pdf=generate_pdf,
                )
            )
            done += 1
            if progress_callback:
                progress_callback(done, total, id_)

    return {
        "generated_files": generated,
        "student_count": len(all_ids),
        "report_count": len(generated),
        "pdf_count": sum(1 for p in generated if p.with_suffix(".pdf").exists()),
    }
