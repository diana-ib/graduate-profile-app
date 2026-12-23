# -*- coding: utf-8 -*-
"""File naming map: Hebrew source names ↔ internal English names ↔ outputs."""

from __future__ import annotations

from pathlib import Path

# What the user uploads (Excel) → internal names the app uses
HEBREW_TO_INTERNAL = {
    "הערכה עצמית.xlsx": "atzmit.xlsx",
    "הערכת סגל.xlsx": "segel.xlsx",
    "הערכת עמיתים.xlsx": "amitim.xlsx",
    "ids.xlsx": "ids.xlsx",
    "var_names.xlsx": "var_names.xlsx",
    "database.xlsx": "database.xlsx",
    "logo.png": "logo.png",
    "ריכוז תחילת שנה.xlsx": "start_rikuz.xlsx",
}

# Accept English Excel/CSV names
INTERNAL_ALIASES = {
    "atzmit.xlsx": "atzmit.xlsx",
    "atzmit.csv": "atzmit.xlsx",
    "segel.xlsx": "segel.xlsx",
    "segel.csv": "segel.xlsx",
    "amitim.xlsx": "amitim.xlsx",
    "amitim.csv": "amitim.xlsx",
    "ids.xlsx": "ids.xlsx",
    "ids.csv": "ids.xlsx",
    "var_names.xlsx": "var_names.xlsx",
    "var_names.csv": "var_names.xlsx",
    "var_nams.xlsx": "var_names.xlsx",
    "var_nams.csv": "var_names.xlsx",
    "varnames.xlsx": "var_names.xlsx",
    "database.xlsx": "database.xlsx",
    "database.csv": "database.xlsx",
    "start_rikuz.xlsx": "start_rikuz.xlsx",
    "logo.png": "logo.png",
}

# Display order for INPUT (what the user provides) — Excel only, no logo
INPUT_DISPLAY_ORDER = [
    ("ids.xlsx", "רשימת חניכים", "ids.xlsx", True),
    ("var_names.xlsx", "שמות שאלות", "var_names.xlsx", True),
    ("atzmit.xlsx", "הערכה עצמית", "הערכה עצמית.xlsx", True),
    ("segel.xlsx", "הערכת סגל", "הערכת סגל.xlsx", True),
    ("amitim.xlsx", "הערכת עמיתים", "הערכת עמיתים.xlsx", False),
]

# Long explanations shown in the UI input panel
INPUT_FILE_HELP = {
    "ids.xlsx": (
        "קובץ Excel או CSV עם רשימת כל החניכות בתוכנית. "
        "חייב לכלול שם פרטי, שם משפחה ומספר תעודת זהות (8–9 ספרות). "
        "משמש לשם בראש הכרטיס ולרשימת מי מקבל דוח. "
        "רק מי שמופיע כאן מקבל כרטיס ונכנס לריכוז ולממוצע הקבוצה. "
        "חניכות שיצאו מהתוכנית — מוחקים אותן מכאן, גם אם הן עדיין בקבצי נמלה."
    ),
    "var_names.xlsx": (
        "קובץ Excel או CSV עם שמות השאלות, עמודה אחת, לפי הסדר בשאלון. "
        "כל שורה היא שאלה אחת, בדרך כלל בעברית ובערבית יחד "
        "(למשל: الرغبة في القيادة والتأثير - רצון להוביל ולהשפיע). "
        "הסדר חייב להתאים לסדר התשובות ב־הערכה עצמית, אחרת הציונים ייכנסו לשורות הלא נכונות."
    ),
    "atzmit.xlsx": (
        "ייצוא שאלון ההערכה העצמית (Excel או CSV מהמערכת / Nemala). "
        "כל שורה היא חניכה שענתה על עצמה. "
        "תעודת הזהות נמצאת בעמודת «מזהה משיב», והציונים בעמודות השאלות (סולם 1–10). "
        "כל ציון נכנס כמו שהוא לכרטיס — אין ממוצע, כי זו תשובה אחת לכל שאלה."
    ),
    "segel.xlsx": (
        "ייצוא שאלון הערכת הסגל (Excel או CSV). "
        "השורות הן אנשי הסגל שהעריכו, והעמודות הן החניכות × השאלות "
        "(בכותרת העמודה מופיעים שם החניכה ות.ז.). "
        "לכל חניכה ולכל שאלה מחושב ממוצע כל מעריכי הסגל. "
        "תשובות ריקות ו־0 לא נכנסות לממוצע. התוצאה מעוגלת לספרה אחת אחרי הנקודה."
    ),
    "amitim.xlsx": (
        "רשות — אפשר להפיק כרטיסים בלי הקובץ הזה, ואז עמודת העמיתים תישאר ריקה. "
        "ייצוא שאלון הערכת העמיתים (Excel או CSV) — אותו מבנה כמו קובץ הסגל "
        "(שורות = חניכות שהעריכו, עמודות = חניכות מוערכות × שאלות). "
        "לכל חניכה ולכל שאלה מחושב ממוצע החברות שדירגו אותה. "
        "אם חניכה דירגה את עצמה בשאלון הזה, הציון שלה לא נכנס לממוצע. "
        "בשאלון עמיתים אין תמיד את כל השאלות — שם התא בכרטיס יישאר ריק."
    ),
}

# Display order for OUTPUT (what the app returns — different from input!)
OUTPUT_DISPLAY_ORDER = [
    (
        "01_input",
        "עותק של הקבצים שהעלית, בשמות המקוריים בעברית. לשמירה ולארכיון — לא הקבצים שעובדו.",
    ),
    (
        "02_data/database.xlsx",
        "מאגר ציונים מאוחד שנוצר מהשאלונים. כל שורה: ת.ז., מועד, סוג (עצמית/סגל/עמיתים), שאלה, ציון.",
    ),
    (
        "02_data/table.xlsx",
        "טבלת סיכום של ציוני הסגל: כל חניכה בשורה, כל שאלה בעמודה. נוח לבדיקה מהירה.",
    ),
    (
        "02_data/segel-scores.xlsx",
        "פירוט מי מצוות הסגל נתן איזה ציון לכל חניכה, לפני הממוצע שמופיע בכרטיס.",
    ),
    (
        "02_data/ריכוז_ציונים.xlsx",
        "ריכוז ציוני סגל לפי שאלה + ציונים מסכמים לפי משקלות קבועים (מנהיגות, ערכים, זהות, מיומנויות, עוצמות, פוטנציאל).",
    ),
    (
        "05_end_year/רשימת משתתפים.xlsx",
        "סוף שנה: רשימת משתתפים מתוך נמלה / ids.",
    ),
    (
        "05_end_year/רשימת אנשי צוות.xlsx",
        "סוף שנה: רשימת אנשי הסגל (משיבים) מתוך קובץ נמלה.",
    ),
    (
        "05_end_year/בדיקת_שמות_נמלה.xlsx",
        "סוף שנה: שגיאות/אזהרות אם שם בנמלה שונה מ־ids או משתנה בין שאלות.",
    ),
    (
        "05_end_year/יצוא_נתונים_מקורי/",
        "סוף שנה: עותק של קבצי נמלה המקוריים שהועלו.",
    ),
    (
        "03_reports-segel",
        "כרטיס לכל חניכה לצוות: עצמית, סגל, עמיתים, חץ השוואה, וממוצע הקבוצה (ממוצע הסגל על אותה שאלה).",
    ),
    (
        "04_reports-students",
        "כרטיס לכל חניכה לחלוקה לחניכות — אותם ציונים בלי עמודת ממוצע הקבוצה.",
    ),
]


def resolve_upload_name(filename: str) -> str | None:
    """Map uploaded filename (Excel or CSV, Hebrew or English) to internal Excel name."""
    name = filename.strip()
    if name in HEBREW_TO_INTERNAL:
        return HEBREW_TO_INTERNAL[name]
    path = Path(name)
    if path.suffix.lower() == ".csv":
        as_xlsx = path.with_suffix(".xlsx").name
        if as_xlsx in HEBREW_TO_INTERNAL:
            return HEBREW_TO_INTERNAL[as_xlsx]
    low = name.lower()
    if low in INTERNAL_ALIASES:
        return INTERNAL_ALIASES[low]
    stem = path.stem.lower().replace(" ", "_").replace("-", "_")
    if name.lower().endswith((".xlsx", ".xls", ".csv")):
        if "var" in stem:
            return "var_names.xlsx"
        if stem in ("ids", "id"):
            return "ids.xlsx"
        if "database" in stem or "מאגר" in name:
            return "database.xlsx"
        if "עצמית" in name:
            return "atzmit.xlsx"
        if "עמיתים" in name:
            return "amitim.xlsx"
        if "סגל" in name:
            return "segel.xlsx"
        if "ריכוז" in name and ("תחילת" in name or "start" in stem):
            return "start_rikuz.xlsx"
    if name.lower().endswith(".png") and "logo" in name.lower():
        return "logo.png"
    return None


def internal_to_hebrew(internal: str) -> str:
    for heb, eng in HEBREW_TO_INTERNAL.items():
        if eng == internal:
            return heb
    return internal
