# Graduate Profile Report Generator

Streamlit application that runs the full Flow 1 pipeline:

1. Upload survey Excel files and student roster
2. Build unified evaluation database
3. Validate data quality
4. Generate HTML/PDF report cards (staff + student versions)

## Quick start

```bash
cd c:\cursor\software\graduate-profile-app
pip install -r requirements.txt
streamlit run streamlit_app.py
```

## External dependency

PDF generation requires [wkhtmltopdf](https://wkhtmltopdf.org/) installed on Windows:

```
C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe
```

HTML reports work without it.

## Project structure

```
graduate-profile-app/
├── streamlit_app.py      # UI entry point
├── input/                # ALL upload files go here
├── app/                  # Python modules
├── assets/report-card/   # HTML template + config JSON/txt
└── workspace/            # Per-session uploads and outputs (gitignored)
```

## Input folder (`input/`)

Put all files in **`graduate-profile-app/input/`**, then click **טען מתיקיית input** in the app.

| File | Required | Notes |
|------|----------|-------|
| `ids.xlsx` | Yes | Student roster |
| `var_names.xlsx` | Yes | Question names |
| `atzmit.xlsx` | For build | Self evaluation (הערכה עצמית) |
| `segel.xlsx` | For build | Staff evaluation (הערכת סגל) |
| `amitim.xlsx` | Optional | Peer evaluation |
| `database.xlsx` | Optional | Pre-built DB — skip Step 2 |
| `logo.png` | Optional | Report logo |

**Already in `input/`:** `ids.xlsx`, `var_names.xlsx`, `database.xlsx` (raidadat sample)

Add Excel exports as `atzmit.xlsx`, `segel.xlsx`, `amitim.xlsx` when you have them.

## Smoke test (report generation only)

If you have an existing `database.xlsx` and `ids.xlsx` from a prior run, copy them to `workspace/<run_id>/data/` and `uploads/` respectively, then use steps 3–4.

Golden-sample reference outputs: `פרופיל הבוגר/ראידאת קוד/`
