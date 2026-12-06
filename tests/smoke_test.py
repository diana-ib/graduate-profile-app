# -*- coding: utf-8 -*-
"""Smoke test: generate reports from golden-sample database.csv."""

import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from app.report_generator import generate_all_reports
from app.validator import validate_database

GOLDEN = ROOT.parent / "פרופיל הבוגר" / "ראידאת קוד"
WS = ROOT / "workspace" / "smoke_test"


def main():
    WS.mkdir(parents=True, exist_ok=True)
    (WS / "uploads").mkdir(exist_ok=True)
    (WS / "data").mkdir(exist_ok=True)
    (WS / "output").mkdir(exist_ok=True)

    import shutil

    shutil.copy(GOLDEN / "ids.csv", WS / "uploads" / "ids.csv")
    shutil.copy(GOLDEN / "database.csv", WS / "data" / "database.csv")

    val = validate_database(
        WS / "data" / "database.csv",
        WS / "uploads" / "ids.csv",
        ROOT / "assets" / "report-card" / "vars.txt",
        "START_OF_YEAR",
    )
    assert not val["blocking"], val["issues"]

    result = generate_all_reports(
        ids_path=WS / "uploads" / "ids.csv",
        database_path=WS / "data" / "database.csv",
        output_dir=WS / "output",
        period="START_OF_YEAR",
        report_types=["segel", "students"],
        generate_pdf=False,
    )
    assert result["student_count"] == 33
    assert result["report_count"] == 66

    # Golden-card content checks. The sample student's ID is kept out of the repo:
    #   $env:SMOKE_SAMPLE_ID = "<ת.ז.>"; python tests\smoke_test.py
    sample_id = os.environ.get("SMOKE_SAMPLE_ID")
    if sample_id:
        sample = WS / "output" / "reports-output-segel" / "START_OF_YEAR"
        html_files = list(sample.glob(f"{sample_id}*.html"))
        assert html_files, f"Missing sample report for {sample_id}"
        content = html_files[0].read_text(encoding="utf-8")
        assert 'class="red">3</td>' in content
        assert "▲" in content
        assert "3.5</td>" in content
    else:
        print("SMOKE_SAMPLE_ID not set — skipped golden-card content checks")
    print("Smoke test passed:", result["report_count"], "reports")


if __name__ == "__main__":
    main()
