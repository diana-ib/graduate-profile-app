# -*- coding: utf-8 -*-
"""HTML → PDF for report cards.

Engines, in order of preference:
  * wkhtmltopdf (via pdfkit) — used on Windows where it is installed locally.
  * WeasyPrint — used on Linux servers such as Streamlit Community Cloud, where
    wkhtmltopdf is no longer packaged. Needs Pango (see packages.txt).
"""

from __future__ import annotations

from functools import lru_cache
from pathlib import Path
from typing import Optional

from app.config import find_wkhtmltopdf, get_pdfkit_config

# The card template sizes <body> for wkhtmltopdf's smart shrinking. WeasyPrint lays
# out at true size, so fit the same content onto an A4 page instead.
_WEASY_PAGE_CSS = """
@page { size: A4; margin: 1.2cm 1.5cm; }
html, body { width: auto !important; height: auto !important; margin: 0 !important; }
body { font-family: "DejaVu Sans", sans-serif; }
img.logo { height: 3.2cm; }
div { margin-top: 0.4cm; margin-bottom: 0.4cm; }
div.top { display: flex; justify-content: space-between; align-items: flex-start; }
p.date { float: none; margin: 0; }
table.t { page-break-inside: auto; table-layout: fixed; }
table.t thead th:nth-child(1) { width: 17%; }
table.t thead th:nth-child(2) { width: 33%; }
table.t thead th:nth-child(n+3) { width: 10%; }
table.t tr { page-break-inside: avoid; }
table.t tbody td { font-size: 12px; }
table.t thead th { font-size: 11px; }
"""


@lru_cache(maxsize=1)
def _weasyprint():
    try:
        import weasyprint  # noqa: F401  (import fails without Pango)

        return weasyprint
    except Exception:
        return None


def pdf_engine() -> Optional[str]:
    """Name of the engine that will be used, or None if PDFs can't be made here."""
    if find_wkhtmltopdf() is not None:
        return "wkhtmltopdf"
    if _weasyprint() is not None:
        return "WeasyPrint"
    return None


def html_to_pdf(html_path: Path, pdf_path: Path) -> None:
    engine = pdf_engine()
    if engine == "wkhtmltopdf":
        import pdfkit

        try:
            pdfkit.from_file(
                str(html_path),
                str(pdf_path),
                configuration=get_pdfkit_config(),
                options={"enable-local-file-access": "", "encoding": "UTF-8", "quiet": ""},
            )
        except OSError:
            # wkhtmltopdf exits non-zero on harmless warnings; fail only if nothing was written.
            if not (pdf_path.exists() and pdf_path.stat().st_size > 0):
                raise
    elif engine == "WeasyPrint":
        wp = _weasyprint()
        wp.HTML(filename=str(html_path), base_url=str(html_path.parent)).write_pdf(
            str(pdf_path), stylesheets=[wp.CSS(string=_WEASY_PAGE_CSS)]
        )
