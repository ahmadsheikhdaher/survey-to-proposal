# -*- coding: utf-8 -*-
"""
مولّد PDF عربي RTL حقيقي بخطوط مضمّنة عبر المتصفح المحلي (Microsoft Edge أو Google Chrome)
بوضع headless ودون أي اتصال بالإنترنت أو مكتبات مدفوعة.
"""

from __future__ import annotations

import html
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Optional, Sequence, Tuple


class PdfExportError(Exception):
    """خطأ واضح عند عدم توفر أداة توليد PDF محلياً أو فشل الطباعة."""


def find_local_browser() -> Optional[str]:
    candidates = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    for path in candidates:
        if os.path.isfile(path):
            return path
    for cmd in ("msedge", "chrome", "google-chrome", "chromium"):
        found = shutil.which(cmd)
        if found:
            return found
    return None


def _build_pdf_html(
    title: str,
    subtitle: str,
    meta_items: Sequence[Tuple[str, str]],
    sections: Sequence[Tuple[str, str]],
    refs_headers: Sequence[str],
    refs_rows: Sequence[Sequence[str]],
    footer_note: str,
) -> str:
    def esc(s: object) -> str:
        return html.escape("" if s is None else str(s)).replace("\n", "<br/>")

    meta_html = "".join(
        f'<div class="meta-row"><strong>{esc(k)}:</strong> {esc(v)}</div>'
        for k, v in meta_items
    )
    sections_html = "".join(
        f'<section class="sec"><h2>{esc(h)}</h2><p>{esc(c or "(غير محدّد)")}</p></section>'
        for h, c in sections
    )

    if refs_rows:
        th_html = "".join(f"<th>{esc(h)}</th>" for h in refs_headers)
        tr_html = "".join(
            "<tr>" + "".join(f"<td>{esc(v)}</td>" for v in r) + "</tr>"
            for r in refs_rows
        )
        refs_html = f"<table><thead><tr>{th_html}</tr></thead><tbody>{tr_html}</tbody></table>"
    else:
        refs_html = '<p class="muted">لم تُختر أدلة رقمية من الملف المرفوع في هذه المسودة.</p>'

    return f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8" />
<style>
  @page {{
    size: A4;
    margin: 16mm 14mm;
  }}
  body {{
    font-family: "Tahoma", "Arial", "Segoe UI", sans-serif;
    color: #1c2733;
    direction: rtl;
    text-align: right;
    line-height: 1.7;
    font-size: 11pt;
    margin: 0;
  }}
  header {{
    border-bottom: 2px solid #1f5f78;
    padding-bottom: 8px;
    margin-bottom: 14px;
  }}
  h1 {{
    margin: 0 0 4px;
    font-size: 18pt;
    color: #1f5f78;
  }}
  .sub {{
    margin: 0;
    color: #5b6b7c;
    font-size: 10pt;
  }}
  .meta-box {{
    background: #f4f7fa;
    border: 1px solid #d9e2ec;
    border-radius: 6px;
    padding: 10px 12px;
    margin-bottom: 14px;
    font-size: 10pt;
  }}
  .meta-row {{
    margin-bottom: 3px;
  }}
  .sec {{
    margin-bottom: 14px;
    page-break-inside: avoid;
  }}
  h2 {{
    margin: 0 0 5px;
    font-size: 12.5pt;
    color: #1f5f78;
  }}
  p {{
    margin: 0;
    white-space: normal;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    margin-top: 8px;
    font-size: 9pt;
    page-break-inside: auto;
  }}
  thead {{
    display: table-header-group;
  }}
  tr {{
    page-break-inside: avoid;
  }}
  th, td {{
    border: 1px solid #cbd5e1;
    padding: 6px 7px;
    text-align: right;
    vertical-align: top;
  }}
  th {{
    background: #1f5f78;
    color: #ffffff;
    font-weight: bold;
  }}
  .muted {{
    color: #5b6b7c;
    font-style: italic;
  }}
  footer {{
    margin-top: 18px;
    padding-top: 8px;
    border-top: 1px solid #cbd5e1;
    font-size: 9pt;
    color: #5b6b7c;
  }}
</style>
</head>
<body>
  <header>
    <h1>{esc(title)}</h1>
    <p class="sub">{esc(subtitle)}</p>
  </header>
  <div class="meta-box">{meta_html}</div>
  {sections_html}
  <section class="sec">
    <h2>مراجع الأدلة المختارة من الملف المرفوع</h2>
    {refs_html}
  </section>
  <footer>{esc(footer_note)}</footer>
</body>
</html>"""


def render_pdf_bytes(
    title: str,
    subtitle: str,
    meta_items: Sequence[Tuple[str, str]],
    sections: Sequence[Tuple[str, str]],
    refs_headers: Sequence[str],
    refs_rows: Sequence[Sequence[str]],
    footer_note: str,
) -> bytes:
    browser_exe = find_local_browser()
    if not browser_exe:
        raise PdfExportError(
            "لم يتم العثور على Microsoft Edge أو Google Chrome محلياً لتوليد PDF عربي بخطوط مضمّنة."
        )

    html_content = _build_pdf_html(
        title, subtitle, meta_items, sections, refs_headers, refs_rows, footer_note
    )

    with tempfile.TemporaryDirectory(prefix="survey_pdf_") as tmpdir:
        tmp_path = Path(tmpdir)
        html_file = tmp_path / "draft.html"
        pdf_file = tmp_path / "draft.pdf"
        html_file.write_text(html_content, encoding="utf-8")
        file_url = html_file.as_uri()

        profile_dir = tmp_path / "browser_profile"
        profile_dir.mkdir(exist_ok=True)

        cmd = [
            browser_exe,
            "--headless=new",
            "--disable-gpu",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-extensions",
            "--disable-background-networking",
            "--disable-sync",
            "--no-pdf-header-footer",
            f"--user-data-dir={profile_dir}",
            f"--print-to-pdf={pdf_file}",
            file_url,
        ]
        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                timeout=30,
                check=False,
            )
        except Exception as exc:
            raise PdfExportError(f"فشل تشغيل محرّك الطباعة المحلي لتوليد PDF: {exc}") from exc

        if not pdf_file.is_file() or pdf_file.stat().st_size < 100:
            err_hint = (proc.stderr or b"").decode("utf-8", errors="ignore")[:240]
            raise PdfExportError(f"لم يُنتَج ملف PDF صالح. {err_hint}".strip())

        data = pdf_file.read_bytes()
        if not data.startswith(b"%PDF-"):
            raise PdfExportError("المخرج الناتج ليس ملف PDF صالحاً.")
        return data
