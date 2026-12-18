"""Build the Hebrew PDF versions of the site's full documents.

Two sources: the EMBEDDED_DOCS object inside the site's HTML file (documents the site
also shows as pages), and Word templates that exist only as files (DOCX_OUTPUTS).
Each document is rendered to the same plain RTL page and printed to PDF with
headless Chrome or Edge.

Usage:
    python build_pdfs.py <site.html> <project root>

Set CHROME_PATH to use a specific browser executable.
"""

import html
import json
import logging
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

log = logging.getLogger("build_pdfs")

# Where each document's PDF goes, relative to the project root (mirrors the Drive folders).
OUTPUTS = {
    "interviewGuide": "01 ארגז כלים/מדריכים/ריאיון עם מטופל פסיכיאטרי.pdf",
    "newPatientOrder": "01 ארגז כלים/מדריכים/קבלת מטופל חדש - סדר הפעולות.pdf",
    "dischargeTemplate": "01 ארגז כלים/תבניות כתיבה/תבנית מכתב שחרור.pdf",
}

# Word templates printed as they are, source path -> PDF path (relative to the project root).
DOCX_OUTPUTS = {
    "01 ארגז כלים/תבניות כתיבה/תבנית קבלה.docx": "01 ארגז כלים/תבניות כתיבה/תבנית קבלה.pdf",
    "01 ארגז כלים/תבניות כתיבה/תבנית מעקב רפואי יומי (SOAP).docx":
        "01 ארגז כלים/תבניות כתיבה/תבנית מעקב רפואי יומי (SOAP).pdf",
}

# The templates still carry Gemini's "confirm the case is fictional" note; the user
# confirmed it on 2026-12-18, so the PDF shows the final wording the note asked for.
FICTIONAL_NOTE_PREFIX = "[להשלים: לאשר שהמקרה בדוי"
FICTIONAL_NOTE_TEXT = "מקרה בדוי לצורכי הדגמה"

BROWSER_CANDIDATES = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]

# A plain, text-first layout on purpose: the PDFs stay the same whatever display
# theme the site uses, so they never need restyling when the site's look changes.
PAGE_TEMPLATE = """<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
<meta charset="UTF-8">
<title>{title}</title>
<style>
  @page {{ size: A4; margin: 20mm 20mm 20mm; }}
  body {{
    margin: 0; direction: rtl; text-align: right; color: #000;
    font-family: Arial, 'Segoe UI', sans-serif; font-size: 12pt; line-height: 1.55;
  }}
  .brand {{ font-size: 9.5pt; color: #444; margin-bottom: 4px; }}
  h1 {{ margin: 0 0 4px; font-size: 18pt; font-weight: 700; }}
  .subtitle {{ margin: 0; font-size: 11.5pt; }}
  .updated {{ margin: 4px 0 0; font-size: 9.5pt; color: #444; }}
  hr {{ border: none; border-top: 1px solid #000; margin: 12px 0 14px; }}
  h2 {{ margin: 16px 0 4px; font-size: 13pt; font-weight: 700; break-after: avoid; }}
  .section {{ break-inside: avoid; }}
  p {{ margin: 0; }}
  p + p {{ margin-top: 6px; }}
  ul, ol {{ margin: 2px 0 0; padding-right: 22px; padding-left: 0; }}
  li {{ margin-bottom: 3px; }}
  .footer {{ margin-top: 22px; padding-top: 6px; border-top: 1px solid #999; font-size: 8.5pt; color: #444; }}
</style>
</head>
<body>
  <div class="brand">אבני דרך בהתמחות - פסיכיאטריה</div>
  <h1>{title}</h1>
  <p class="subtitle">{subtitle}</p>
  <p class="updated">{updated}</p>
  <hr>
  {sections}
  <div class="footer">אבני דרך בהתמחות - PsychPath. הגרסה המעודכנת תמיד באתר.</div>
</body>
</html>
"""


def load_embedded_docs(site_path: Path) -> dict:
    """Return the Hebrew documents from the EMBEDDED_DOCS object in the site file."""
    source = site_path.read_text(encoding="utf-8")
    marker = "const EMBEDDED_DOCS = "
    start = source.find(marker)
    if start < 0:
        raise ValueError(f"EMBEDDED_DOCS not found in {site_path}")
    start += len(marker)
    end = source.find("\n};", start)
    if end < 0:
        raise ValueError(f"End of EMBEDDED_DOCS not found in {site_path}")
    try:
        docs = json.loads(source[start:end + 2])
    except json.JSONDecodeError as err:
        raise ValueError(f"EMBEDDED_DOCS in {site_path} is not valid JSON: {err}") from err
    return docs["he"]


def load_docx_doc(docx_path: Path) -> dict:
    """Read a Word template into the same shape as an EMBEDDED_DOCS entry.

    Title style = title, first plain paragraph = subtitle, Heading5 = "updated" line,
    Heading1 = a new section; plain paragraphs and list items fill the current section.
    """
    try:
        with zipfile.ZipFile(docx_path) as archive:
            xml = archive.read("word/document.xml").decode("utf-8")
    except (OSError, KeyError, zipfile.BadZipFile) as err:
        raise ValueError(f"Cannot read {docx_path} as a Word file: {err}") from err

    doc = {"title": "", "subtitle": "", "updated": "", "sections": []}
    intro = []
    for para in re.findall(r"<w:p[ >].*?</w:p>", xml, re.S):
        text = html.unescape("".join(re.findall(r"<w:t[^>]*>([^<]*)</w:t>", para))).strip()
        if not text:
            continue
        style_match = re.search(r'<w:pStyle w:val="([^"]+)"', para)
        style = style_match.group(1) if style_match else ""
        if text.startswith(FICTIONAL_NOTE_PREFIX):
            text = FICTIONAL_NOTE_TEXT
        if style == "Title":
            doc["title"] = text
        elif style == "Heading5":
            doc["updated"] = text
        elif style == "Heading1":
            doc["sections"].append({"heading": text, "paragraphs": [], "bullets": []})
        elif not doc["sections"]:
            intro.append(text)
        elif "<w:numPr>" in para:
            doc["sections"][-1]["bullets"].append(text)
        else:
            doc["sections"][-1]["paragraphs"].append(text)

    if not doc["title"] or not doc["sections"]:
        raise ValueError(f"{docx_path} has no Title or no Heading1 sections")
    doc["subtitle"] = intro[0].removeprefix("למה זה:").strip() if intro else ""
    # Any further intro lines (such as the fictional-case note) lead the first section.
    doc["sections"][0]["paragraphs"][:0] = intro[1:]
    return doc


def render_section(section: dict) -> str:
    parts = [f"<h2>{html.escape(section['heading'])}</h2>"]
    if section.get("text"):
        parts.append(f"<p>{html.escape(section['text'])}</p>")
    for paragraph in section.get("paragraphs", []):
        parts.append(f"<p>{html.escape(paragraph)}</p>")
    if section.get("bullets"):
        items = "".join(f"<li>{html.escape(b)}</li>" for b in section["bullets"])
        parts.append(f"<ul>{items}</ul>")
    if section.get("ordered"):
        items = "".join(f"<li>{html.escape(s)}</li>" for s in section["ordered"])
        parts.append(f"<ol>{items}</ol>")
    return f'<div class="section">{"".join(parts)}</div>'


def render_page(doc: dict) -> str:
    return PAGE_TEMPLATE.format(
        title=html.escape(doc["title"]),
        subtitle=html.escape(doc["subtitle"]),
        updated=html.escape(doc["updated"]),
        sections="\n  ".join(render_section(s) for s in doc["sections"]),
    )


def find_browser() -> str:
    configured = os.environ.get("CHROME_PATH")
    if configured:
        if not Path(configured).is_file():
            raise FileNotFoundError(f"CHROME_PATH points to a missing file: {configured}")
        return configured
    for candidate in BROWSER_CANDIDATES:
        if Path(candidate).is_file():
            return candidate
    raise FileNotFoundError("No Chrome or Edge found; set CHROME_PATH to the browser executable.")


def print_to_pdf(browser: str, html_file: Path, pdf_file: Path, profile_dir: Path) -> None:
    # A private profile keeps headless runs out of the user's real browser profile.
    command = [
        browser, "--headless=new", "--disable-gpu", "--no-first-run",
        f"--user-data-dir={profile_dir}", "--no-pdf-header-footer",
        "--virtual-time-budget=8000", f"--print-to-pdf={pdf_file}", html_file.as_uri(),
    ]
    result = subprocess.run(command, capture_output=True, text=True, timeout=120)
    if result.returncode != 0 or not pdf_file.is_file():
        raise RuntimeError(f"Printing {html_file.name} failed (exit {result.returncode}): {result.stderr.strip()}")


def main() -> int:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    if len(sys.argv) != 3:
        log.error("Usage: python build_pdfs.py <site.html> <project root>")
        return 2
    site_path, project_root = Path(sys.argv[1]), Path(sys.argv[2])

    docs = load_embedded_docs(site_path)
    browser = find_browser()
    work_dir = Path(tempfile.mkdtemp(prefix="build_pdfs_", dir=project_root / ".tmp"))
    try:
        jobs = []
        for key, relative_out in OUTPUTS.items():
            if key not in docs:
                raise KeyError(f"Document '{key}' is missing from EMBEDDED_DOCS")
            jobs.append((docs[key], relative_out))
        for relative_src, relative_out in DOCX_OUTPUTS.items():
            jobs.append((load_docx_doc(project_root / relative_src), relative_out))

        for index, (doc, relative_out) in enumerate(jobs):
            html_file = work_dir / f"doc{index}.html"
            html_file.write_text(render_page(doc), encoding="utf-8")
            pdf_file = project_root / relative_out
            pdf_file.parent.mkdir(parents=True, exist_ok=True)
            print_to_pdf(browser, html_file, pdf_file, work_dir / "profile")
            log.info("Wrote %s (%d KB)", relative_out, pdf_file.stat().st_size // 1024)
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
