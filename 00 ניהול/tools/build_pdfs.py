"""Build the Hebrew PDF versions of the site's full documents.

Three sources: the EMBEDDED_DOCS object inside the site's HTML file (documents the site
also shows as pages), Word templates that exist only as files (DOCX_OUTPUTS), and the
site's milestones, printed together as one handout (MILESTONES_OUTPUT). Each document
is rendered to the same plain RTL page and printed to PDF with headless Chrome or Edge.

Usage:
    python build_pdfs.py <site.html> <project root>

Set CHROME_PATH to use a specific browser executable.
"""

import base64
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
from datetime import date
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

# The whole site in one document, for printing and handing out: milestones, toolbox,
# contacts, and every document in full as an appendix. It is rebuilt with the other
# PDFs, so any change to the site or to a document reaches it on the next build.
HANDOUT_OUTPUT = "01 ארגז כלים/אבני דרך בהתמחות - גרסה להדפסה.pdf"
# The toolbox item that links to the handout itself; the handout does not list it.
HANDOUT_RESOURCE_KEY = "printHandout"

# Which toolbox item each Word template is, so the handout can print it as an appendix.
DOCX_RESOURCE_KEYS = {
    "01 ארגז כלים/תבניות כתיבה/תבנית קבלה.docx": "admissionTemplate",
    "01 ארגז כלים/תבניות כתיבה/תבנית מעקב רפואי יומי (SOAP).docx": "soapTemplate",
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

# The hospital's letterhead (logo, name, affiliation) repeats on every page,
# like Mazor's own documents. The layout stays the same whatever display theme the site
# uses, so the PDFs never need restyling when the site's look changes.
# From the hospital's official Facebook page (profile picture, 700 x 700), the
# sharpest copy found; the one on its gov.il page is only 120 x 120.
LOGO_PATH = Path(__file__).parent / "assets" / "mazor-logo.jpg"
SITE_URL = "psychpath-il-mazor.github.io"

PAGE_STYLE = """
  @page {{
    size: A4; margin: 10mm 20mm 24mm;
    @top-left {{
      content: "עמוד " counter(page) " מתוך " counter(pages);
      font-family: David, 'Times New Roman', serif; font-size: 10pt; direction: rtl;
    }}
    @bottom-center {{
      content: "הגרסה המעודכנת תמיד באתר: """ + SITE_URL + """";
      white-space: pre; text-align: center; vertical-align: top; direction: rtl;
      border-top: 1.5px solid #000; padding-top: 2mm; margin-top: 4mm;
      font-family: David, 'Times New Roman', serif; font-size: 9.5pt; line-height: 1.5;
    }}
  }}
  body {{
    margin: 0; direction: rtl; text-align: justify; color: #000;
    font-family: David, 'Times New Roman', serif; font-size: 12.5pt; line-height: 1.6;
  }}
  /* The page is one table whose header row holds the letterhead: Chrome repeats a
     table's header on every printed page. */
  table.layout {{ width: 100%; border-collapse: collapse; }}
  table.layout > thead > tr > td, table.layout > tbody > tr > td {{ padding: 0; border: none; }}
  .letterhead {{ padding-bottom: 4mm; }}
  .letterhead-inner {{ display: flex; align-items: center; gap: 4mm; }}
  .letterhead img {{ height: 22mm; width: auto; }}
  .letterhead .names {{ line-height: 1.25; }}
  .letterhead .he-name {{ font-size: 15pt; font-weight: 700; }}
  .letterhead .en-name {{ font-size: 11pt; direction: ltr; text-align: right; font-family: 'Times New Roman', serif; }}
  .letterhead .affiliation {{ margin-top: 2mm; font-size: 9pt; text-align: center; line-height: 1.3; }}
  .letterhead .affiliation .en {{ direction: ltr; font-family: 'Times New Roman', serif; }}
  .letterhead .office {{ margin: 3mm 0 0; text-align: center; font-size: 13pt; font-weight: 700; text-decoration: underline; }}
  .updated {{ margin: 0 0 10px; font-size: 11pt; text-align: right; }}
  h1 {{ margin: 4px 0 2px; text-align: center; font-size: 15pt; font-weight: 700; text-decoration: underline; }}
  .subtitle {{ margin: 0 0 12px; text-align: center; font-size: 12pt; }}
  h2 {{ margin: 16px 0 4px; font-size: 13pt; font-weight: 700; text-decoration: underline; break-after: avoid; }}
  h3 {{ margin: 10px 0 2px; font-size: 12.5pt; font-weight: 700; text-decoration: underline; break-after: avoid; }}
  .section > h2::after, h3::after {{ content: ":"; }}
  .section {{ break-inside: avoid; }}
  p {{ margin: 0; }}
  p + p {{ margin-top: 6px; }}
  ul, ol {{ margin: 2px 0 0; padding-right: 24px; padding-left: 0; }}
  li {{ margin-bottom: 4px; }}
  /* Numbered steps get a tick box at the start of the line, as on Mazor's checklists. */
  ol.checklist {{ list-style: none; counter-reset: step; padding-right: 0; }}
  ol.checklist > li {{
    counter-increment: step; position: relative; padding-right: 15mm; min-height: 8mm; margin-bottom: 6px;
  }}
  ol.checklist > li::before {{
    content: ""; position: absolute; right: 0; top: 1mm; width: 7mm; height: 5mm; border: 1.2px solid #000;
  }}
  ol.checklist > li::after {{
    content: counter(step) "."; position: absolute; right: 9mm; top: 0;
  }}
"""

LETTERHEAD_OPEN = """
  <table class="layout"><thead><tr><td>
  <div class="letterhead">
    <div class="letterhead-inner">
      {logo}
      <div class="names">
        <div class="he-name">מזור - המרכז הרפואי לבריאות הנפש</div>
        <div class="en-name">Mazor Mental Health Center</div>
      </div>
    </div>
    <div class="affiliation">
      <div>מסונף לפקולטה לרפואה ע"ש רות וברוך רפפורט, טכניון - חיפה</div>
      <div class="en">Affiliated to the Ruth &amp; Bruce Rappaport Faculty of Medicine, Technion - Haifa</div>
    </div>
    <p class="office">{office}</p>
  </div>
  </td></tr></thead><tbody><tr><td>"""

SITE_NAME = "אבני דרך בהתמחות - פסיכיאטריה"

LETTERHEAD_CLOSE = """
  </td></tr></tbody></table>"""

PAGE_TEMPLATE = """<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
<meta charset="UTF-8">
<title>{title}</title>
<style>""" + PAGE_STYLE + """</style>
</head>
<body>""" + LETTERHEAD_OPEN + """
  <p class="updated">{updated}</p>
  <h1>{title}</h1>
  <p class="subtitle">{subtitle}</p>
  {sections}""" + LETTERHEAD_CLOSE + """
</body>
</html>
"""


# The handout adds part headings, a contents list and tables to the shared style.
HANDOUT_TEMPLATE = """<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
<meta charset="UTF-8">
<title>{title}</title>
<style>""" + PAGE_STYLE + """
  .intro {{ margin: 10px 0 0; }}
  /* Only the handout separates the letterhead from the page with a rule. */
  .letterhead {{ padding-bottom: 3mm; margin-bottom: 5mm; border-bottom: 1.5px solid #000; }}
  table.contents {{ width: 100%; border-collapse: collapse; margin: 6px 0 0; font-size: 12pt; }}
  table.contents td {{ border: none; border-bottom: 1px dotted #888; padding: 2px 0; }}
  table.contents td.toc-title {{ text-align: right; }}
  table.contents tr.toc-sub td.toc-title {{ padding-right: 8mm; }}
  table.contents td.toc-page {{ width: 12mm; text-align: left; }}
  /* Markers let the build find which page each heading lands on; they are invisible
     and only present in the measuring pass. */
  .toc-marker {{ font-size: 1px; color: #fff; }}
  /* Each topic is its own table, so it starts on a new page and its letterhead names
     the topic on every page it spans, in a plain, quiet font. */
  table.layout + table.layout {{ break-before: page; }}
  .letterhead .office.running {{ font-weight: 400; text-decoration: none; font-size: 11pt; color: #333; }}
  h2.part-title {{ margin: 0 0 4px; font-size: 17pt; }}
  .part-sub {{ margin: 0 0 6px; font-size: 10.5pt; color: #444; }}
  h2.part-title + .milestone {{ margin-top: 12px; }}
  .appendix h2.appendix-title {{ margin: 0 0 2px; font-size: 15pt; padding-bottom: 3px; border-bottom: 1px solid #000; }}
  .appendix h2 {{ font-size: 12pt; }}
  .resource {{ margin-bottom: 6px; break-inside: avoid; }}
  .resource-note {{ font-size: 9.5pt; color: #444; }}
  .milestone h2.milestone-title {{
    margin: 0 0 2px; font-size: 15pt; padding-bottom: 3px; border-bottom: 1px solid #000;
  }}
  .milestone-meta {{ margin: 0 0 4px; font-size: 9.5pt; color: #444; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 6px; font-size: 10pt; }}
  th, td {{ border: 1px solid #000; padding: 3px 5px; text-align: right; vertical-align: top; }}
  th {{ font-weight: 700; }}
  tr {{ break-inside: avoid; }}
</style>
</head>
<body>
  {sections}
</body>
</html>
"""

# Script run in headless Chrome to turn the site's TRANSLATIONS literal (JavaScript,
# not JSON) into JSON, so Python never has to parse JavaScript itself.
DATA_DUMP_TEMPLATE = """<!DOCTYPE html>
<html><head><meta charset="UTF-8"></head><body><pre id="out"></pre>
<script>
{translations}
document.getElementById("out").textContent = JSON.stringify(TRANSLATIONS.he);
</script></body></html>
"""


def is_placeholder(value: str) -> bool:
    """Same rule as the site: empty, "בקרוב", or a "[להשלים" note is not real content."""
    text = (value or "").strip()
    return not text or text.startswith("בקרוב") or text.startswith("[להשלים")


COMING_SOON = "בקרוב"


def printable(value: str) -> str:
    """Text as it goes on paper: nothing that is still "coming soon" is printed.

    An item that only announces future content ("X - בקרוב.") is dropped whole, and a
    "coming soon" aside in brackets is cut out of the sentence around it.
    """
    if is_placeholder(value):
        return ""
    value = re.sub(rf"\s*\([^()]*{COMING_SOON}[^()]*\)", "", value).strip()
    return "" if f"- {COMING_SOON}" in value else value


def load_links(source: str) -> dict:
    """Return the LINKS object (simple "key: \"value\"" lines) from the site's source."""
    start = source.find("const LINKS = {")
    end = source.find("\n };", start)
    if start < 0 or end < 0:
        raise ValueError("LINKS not found in the site file")
    return dict(re.findall(r'^\s*(\w+):\s*"((?:[^"\\]|\\.)*)"', source[start:end], re.M))


def extract_translations_script(source: str) -> str:
    """Return the `const TRANSLATIONS = {...};` statement from the site's source."""
    start = source.find("const TRANSLATIONS = ")
    if start < 0:
        raise ValueError("TRANSLATIONS not found in the site file")
    end = source.find("const EMBEDDED_DOCS = ", start)
    if end < 0:
        raise ValueError("EMBEDDED_DOCS (which follows TRANSLATIONS) not found in the site file")
    return source[start:end].rstrip()


def site_version(source: str) -> str:
    match = re.search(r"<title>[^<]*\(v([0-9.]+)\)</title>", source)
    if not match:
        raise ValueError("Site version not found in the <title> element")
    return match.group(1)


def load_site_data(source: str, browser: str, work_dir: Path) -> dict:
    """Return TRANSLATIONS.he from the site, evaluated by headless Chrome."""
    dump_file = work_dir / "site_data.html"
    dump_file.write_text(
        DATA_DUMP_TEMPLATE.format(translations=extract_translations_script(source)), encoding="utf-8")
    command = [
        browser, "--headless=new", "--disable-gpu", "--no-first-run",
        f"--user-data-dir={work_dir / 'profile'}", "--dump-dom", dump_file.as_uri(),
    ]
    result = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", timeout=120)
    match = re.search(r'<pre id="out">(.*?)</pre>', result.stdout, re.S)
    if result.returncode != 0 or not match or not match.group(1):
        raise RuntimeError(f"Reading the site data failed (exit {result.returncode}): {result.stderr.strip()}")
    return json.loads(html.unescape(match.group(1)))


def ready_resources(data: dict, links: dict, appendix_keys) -> set:
    """Toolbox items that exist on paper or on the site; "coming soon" ones stay out of the handout."""
    return {key for key, item in data["resources"].items()
            if key in appendix_keys
            or links.get(item.get("linkKey", ""), "").startswith("http")
            or item.get("internalRoute") == "contacts"}


def render_milestone(m: dict, data: dict, marker: str = "", ready: set | None = None) -> str:
    ui, total = data["ui"], len(data["milestones"])
    esc = html.escape
    parts = [
        f'<h2 class="milestone-title">{esc(str(m["id"]))}. {esc(m["title"])}{marker}</h2>',
        f'<p class="milestone-meta">{esc(ui["milestoneOf"].replace("{id}", str(m["id"])).replace("{total}", str(total)))}'
        f' • {esc(m.get("timeTag", ""))}</p>',
    ]

    def block(label: str, body: str) -> None:
        if body:
            parts.append(f'<div class="section"><h3>{esc(label)}</h3>{body}</div>')

    def text(value: str) -> str:
        value = printable(value)
        return f"<p>{esc(value)}</p>" if value else ""

    def items(values: list, tag: str) -> str:
        real = [p for p in (printable(v) for v in values or []) if p]
        css = ' class="checklist"' if tag == "ol" else ""
        return f"<{tag}{css}>{''.join(f'<li>{esc(v)}</li>' for v in real)}</{tag}>" if real else ""

    block(ui["secSummary"], text(m.get("summary", "")))
    block(ui["secPrereq"], text(m.get("prerequisites", "")))
    what = text(m.get("stepsIntro", "")) + items(m.get("steps"), "ol")
    if m.get("table"):
        head = "".join(f"<th>{esc(h)}</th>" for h in m["table"]["headers"])
        rows = "".join("<tr>" + "".join(f"<td>{esc(c)}</td>" for c in row) + "</tr>" for row in m["table"]["rows"])
        what += f"<table><thead><tr>{head}</tr></thead><tbody>{rows}</tbody></table>"
    # The table can be long, so this block may split across pages.
    if what:
        parts.append(f"<h3>{esc(ui['secWhatToDo'])}</h3>{what}")
    block(ui["secDeadlines"], text(m.get("deadlines", "")))
    block(ui["secContact"], text(m.get("contactRole", "")))
    tool_titles = [data["resources"][k]["title"] for k in m.get("tools", [])
                   if k in data["resources"] and (ready is None or k in ready)]
    block(ui["secTools"], items(tool_titles, "ul"))
    block(ui["secTips"], items(m.get("tips"), "ul"))
    return f'<div class="milestone">{"".join(parts)}</div>'


def render_toolbox(data: dict, links: dict, appendix_titles: dict) -> str:
    """Every toolbox item with its description; links become a plain note on paper."""
    esc = html.escape
    ready = ready_resources(data, links, appendix_titles)
    parts = []
    for category in data["toolboxCategories"]:
        rows = []
        for key in category["items"]:
            item = data["resources"].get(key)
            if not item or key == HANDOUT_RESOURCE_KEY or key not in ready:
                continue
            if key in appendix_titles:
                note = f"מופיע במלואו בנספח: {appendix_titles[key]}."
            elif item.get("internalRoute") == "contacts":
                note = "ראו בפרק אנשי קשר."
            else:
                note = "קישור חיצוני, זמין באתר (ארגז כלים)."
            rows.append(f'<div class="resource"><p><strong>{esc(item["title"])}</strong> - {esc(item["why"])}</p>'
                        f'<p class="resource-note">{esc(note)}</p></div>')
        if rows:
            parts.append(f'<h3>{esc(category["title"])}</h3>{"".join(rows)}')
    return "".join(parts)


def render_contacts(data: dict) -> str:
    esc, ui = html.escape, data["ui"]
    head = "".join(f"<th>{esc(ui[k])}</th>" for k in ("colRole", "colName", "colWhen"))
    rows = "".join(
        f"<tr><td>{esc(c['role'])}</td><td>{esc(printable(c['name']))}</td><td>{esc(c['whenToContact'])}</td></tr>"
        for c in data["contacts"])
    return f"<table><thead><tr>{head}</tr></thead><tbody>{rows}</tbody></table>"


def render_appendix(number: int, doc: dict, marker: str = "") -> str:
    esc = html.escape
    header = f'<h2 class="appendix-title">נספח {number}: {esc(doc["title"])}{marker}</h2>'
    if doc.get("subtitle"):
        header += f'<p class="subtitle">{esc(doc["subtitle"])}</p>'
    if doc.get("updated"):
        header += f'<p class="updated">{esc(doc["updated"])}</p>'
    return f'<div class="appendix">{header}{"".join(render_section(sec) for sec in doc["sections"])}</div>'


TOC_MARKER_PREFIX = "TOCMARK"


def render_handout(data: dict, links: dict, appendix_docs: dict, version: str,
                   page_numbers: dict | None = None) -> str:
    """The whole site as one printable page.

    appendix_docs maps a toolbox item key to its full document, in appendix order.
    page_numbers maps each contents entry's key to its page. Without it, this is the
    measuring pass: headings carry invisible markers and the contents show no pages.
    """
    esc, ui = html.escape, data["ui"]
    measuring = page_numbers is None
    appendix_titles = {key: f"{i}. {doc['title']}" for i, (key, doc) in enumerate(appendix_docs.items(), 1)}

    def marker(key: str) -> str:
        return f'<span class="toc-marker">{TOC_MARKER_PREFIX}{key}</span>' if measuring else ""

    def part(key: str, title: str, sub: str, body: str) -> str:
        sub_html = f'<p class="part-sub">{esc(sub)}</p>' if sub else ""
        return f'<h2 class="part-title">{esc(title)}{marker(key)}</h2>{sub_html}{body}'

    milestones_title = "מפת אבני הדרך"
    topics = []  # (topic shown in the letterhead, page body)
    ready = ready_resources(data, links, appendix_docs)
    for m in data["milestones"]:
        topics.append((f"{milestones_title} - {m['title']}", render_milestone(m, data, marker(f"m{m['id']}"), ready)))
    topics.append((ui["toolboxTitle"], part("toolbox", ui["toolboxTitle"], ui["toolboxSub"],
                                            render_toolbox(data, links, appendix_titles))))
    topics.append((ui["contactsTitle"], part("contacts", ui["contactsTitle"], ui["contactsSub"], render_contacts(data))))
    topics += [(f"נספח {i}: {doc['title']}", render_appendix(i, doc, marker(f"a{i}")))
               for i, doc in enumerate(appendix_docs.values(), 1)]

    entries = [(f"m{m['id']}", f"{m['id']}. {m['title']}", True) for m in data["milestones"]]
    entries += [("toolbox", ui["toolboxTitle"], False), ("contacts", ui["contactsTitle"], False)]
    entries += [(f"a{i}", f"נספח {t}", False) for i, t in enumerate(appendix_titles.values(), 1)]
    # The milestones map is a group heading: it starts on the same page as its first
    # milestone, so it gets no page number of its own (a repeated number read as a mistake).
    contents = f'<tr class="toc-main"><td class="toc-title" colspan="2">{esc(milestones_title)}</td></tr>'
    contents += "".join(
        f'<tr class="{"toc-sub" if sub else "toc-main"}"><td class="toc-title">{esc(title)}</td>'
        f'<td class="toc-page">{"" if measuring else page_numbers[key]}</td></tr>'
        for key, title, sub in entries)
    home_title = data["home"]["title"]
    cover = (f'<p class="updated">{esc(f"תאריך: {date.today():%d.%m.%Y} · גרסה {version}")}</p>'
             f'<h1>{esc(home_title)}</h1><p class="subtitle">{esc(data["home"]["subtitle"])}</p>'
             f'<p class="intro">{esc(data["home"]["intro"].split(". ")[0].rstrip(".") + ".")}</p>'
             f'<h2 class="contents-title">תוכן העניינים</h2><table class="contents">{contents}</table>')
    logo = logo_html()

    def topic_table(running: str, body: str) -> str:
        head = LETTERHEAD_OPEN.format(logo=logo, office=esc(running)).replace(
            'class="office"', 'class="office running"')
        return head + body + LETTERHEAD_CLOSE

    sections = [topic_table(f"{home_title} - תוכן העניינים", cover)]
    sections += [topic_table(f"{home_title} - {topic}", body) for topic, body in topics]
    return HANDOUT_TEMPLATE.format(title=esc(home_title), sections="\n  ".join(sections))


# Runs the bundled PDF.js in headless Chrome to read which page each marker is on.
# The PDF is embedded and PDF.js runs on the main thread (no worker, no file reads),
# so the work finishes inside Chrome's virtual time budget, before the DOM is dumped.
MARKER_FINDER_TEMPLATE = """<!DOCTYPE html>
<html><head><meta charset="UTF-8"></head><body><pre id="out"></pre>
<script type="module">
import * as pdfjs from "{pdfjs_build}/pdf.mjs";
import * as pdfjsWorker from "{pdfjs_build}/pdf.worker.mjs";
globalThis.pdfjsWorker = pdfjsWorker;
const out = document.getElementById("out");
try {{
  const data = Uint8Array.from(atob("{pdf_base64}"), (c) => c.charCodeAt(0));
  const doc = await pdfjs.getDocument({{ data }}).promise;
  const pages = {{}};
  for (let n = 1; n <= doc.numPages; n++) {{
    const text = (await (await doc.getPage(n)).getTextContent()).items.map((i) => i.str).join("");
    for (const match of text.matchAll(/{prefix}([a-z0-9]+)/g)) {{
      if (!(match[1] in pages)) pages[match[1]] = n;
    }}
  }}
  out.textContent = JSON.stringify(pages);
}} catch (err) {{
  out.textContent = "ERROR " + err;
}}
</script></body></html>
"""


def find_marker_pages(browser: str, pdf_file: Path, pdfjs_dir: Path, work_dir: Path) -> dict:
    """Return {marker key: page number} for the markers printed in pdf_file."""
    finder = work_dir / "find_markers.html"
    finder.write_text(MARKER_FINDER_TEMPLATE.format(
        pdfjs_build=(pdfjs_dir / "build").as_uri(),
        pdf_base64=base64.b64encode(pdf_file.read_bytes()).decode("ascii"), prefix=TOC_MARKER_PREFIX),
        encoding="utf-8")
    command = [
        browser, "--headless=new", "--disable-gpu", "--no-first-run",
        f"--user-data-dir={work_dir / 'profile'}", "--allow-file-access-from-files",
        "--virtual-time-budget=20000", "--dump-dom", finder.as_uri(),
    ]
    result = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", timeout=180)
    match = re.search(r'<pre id="out">(.*?)</pre>', result.stdout, re.S)
    found = html.unescape(match.group(1)) if match else ""
    if result.returncode != 0 or not found.startswith("{"):
        raise RuntimeError(f"Finding the contents' page numbers failed: {found or result.stderr.strip()}")
    return json.loads(found)


def build_handout(browser: str, data: dict, links: dict, appendix_docs: dict, version: str,
                  pdf_file: Path, pdfjs_dir: Path, work_dir: Path) -> None:
    """Print the handout twice: once to measure where headings fall, once with page numbers."""
    measure_html, measure_pdf = work_dir / "handout_measure.html", work_dir / "handout_measure.pdf"
    measure_html.write_text(render_handout(data, links, appendix_docs, version), encoding="utf-8")
    print_to_pdf(browser, measure_html, measure_pdf, work_dir / "profile")
    pages = find_marker_pages(browser, measure_pdf, pdfjs_dir, work_dir)

    final_page = render_handout(data, links, appendix_docs, version, page_numbers=pages)
    if COMING_SOON in final_page:
        start = final_page.index(COMING_SOON)
        raise RuntimeError(f"The handout still says \"{COMING_SOON}\": ...{final_page[start - 80:start + 20]}...")
    expected = re.findall(r'<td class="toc-page">', final_page)
    if len(pages) != len(expected):
        raise RuntimeError(f"Found {len(pages)} of {len(expected)} headings in the measuring pass: {sorted(pages)}")
    final_html = work_dir / "handout.html"
    final_html.write_text(final_page, encoding="utf-8")
    print_to_pdf(browser, final_html, pdf_file, work_dir / "profile")


def logo_html() -> str:
    """The Mazor logo as an inline image, or nothing (with a warning) if the file is missing."""
    if not LOGO_PATH.is_file():
        log.warning("Logo not found at %s; the letterhead is printed without it", LOGO_PATH)
        return ""
    data = base64.b64encode(LOGO_PATH.read_bytes()).decode("ascii")
    return f'<img src="data:image/jpeg;base64,{data}" alt="מזור">'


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
        parts.append(f'<ol class="checklist">{items}</ol>')
    return f'<div class="section">{"".join(parts)}</div>'


def render_page(doc: dict) -> str:
    return PAGE_TEMPLATE.format(
        logo=logo_html(),
        office=SITE_NAME,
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
    # Absolute paths: Chrome is given file:// URIs, which need them.
    site_path, project_root = Path(sys.argv[1]).resolve(), Path(sys.argv[2]).resolve()

    docs = load_embedded_docs(site_path)
    browser = find_browser()
    (project_root / ".tmp").mkdir(exist_ok=True)
    work_dir = Path(tempfile.mkdtemp(prefix="build_pdfs_", dir=project_root / ".tmp"))
    try:
        source = site_path.read_text(encoding="utf-8")
        site_data = load_site_data(source, browser, work_dir)
        jobs = []
        appendix_docs = {}
        for key, relative_out in OUTPUTS.items():
            if key not in docs:
                raise KeyError(f"Document '{key}' is missing from EMBEDDED_DOCS")
            jobs.append((docs[key], relative_out))
            appendix_docs[key] = docs[key]
        for relative_src, relative_out in DOCX_OUTPUTS.items():
            doc = load_docx_doc(project_root / relative_src)
            jobs.append((doc, relative_out))
            appendix_docs[DOCX_RESOURCE_KEYS[relative_src]] = doc

        # Appendices follow the toolbox order, so the handout reads like the site.
        toolbox_order = [k for c in site_data["toolboxCategories"] for k in c["items"]]
        ordered = {k: appendix_docs[k] for k in toolbox_order if k in appendix_docs}
        links = load_links(source)
        pages = [(render_page(doc), relative_out) for doc, relative_out in jobs]

        for index, (page, relative_out) in enumerate(pages):
            html_file = work_dir / f"doc{index}.html"
            html_file.write_text(page, encoding="utf-8")
            pdf_file = project_root / relative_out
            pdf_file.parent.mkdir(parents=True, exist_ok=True)
            print_to_pdf(browser, html_file, pdf_file, work_dir / "profile")
            log.info("Wrote %s (%d KB)", relative_out, pdf_file.stat().st_size // 1024)

        handout_pdf = project_root / HANDOUT_OUTPUT
        build_handout(browser, site_data, links, ordered, site_version(source),
                      handout_pdf, project_root / "pdfjs", work_dir)
        log.info("Wrote %s (%d KB)", HANDOUT_OUTPUT, handout_pdf.stat().st_size // 1024)
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
