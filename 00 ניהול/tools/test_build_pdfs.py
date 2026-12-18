"""Tests for build_pdfs.py: the Word-template reader, the site reader and the handout.

Run: python -m unittest test_build_pdfs   (from this folder)
"""

import tempfile
import unittest
import zipfile
from pathlib import Path

import build_pdfs


def para(text: str, style: str = "", bullet: bool = False) -> str:
    props = ""
    if style or bullet:
        props = "<w:pPr>"
        if style:
            props += f'<w:pStyle w:val="{style}"/>'
        if bullet:
            props += "<w:numPr><w:numId w:val=\"1\"/></w:numPr>"
        props += "</w:pPr>"
    return f"<w:p>{props}<w:r><w:t>{text}</w:t></w:r></w:p>"


def make_docx(folder: Path, body: str) -> Path:
    path = folder / "sample.docx"
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", f"<w:document><w:body>{body}</w:body></w:document>")
    return path


class LoadDocxDocTest(unittest.TestCase):
    def test_reads_title_sections_bullets_and_replaces_fictional_note(self):
        body = (
            para("תבנית קבלה", "Title")
            + para("למה זה: תבנית ודוגמה.")
            + para("עודכן לאחרונה: 14.12.2026", "Heading5")
            + para("[להשלים: לאשר שהמקרה בדוי לפני פרסום.]")
            + para("פרטים", "Heading1")
            + para("שורה ראשונה")
            + para("סעיף ברשימה", bullet=True)
        )
        with tempfile.TemporaryDirectory() as folder:
            doc = build_pdfs.load_docx_doc(make_docx(Path(folder), body))

        self.assertEqual(doc["title"], "תבנית קבלה")
        self.assertEqual(doc["subtitle"], "תבנית ודוגמה.")
        self.assertEqual(doc["updated"], "עודכן לאחרונה: 14.12.2026")
        self.assertEqual(doc["sections"][0]["heading"], "פרטים")
        self.assertEqual(doc["sections"][0]["paragraphs"], [build_pdfs.FICTIONAL_NOTE_TEXT, "שורה ראשונה"])
        self.assertEqual(doc["sections"][0]["bullets"], ["סעיף ברשימה"])

    def test_rejects_a_file_without_sections(self):
        with tempfile.TemporaryDirectory() as folder:
            path = make_docx(Path(folder), para("רק כותרת", "Title"))
            with self.assertRaises(ValueError):
                build_pdfs.load_docx_doc(path)


SITE_SOURCE = """<title>אבני דרך (v3.8.0)</title>
 const LINKS = {
 admissionTemplate: "/01 ארגז כלים/תבנית קבלה.pdf",
 ectProtocol: "בקרוב",
 imaSyllabus: "https://www.ima.org.il/syllabus",
 };
 const TRANSLATIONS = {
 he: { ui: {} }
 };
 const EMBEDDED_DOCS = {};
"""


def site_data() -> dict:
    ui = {
        "milestoneOf": "אבן דרך {id} מתוך {total}", "secSummary": "בקצרה", "secPrereq": "לפני שמתחילים",
        "secWhatToDo": "מה עושים", "secDeadlines": "מועדים", "secContact": "למי פונים",
        "secTools": "כלים וקישורים", "secTips": "טיפים", "toolboxTitle": "ארגז כלים", "toolboxSub": "הכול",
        "contactsTitle": "אנשי קשר", "contactsSub": "למי פונים", "colRole": "תפקיד", "colName": "שם",
        "colWhen": "במה פונים",
    }
    resources = {
        "printHandout": {"title": "כל האתר בקובץ אחד", "why": "להדפסה", "linkKey": "printHandout"},
        "admissionTemplate": {"title": "תבנית קבלה", "why": "דוגמה", "linkKey": "admissionTemplate"},
        "ectProtocol": {"title": "פרוטוקול ECT", "why": "טיפול", "linkKey": "ectProtocol"},
        "imaSyllabus": {"title": "סילבוס", "why": "באתר הר\"י", "linkKey": "imaSyllabus"},
    }
    return {
        "ui": ui,
        "home": {"title": "אבני דרך בהתמחות", "subtitle": "המדריך", "intro": "כאן תמצאו הכול. לחצו על כל אבן דרך."},
        "resources": resources,
        "toolboxCategories": [{"title": "להדפסה", "items": ["printHandout"]},
                              {"title": "תבניות", "items": ["admissionTemplate", "imaSyllabus"]},
                              {"title": "פרוטוקולים", "items": ["ectProtocol"]}],
        "milestones": [{"id": 1, "title": "שבוע ראשון", "timeTag": "שבוע 1", "summary": "היכרות",
                        "steps": ["סיבוב במחלקות", "למלא את הטופס (קישור לטופס - בקרוב).", "דגשים מחלקתיים - בקרוב."],
                        "tools": ["admissionTemplate", "ectProtocol"], "tips": ["בקרוב"]}],
        "contacts": [{"role": "מנהל המיון", "name": "ד\"ר זועבי", "whenToContact": "חפיפת מיון"},
                     {"role": "מנהלי המחלקות", "name": "בקרוב", "whenToContact": "היכרות"}],
    }


class SiteSourceTest(unittest.TestCase):
    def test_reads_links_version_and_translations_statement(self):
        self.assertEqual(build_pdfs.load_links(SITE_SOURCE)["imaSyllabus"], "https://www.ima.org.il/syllabus")
        self.assertEqual(build_pdfs.site_version(SITE_SOURCE), "3.8.0")
        script = build_pdfs.extract_translations_script(SITE_SOURCE)
        self.assertTrue(script.startswith("const TRANSLATIONS = {"))
        self.assertNotIn("EMBEDDED_DOCS", script)

    def test_rejects_a_source_without_translations(self):
        with self.assertRaises(ValueError):
            build_pdfs.extract_translations_script("const LINKS = {};")

    def test_placeholders_follow_the_site_rule(self):
        for value in ("", "בקרוב", "[להשלים: שם]"):
            self.assertTrue(build_pdfs.is_placeholder(value), value)
        self.assertFalse(build_pdfs.is_placeholder("סיבוב במחלקות"))


class RenderHandoutTest(unittest.TestCase):
    def setUp(self):
        self.appendix = {"admissionTemplate": {"title": "תבנית קבלה", "subtitle": "", "updated": "",
                                               "sections": [{"heading": "פרטים", "paragraphs": ["מקרה בדוי"]}]}}
        self.page = build_pdfs.render_handout(site_data(), build_pdfs.load_links(SITE_SOURCE), self.appendix, "3.8.0")

    def test_includes_every_part_of_the_site(self):
        for text in ("שבוע ראשון", "סיבוב במחלקות", "ארגז כלים", "ד&quot;ר זועבי", "נספח 1: תבנית קבלה", "מקרה בדוי"):
            self.assertIn(text, self.page)

    def test_describes_links_instead_of_printing_them(self):
        self.assertIn("קישור חיצוני, זמין באתר", self.page)
        self.assertNotIn("https://www.ima.org.il", self.page)
        self.assertIn("מופיע במלואו בנספח: 1. תבנית קבלה.", self.page)

    def test_measuring_pass_marks_every_contents_entry(self):
        keys = ["m1", "toolbox", "contacts", "a1"]
        for key in keys:
            self.assertIn(f"{build_pdfs.TOC_MARKER_PREFIX}{key}<", self.page)
        self.assertEqual(self.page.count('<td class="toc-page">'), len(keys))

    def test_final_pass_shows_page_numbers_without_markers(self):
        pages = {"m1": 2, "toolbox": 3, "contacts": 4, "a1": 5}
        page = build_pdfs.render_handout(site_data(), build_pdfs.load_links(SITE_SOURCE), self.appendix, "3.8.1",
                                         page_numbers=pages)
        self.assertNotIn(build_pdfs.TOC_MARKER_PREFIX, page)
        self.assertIn('<td class="toc-title">נספח 1. תבנית קבלה</td><td class="toc-page">5</td>', page)
        self.assertIn("גרסה 3.8.1", page)
        self.assertNotIn("של האתר", page)
        self.assertEqual(page.count('<td class="toc-page">2</td>'), 1)

    def test_each_topic_has_its_own_page_and_running_title(self):
        # Cover, one milestone, toolbox, contacts and one appendix: five letterheads.
        self.assertEqual(self.page.count('<table class="layout">'), 5)
        for running in ("אבני דרך בהתמחות - תוכן העניינים", "אבני דרך בהתמחות - מפת אבני הדרך - שבוע ראשון", "אבני דרך בהתמחות - ארגז כלים",
                        "אבני דרך בהתמחות - נספח 1: תבנית קבלה"):
            self.assertIn(f'<p class="office running">{running}</p>', self.page)

    def test_leaves_out_placeholders_and_its_own_card(self):
        self.assertNotIn("<li>בקרוב</li>", self.page)
        # A "coming soon" tool is left out everywhere, and so is a category left empty.
        self.assertNotIn("פרוטוקול ECT", self.page)
        self.assertNotIn("פרוטוקולים", self.page)
        self.assertNotIn("בקרוב", self.page)
        self.assertIn("<li>למלא את הטופס.</li>", self.page)
        self.assertNotIn("דגשים מחלקתיים", self.page)
        self.assertIn("<td>מנהלי המחלקות</td><td></td>", self.page)
        self.assertNotIn("כל האתר בקובץ אחד", self.page)
        self.assertNotIn("גרסה להדפסה", self.page)


if __name__ == "__main__":
    unittest.main()
