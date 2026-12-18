"""Tests for the Word-template reader in build_pdfs.py.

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


if __name__ == "__main__":
    unittest.main()
