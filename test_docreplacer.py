import tempfile
import unittest
from pathlib import Path

from docx import Document

from docreplacer_core import (
    case_replace,
    copy_name_for,
    docx_contains,
    make_source_copy,
    name_from_logo,
    prepare_copy,
    replace_paragraph,
)


class DocReplaceCoreTests(unittest.TestCase):
    def test_case_replace_preserves_case_style(self):
        self.assertEqual(case_replace("ACME acme Acme", "acme", "Zen Lodge"),
                         "ZEN LODGE zen lodge Zen Lodge")

    def test_replace_across_word_runs_keeps_surrounding_text(self):
        paragraph = Document().add_paragraph()
        first = paragraph.add_run("Welcome AC")
        first.bold = True
        middle = paragraph.add_run("ME Hotel")
        middle.italic = True
        last = paragraph.add_run(" today")

        changed = replace_paragraph(paragraph, "ACME Hotel", "Zen Lodge")

        self.assertTrue(changed)
        self.assertEqual(paragraph.text, "Welcome Zen Lodge today")
        self.assertTrue(first.bold)
        self.assertEqual(last.text, " today")

    def test_copy_name_swaps_phrase_in_folder_name(self):
        self.assertEqual(copy_name_for(Path("Contracts - Acme - 2026"), "acme", "Globex"),
                         "Contracts - Globex - 2026")

    def test_copy_name_appends_phrase_when_folder_name_lacks_it(self):
        self.assertEqual(copy_name_for(Path("Templates"), "Acme", "Globex"), "Templates - Globex")

    def test_empty_source_is_rejected_before_copy(self):
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / "Templates"
            source.mkdir()
            with self.assertRaises(FileNotFoundError):
                make_source_copy(source, "Acme", "Globex")
            self.assertFalse((Path(temp) / "Templates - Globex").exists())

    def test_prepare_copy_replaces_everywhere_and_keeps_source(self):
        with tempfile.TemporaryDirectory() as temp:
            source = Path(temp) / "Acme pack"
            (source / "sub").mkdir(parents=True)
            doc = Document()
            doc.add_paragraph("Contract between ACME and the client.")
            doc.sections[0].header.paragraphs[0].text = "Acme Ltd"
            doc.add_table(rows=1, cols=1).cell(0, 0).text = "Signed for acme"
            doc.save(source / "sub" / "Acme offer.docx")

            result = prepare_copy(source, "Acme", "Globex")

            self.assertTrue(result["ok"])
            self.assertEqual(result["leftover"], [])
            self.assertEqual(result["folder"].name, "Globex pack")
            out = result["folder"] / "sub" / "Globex offer.docx"
            self.assertTrue(out.is_file())
            self.assertFalse(docx_contains(out, "acme"))
            copy = Document(str(out))
            self.assertEqual(copy.paragraphs[0].text, "Contract between GLOBEX and the client.")
            self.assertEqual(copy.sections[0].header.paragraphs[0].text, "Globex Ltd")
            self.assertTrue(docx_contains(source / "sub" / "Acme offer.docx", "Acme"))
            self.assertTrue(result["zip"].is_file())

    def test_logo_filename_becomes_readable_phrase(self):
        self.assertEqual(name_from_logo(Path("acme_lodge-logo.png")), "acme lodge logo")


if __name__ == "__main__":
    unittest.main()
