import tempfile
import unittest
import zipfile
from base64 import b64decode
from pathlib import Path

from docx import Document

from merge_engine import MergeError, merge_documents, validate_inputs


class MergeEngineTests(unittest.TestCase):
    def setUp(self):
        self.temp_directory = tempfile.TemporaryDirectory()
        self.folder = Path(self.temp_directory.name)

    def tearDown(self):
        self.temp_directory.cleanup()

    def make_document(self, name: str, heading: str, body: str) -> Path:
        path = self.folder / name
        document = Document()
        document.add_heading(heading, level=1)
        document.add_paragraph(body)
        document.save(path)
        return path

    def test_merge_preserves_requested_order(self):
        second = self.make_document("second.docx", "Second", "Second body")
        first = self.make_document("first.docx", "First", "First body")
        output = self.folder / "merged.docx"

        merge_documents([first, second], output, page_breaks=True)

        text = "\n".join(paragraph.text for paragraph in Document(output).paragraphs)
        self.assertLess(text.index("First"), text.index("Second"))
        self.assertTrue(output.exists())

    def test_merge_follows_list_order_not_filename_order(self):
        paths = [
            self.make_document("z-third.docx", "Third", "Third body"),
            self.make_document("a-first.docx", "First", "First body"),
            self.make_document("m-second.docx", "Second", "Second body"),
        ]
        requested = [paths[1], paths[2], paths[0]]
        output = self.folder / "ordered.docx"

        merge_documents(requested, output, page_breaks=True)

        headings = [
            paragraph.text
            for paragraph in Document(output).paragraphs
            if paragraph.text in {"First", "Second", "Third"}
        ]
        self.assertEqual(headings, ["First", "Second", "Third"])

    def test_a_document_left_out_of_the_list_is_absent_from_the_result(self):
        first = self.make_document("first.docx", "First", "First body")
        dropped = self.make_document("dropped.docx", "Dropped", "UNIQUE-DROPPED-MARKER")
        last = self.make_document("last.docx", "Last", "Last body")
        output = self.folder / "without-dropped.docx"

        merge_documents([first, last], output)

        text = "\n".join(paragraph.text for paragraph in Document(output).paragraphs)
        self.assertNotIn("UNIQUE-DROPPED-MARKER", text)
        self.assertNotIn("Dropped", text)
        self.assertTrue(dropped.exists(), "source documents must never be modified")

    def test_rejects_output_that_overwrites_a_source(self):
        source = self.make_document("source.docx", "Source", "Body")
        with self.assertRaises(MergeError):
            validate_inputs([source], source)

    def test_rejects_non_docx_input(self):
        source = self.folder / "notes.txt"
        source.write_text("not a Word document")
        with self.assertRaises(MergeError):
            validate_inputs([source], self.folder / "out.docx")

    def test_merge_keeps_tables_lists_images_and_first_document_header(self):
        first = self.folder / "rich-first.docx"
        first_document = Document()
        first_document.sections[0].header.paragraphs[0].text = "MERGER TEST HEADER"
        table = first_document.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Name"
        table.cell(0, 1).text = "Score"
        table.cell(1, 0).text = "Alpha"
        table.cell(1, 1).text = "10"
        first_document.save(first)

        # A valid 1 x 1 PNG keeps the fixture self-contained.
        image_path = self.folder / "pixel.png"
        image_path.write_bytes(b64decode(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
        ))
        second = self.folder / "rich-second.docx"
        second_document = Document()
        second_document.add_paragraph("A numbered item", style="List Number")
        second_document.add_picture(str(image_path))
        second_document.save(second)

        output = self.folder / "rich-merged.docx"
        merge_documents([first, second], output)

        merged = Document(output)
        self.assertEqual(merged.tables[0].cell(1, 0).text, "Alpha")
        self.assertIn("A numbered item", [paragraph.text for paragraph in merged.paragraphs])
        self.assertEqual(merged.sections[0].header.paragraphs[0].text, "MERGER TEST HEADER")
        with zipfile.ZipFile(output) as package:
            self.assertTrue(any(name.startswith("word/media/") for name in package.namelist()))


if __name__ == "__main__":
    unittest.main()
