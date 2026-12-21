import unittest

from docx import Document

from formatter_core import make_docx


class ExportFormattingTests(unittest.TestCase):
    def test_empty_and_whitespace_only_lines_are_removed(self):
        text = (
            "Абзац первый.\n"
            "\n"
            "   \n"
            "Абзац второй.\n"
            "\u00a0\n"
            "Абзац третий."
        )
        document = Document(make_docx(text, {}))
        self.assertEqual(
            [paragraph.text for paragraph in document.paragraphs],
            ["Абзац первый.", "Абзац второй.", "Абзац третий."],
        )

    def test_spaces_inside_text_are_preserved(self):
        document = Document(make_docx("Слово  с двойным пробелом.", {}))
        self.assertEqual(document.paragraphs[0].text, "Слово  с двойным пробелом.")


if __name__ == "__main__":
    unittest.main()
