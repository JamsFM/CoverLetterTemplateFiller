import tempfile
import unittest
from pathlib import Path
from subprocess import CalledProcessError, TimeoutExpired
from unittest.mock import patch

from docx import Document

from src.CoverLetterTemplateFiller import (
    convert_to_pdf,
    fill_template,
    load_config,
    token_replacer,
)


class ConfigErrorTests(unittest.TestCase):
    def test_invalid_numeric_setting_reports_config_path(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            config_path = Path(temp_dir) / "invalid.ini"
            config_path.write_text(
                "[document.properties]\nFONT_SIZE=not-a-number\n",
                encoding="utf-8",
            )

            with patch("src.CoverLetterTemplateFiller.CONFIG_PATH", config_path):
                with self.assertRaises(RuntimeError) as context:
                    load_config()
            self.assertIn(str(config_path), str(context.exception))


class TokenReplacerTests(unittest.TestCase):
    def test_replaces_all_tokens_and_reports_missing_tokens(self):
        document = Document()
        paragraph = document.add_paragraph()
        paragraph.add_run("Role: [Role]")
        paragraph.add_run(" | Company: [Company]")

        remaining = token_replacer(
            document.paragraphs,
            {"[Role]": "Engineer", "[Company]": "Example Co", "[Missing]": "Value"},
        )

        self.assertEqual(document.paragraphs[0].text, "Role: Engineer | Company: Example Co")
        self.assertEqual(remaining, {"[Missing]"})


class FillTemplateTests(unittest.TestCase):
    def test_rejects_non_docx_template_with_context(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            source = temp_path / "not-a-document.docx"
            source.write_text("not a DOCX file", encoding="utf-8")

            with self.assertRaisesRegex(ValueError, "not a valid DOCX"):
                fill_template(
                    source,
                    temp_path / "filled.docx",
                    role="Developer",
                    company="Example Co",
                    healthcare=False,
                )

    def test_fills_template_from_explicit_values(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            source = temp_path / "template.docx"
            destination = temp_path / "filled.docx"

            document = Document()
            for index in range(9):
                document.add_paragraph(f"Paragraph {index}")
            document.paragraphs[4].text = "[Role]"
            document.paragraphs[5].text = "[Company]"
            document.paragraphs[6].text = "[Healthcare]"
            document.save(source)

            fill_template(
                source,
                destination,
                role="Python Developer",
                company="Example Co",
                healthcare=True,
            )

            filled = Document(destination)
            text = "\n".join(paragraph.text for paragraph in filled.paragraphs)
            self.assertIn("Python Developer", text)
            self.assertIn("Example Co", text)
            self.assertIn("healthcare", text)


class PdfConversionErrorTests(unittest.TestCase):
    def test_reports_libreoffice_failure_output(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            source = temp_path / "source.docx"
            Document().save(source)
            failure = CalledProcessError(
                1,
                ["soffice"],
                stderr="LibreOffice conversion error",
            )

            with (
                patch(
                    "src.CoverLetterTemplateFiller.find_soffice",
                    return_value=["soffice"],
                ),
                patch(
                    "src.CoverLetterTemplateFiller.subprocess.run",
                    side_effect=failure,
                ),
            ):
                with self.assertRaisesRegex(
                    RuntimeError, "LibreOffice conversion error"
                ):
                    convert_to_pdf(source, temp_path / "source.pdf")

    def test_reports_libreoffice_timeout(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            source = temp_path / "source.docx"
            Document().save(source)

            with (
                patch(
                    "src.CoverLetterTemplateFiller.find_soffice",
                    return_value=["soffice"],
                ),
                patch(
                    "src.CoverLetterTemplateFiller.subprocess.run",
                    side_effect=TimeoutExpired(["soffice"], timeout=1),
                ),
            ):
                with self.assertRaisesRegex(
                    RuntimeError, "conversion exceeded the"
                ):
                    convert_to_pdf(source, temp_path / "source.pdf")

    def test_reports_libreoffice_startup_failure(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_path = Path(temp_dir)
            source = temp_path / "source.docx"
            Document().save(source)

            with (
                patch(
                    "src.CoverLetterTemplateFiller.find_soffice",
                    return_value=["soffice"],
                ),
                patch(
                    "src.CoverLetterTemplateFiller.subprocess.run",
                    side_effect=FileNotFoundError("executable missing"),
                ),
            ):
                with self.assertRaisesRegex(
                    RuntimeError, "Unable to start LibreOffice at soffice"
                ):
                    convert_to_pdf(source, temp_path / "source.pdf")


if __name__ == "__main__":
    unittest.main()
