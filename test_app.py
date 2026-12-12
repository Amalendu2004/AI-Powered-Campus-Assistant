import io
import unittest
from unittest.mock import patch

import pymupdf
import pytesseract
from docx import Document
from PIL import Image

from app import app, extract_text, find_date_details, _run_ocr


class DateExtractionTests(unittest.TestCase):
    def test_returns_exam_date_as_written_in_document(self):
        text = "Course | Assessment | Date\nData Structures | Final Exam | 15 Dec 2026"

        details = find_date_details(text, "When is my Data Structures exam?")

        self.assertEqual(len(details), 1)
        self.assertIn("15 Dec 2026", details[0])

    def test_does_not_invent_date_when_schedule_has_no_date(self):
        details = find_date_details("Data Structures | Final Exam", "When is my exam?")

        self.assertEqual(details, [])

    def test_returns_only_the_requested_subject_date(self):
        text = (
            "Data Structures - Final Exam - 15 Dec 2026\n"
            "Operating Systems - Final Exam - 18 Dec 2026\n"
            "Computer Networks - Final Exam - 21 Dec 2026"
        )

        details = find_date_details(text, "What is the exam date of Data Structures?")

        self.assertEqual(len(details), 1)
        self.assertIn("Data Structures", details[0])
        self.assertIn("15 Dec 2026", details[0])
        self.assertNotIn("Operating Systems", details[0])


class AnalyzeEndpointTests(unittest.TestCase):
    def setUp(self):
        self.client = app.test_client()

    def test_uploaded_text_returns_actual_exam_date(self):
        response = self.client.post(
            "/api/analyze",
            data={
                "query": "When is my Data Structures exam?",
                "files": (io.BytesIO(
                    b"Course,Assessment,Date\nData Structures,Final Exam,15 Dec 2026"
                ), "schedule.csv"),
            },
            content_type="multipart/form-data",
        )

        self.assertEqual(response.status_code, 200)
        result = response.get_json()
        self.assertEqual(result["intent"], "exam")
        self.assertIn("15 Dec 2026", result["answer"])

    def test_exam_upload_without_date_does_not_make_one_up(self):
        response = self.client.post(
            "/api/analyze",
            data={
                "query": "When is my exam?",
                "files": (io.BytesIO(b"Data Structures,Final Exam"), "schedule.csv"),
            },
            content_type="multipart/form-data",
        )

        self.assertEqual(response.status_code, 200)
        self.assertIn("couldn't identify an exam date", response.get_json()["answer"])

    def test_unsupported_upload_returns_an_error(self):
        response = self.client.post(
            "/api/analyze",
            data={
                "query": "When is my exam?",
                "files": (io.BytesIO(b"data"), "schedule.doc"),
            },
            content_type="multipart/form-data",
        )

        self.assertEqual(response.status_code, 422)
        self.assertIn("Unsupported file type", response.get_json()["error"])

    def test_scanned_image_reports_missing_ocr_engine(self):
        image_buffer = io.BytesIO()
        Image.new("RGB", (20, 20), color="white").save(image_buffer, format="PNG")

        with patch("app._run_ocr", side_effect=RuntimeError("Tesseract is unavailable.")):
            response = self.client.post(
                "/api/analyze",
                data={
                    "query": "When is my exam?",
                    "files": (io.BytesIO(image_buffer.getvalue()), "schedule.png"),
                },
                content_type="multipart/form-data",
            )

        self.assertEqual(response.status_code, 422)
        self.assertIn("Tesseract is unavailable", response.get_json()["error"])


class DocumentReadingTests(unittest.TestCase):
    def test_reads_exam_row_from_docx_table(self):
        document = Document()
        table = document.add_table(rows=1, cols=3)
        table.rows[0].cells[0].text = "Data Structures"
        table.rows[0].cells[1].text = "Final Exam"
        table.rows[0].cells[2].text = "15 Dec 2026"
        content = io.BytesIO()
        document.save(content)

        text = extract_text("schedule.docx", content.getvalue())

        self.assertIn("15 Dec 2026", text)
        self.assertTrue(find_date_details(text, "When is my Data Structures exam?"))

    def test_reads_exam_date_from_text_pdf(self):
        document = pymupdf.open()
        page = document.new_page()
        page.insert_text((72, 72), "Data Structures Final Exam - 15 Dec 2026")
        content = document.tobytes()
        document.close()

        text = extract_text("schedule.pdf", content)

        self.assertIn("15 Dec 2026", text)
        self.assertTrue(find_date_details(text, "When is my Data Structures exam?"))

    def test_scanned_pdf_uses_ocr_for_pages_without_text(self):
        document = pymupdf.open()
        document.new_page()
        content = document.tobytes()
        document.close()

        with patch("app._run_ocr", return_value="Data Structures Final Exam - 15 Dec 2026"):
            text = extract_text("scan.pdf", content)

        self.assertIn("15 Dec 2026", text)

    def test_missing_tesseract_reports_setup_instructions(self):
        image = Image.new("RGB", (20, 20), color="white")
        with patch(
            "pytesseract.image_to_string",
            side_effect=pytesseract.TesseractNotFoundError(),
        ):
            with self.assertRaisesRegex(RuntimeError, "installed and available on PATH"):
                _run_ocr(image, pytesseract)


if __name__ == "__main__":
    unittest.main()
