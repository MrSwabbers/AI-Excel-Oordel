import io
import unittest

from openpyxl import Workbook

from app import app


class WebAppTests(unittest.TestCase):
    def setUp(self):
        app.config.update(TESTING=True)
        self.client = app.test_client()

    def test_rejects_non_excel_file(self):
        response = self.client.post(
            "/analyze",
            data={"file": (io.BytesIO(b"not excel"), "bestand.txt")},
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 400)
        self.assertIn("Alleen .xlsx", response.get_data(as_text=True))

    def test_analyze_and_download_report(self):
        source = Workbook()
        worksheet = source.active
        worksheet.title = "Relaties"
        worksheet.append(["Naam", "E-mail"])
        worksheet.append(["Acme", "geen-adres"])
        buffer = io.BytesIO()
        source.save(buffer)
        buffer.seek(0)

        response = self.client.post(
            "/analyze",
            data={"file": (buffer, "relaties.xlsx")},
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        self.assertIn("Bevindingen", html)
        self.assertIn("relaties.xlsx", html)

        report_match = __import__("re").search(
            r'href="(/report/[^"]+)"',
            html,
        )
        self.assertIsNotNone(report_match)
        download = self.client.get(report_match.group(1))
        self.assertEqual(download.status_code, 200)
        self.assertEqual(
            download.headers["Content-Type"],
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


if __name__ == "__main__":
    unittest.main()
