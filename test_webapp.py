import io
import json
import socket
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import Workbook

import app as webapp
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
        self.assertIn('name="api_key" type="password"', html)
        self.assertIn("Mistral", html)
        self.assertIn("Google AI Studio", html)
        self.assertIn("Aangepaste provider", html)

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

    def test_ai_summary_uses_grouped_findings_without_cell_values(self):
        finding = {
            "Prioriteit": "Aandacht",
            "Controle": "E-mailadres",
            "Blad": "Relaties",
            "Cel(len)": "B2 (privé@example.com)",
            "Bevinding": "1 waarde(n) lijken geen geldig e-mailadres.",
            "Advies": "Controleer de spelling en het formaat.",
        }
        response_message = SimpleNamespace(content="Controleer de e-mailadressen.")
        response = SimpleNamespace(
            choices=[SimpleNamespace(message=response_message)]
        )

        with patch("app.OpenAI") as openai_client:
            openai_client.return_value.chat.completions.create.return_value = response
            result = webapp._generate_ai_summary(
                [finding],
                "test-key",
                "https://api.openai.com/v1",
                "gpt-4o-mini",
            )

        self.assertEqual(result, "Controleer de e-mailadressen.")
        openai_client.assert_called_once_with(
            api_key="test-key",
            base_url="https://api.openai.com/v1",
            timeout=30.0,
        )
        request = openai_client.return_value.chat.completions.create.call_args.kwargs
        self.assertEqual(request["model"], "gpt-4o-mini")
        self.assertEqual(request["messages"][0]["role"], "system")
        sent_findings = json.loads(request["messages"][1]["content"])
        self.assertEqual(sent_findings[0]["controle"], "E-mailadres")
        self.assertNotIn("privé@example.com", request["messages"][1]["content"])
        self.assertNotIn("cel", sent_findings[0])

    def test_summary_endpoint_displays_generated_summary(self):
        source = Workbook()
        worksheet = source.active
        worksheet.append(["Naam", "E-mail"])
        worksheet.append(["Acme", "geen-adres"])
        buffer = io.BytesIO()
        source.save(buffer)
        buffer.seek(0)

        with patch(
            "app._generate_ai_summary",
            return_value="Controleer de e-mailadressen.",
        ) as generate_summary:
            upload = self.client.post(
                "/analyze",
                data={"file": (buffer, "relaties.xlsx")},
                content_type="multipart/form-data",
            )
            report_match = __import__("re").search(
                r'href="(/report/[^"]+)"',
                upload.get_data(as_text=True),
            )
            self.assertIsNotNone(report_match)
            session_id = report_match.group(1).removeprefix("/report/")

            response = self.client.post(
                f"/summarize/{session_id}",
                data={
                    "api_key": "temporary-test-key",
                    "provider": "google_ai_studio",
                    "base_url": "https://user-supplied.invalid/v1",
                    "model": "gemini-4-hydrogen",
                },
            )

        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        self.assertIn("Controleer de e-mailadressen.", html)
        self.assertNotIn("temporary-test-key", html)
        generate_summary.assert_called_once()
        self.assertEqual(
            generate_summary.call_args.args[1:],
            (
                "temporary-test-key",
                "https://generativelanguage.googleapis.com/v1beta/openai/",
                "gemini-4-hydrogen",
            ),
        )
        self.assertNotIn("api_key", webapp._sessions[session_id])

    def test_analyze_persists_session_when_database_is_enabled(self):
        source = Workbook()
        source.active.append(["Naam"])
        source.active.append(["Acme"])
        buffer = io.BytesIO()
        source.save(buffer)
        buffer.seek(0)

        with (
            patch("app.database_enabled", return_value=True),
            patch("app.cleanup_report_sessions"),
            patch("app.save_report_session", return_value=True) as persist_session,
        ):
            response = self.client.post(
                "/analyze",
                data={"file": (buffer, "relaties.xlsx")},
                content_type="multipart/form-data",
            )

        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        report_match = __import__("re").search(
            r'href="(/report/[^"]+)"',
            html,
        )
        self.assertIsNotNone(report_match)
        session_id = report_match.group(1).removeprefix("/report/")
        self.assertEqual(persist_session.call_args.args[0], session_id)
        self.assertTrue(persist_session.call_args.args[2].startswith(b"PK"))
        self.assertNotIn(session_id, webapp._sessions)

    def test_summary_endpoint_uses_custom_base_url(self):
        source = Workbook()
        source.active.append(["Naam"])
        source.active.append(["Acme"])
        buffer = io.BytesIO()
        source.save(buffer)
        buffer.seek(0)

        with (
            patch("app._validate_custom_base_url", return_value="https://custom.example/v1"),
            patch(
                "app._generate_ai_summary",
                return_value="Samenvatting.",
            ) as generate_summary,
        ):
            upload = self.client.post(
                "/analyze",
                data={"file": (buffer, "relaties.xlsx")},
                content_type="multipart/form-data",
            )
            report_match = __import__("re").search(
                r'href="(/report/[^"]+)"',
                upload.get_data(as_text=True),
            )
            self.assertIsNotNone(report_match)
            session_id = report_match.group(1).removeprefix("/report/")

            response = self.client.post(
                f"/summarize/{session_id}",
                data={
                    "api_key": "temporary-test-key",
                    "provider": "custom",
                    "base_url": "https://custom.example/v1",
                    "model": "custom-model",
                },
            )

        self.assertEqual(response.status_code, 200)
        generate_summary.assert_called_once()
        self.assertEqual(
            generate_summary.call_args.args[1:],
            (
                "temporary-test-key",
                "https://custom.example/v1",
                "custom-model",
            ),
        )

    def test_summary_endpoint_requires_api_key(self):
        source = Workbook()
        worksheet = source.active
        worksheet.append(["Naam"])
        worksheet.append(["Acme"])
        buffer = io.BytesIO()
        source.save(buffer)
        buffer.seek(0)

        upload = self.client.post(
            "/analyze",
            data={"file": (buffer, "relaties.xlsx")},
            content_type="multipart/form-data",
        )
        report_match = __import__("re").search(
            r'href="(/report/[^"]+)"',
            upload.get_data(as_text=True),
        )
        self.assertIsNotNone(report_match)
        session_id = report_match.group(1).removeprefix("/report/")
        response = self.client.post(
            f"/summarize/{session_id}",
            data={"provider": "openai", "model": "gpt-4o-mini"},
        )

        self.assertEqual(response.status_code, 400)
        self.assertIn(
            "Vul een geldige API-key in",
            response.get_data(as_text=True),
        )

    def test_summary_endpoint_persists_summary_when_database_is_enabled(self):
        session_id = "persisted-summary-test"
        session = {
            "id": session_id,
            "created": 1,
            "source": "unused.xlsx",
            "filename": "relaties.xlsx",
            "findings": [],
            "summary": [],
            "ai_summary": None,
        }
        with (
            patch("app._get_session", return_value=session),
            patch("app.database_enabled", return_value=True),
            patch("app.update_report_summary", return_value=True) as persist_summary,
            patch("app._generate_ai_summary", return_value="Samenvatting."),
        ):
            response = self.client.post(
                f"/summarize/{session_id}",
                data={
                    "api_key": "temporary-test-key",
                    "provider": "openai",
                    "model": "gpt-4o-mini",
                },
            )

        self.assertEqual(response.status_code, 200)
        persist_summary.assert_called_once_with(session_id, "Samenvatting.")

    def test_get_session_materializes_persisted_workbook_and_ai_summary(self):
        session_id = "persisted-session-test"
        persisted_session = {
            "id": session_id,
            "created": 1,
            "filename": "relaties.xlsx",
            "source_data": b"workbook-data",
            "findings": [],
            "summary": [],
            "ai_summary": "Bewaarde samenvatting.",
        }

        with tempfile.TemporaryDirectory() as temp_dir:
            with (
                patch("app._session_dir", Path(temp_dir)),
                patch("app.database_enabled", return_value=True),
                patch("app.cleanup_report_sessions"),
                patch(
                    "app.load_report_session",
                    return_value=persisted_session.copy(),
                ),
            ):
                session = webapp._get_session(session_id)
                self.assertEqual(session["id"], session_id)
                self.assertEqual(session["ai_summary"], "Bewaarde samenvatting.")
                self.assertEqual(
                    Path(session["source"]).read_bytes(),
                    b"workbook-data",
                )
            webapp._sessions.pop(session_id, None)

    def test_custom_provider_rejects_private_host(self):
        with self.assertRaisesRegex(ValueError, "publiek bereikbare"):
            webapp._validate_custom_base_url("https://127.0.0.1/v1")

    def test_custom_provider_accepts_public_https_host(self):
        public_address = (socket.AF_INET, socket.SOCK_STREAM, 6, "", ("8.8.8.8", 443))
        with patch("app.socket.getaddrinfo", return_value=[public_address]):
            base_url = webapp._validate_custom_base_url(
                "https://api.example.com/v1/"
            )
        self.assertEqual(base_url, "https://api.example.com/v1")


if __name__ == "__main__":
    unittest.main()
