import os
import time
import unittest
from io import BytesIO
from unittest.mock import patch

import httpx
from docx import Document
from fastapi.testclient import TestClient
from pypdf import PdfReader

from app import api
from scripts.make_samples import ROOT


class ApiTests(unittest.TestCase):
    def test_invalid_inputs_and_expires(self):
        with TestClient(api.app) as client:
            endpoint = "/api/v1/documents"
            self.assertEqual(client.post(endpoint, files={"file": ("texto.pdf", b"bad")}).status_code, 415)
            self.assertEqual(client.post(endpoint, files={"file": ("texto.docx", b"bad")}).status_code, 422)
            self.assertEqual(client.post(endpoint, headers={"Content-Length": str(api.MAX_UPLOAD * 2)}).status_code, 413)
            source = ROOT / "originais/01-simples.docx"
            result = client.post(endpoint, files={"file": (source.name, source.read_bytes())})
            self.assertEqual(result.status_code, 201)
            identifier = result.json()["id"]
            self.assertEqual(client.post(f"{endpoint}/{identifier}/normalize", json={"cover": True}).status_code, 422)
            self.assertTrue((api.DATA / identifier / "original.docx").exists())
            with patch("app.api.monotonic", return_value=api.jobs[identifier].expires + 1):
                self.assertEqual(client.get(f"{endpoint}/{identifier}/status").status_code, 404)
            self.assertFalse((api.DATA / identifier).exists())

    @unittest.skipUnless(os.getenv("NORMALIZA_TEST_API"), "Requer uma instância real do motor com LibreOffice")
    def test_live_upload_render_download_and_session_isolation(self):
        origin = os.environ["NORMALIZA_TEST_API"]
        with httpx.Client(base_url=origin, trust_env=False) as client, httpx.Client(base_url=origin, trust_env=False) as foreign:
            self.assertTrue(client.get("/api/v1/profiles").raise_for_status().json()[0]["fonts"])
            source = ROOT / "originais/04-imagens-tabelas.docx"
            result = client.post("/api/v1/documents", files={"file": (source.name, source.read_bytes())})
            result.raise_for_status()
            self.assertIn("HttpOnly", result.headers["set-cookie"])
            base = f"/api/v1/documents/{result.json()['id']}"
            self.assertEqual(foreign.get(f"{base}/status").status_code, 404)
            self.assertEqual(client.get(f"{base}/download/docx").status_code, 409)
            self.assertEqual(client.post(f"{base}/normalize", json={"font": "Arial"}).status_code, 202)
            self.assertEqual(client.post(f"{base}/normalize", json={}).status_code, 409)
            deadline = time.monotonic() + 60
            while time.monotonic() < deadline:
                stage = client.get(f"{base}/status").raise_for_status().json()["status"]
                if stage in {"completed", "failed"}:
                    break
                time.sleep(.25)
            report = client.get(f"{base}/report").raise_for_status().json()
            self.assertEqual(report["status"], "completed", report["message"])
            self.assertTrue(report["integrity"]["passed"])
            docx = client.get(f"{base}/download/docx").raise_for_status()
            self.assertIn("attachment", docx.headers["content-disposition"])
            document = Document(BytesIO(docx.content))
            self.assertEqual(document.paragraphs[1].runs[0].font.name, "Arial")
            self.assertEqual(len(document.tables), 1)
            pdf = client.get(f"{base}/preview").raise_for_status()
            self.assertIn("inline", pdf.headers["content-disposition"])
            self.assertEqual(len(PdfReader(BytesIO(pdf.content)).pages), report["pages"])
            self.assertEqual(client.get(f"{base}/preview", headers={"Range": "bytes=0-4"}).content, b"%PDF-")
            self.assertEqual(foreign.delete(base).status_code, 404)
            self.assertEqual(client.delete(base).status_code, 204)
            self.assertEqual(client.get(f"{base}/download/pdf").status_code, 404)


if __name__ == "__main__":
    unittest.main()
