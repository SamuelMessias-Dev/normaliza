"""Run the upload-to-download workflow against the real Next.js and FastAPI services."""
import argparse
import re
from pathlib import Path
from zipfile import ZipFile

from playwright.sync_api import expect, sync_playwright
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parents[1]


def check(url, browser_path, screenshots):
    with sync_playwright() as driver:
        browser = driver.chromium.launch(executable_path=browser_path, args=["--no-sandbox"])
        page = browser.new_page(viewport={"width": 1440, "height": 900}, accept_downloads=True)
        page.goto(url)
        expect(page.get_by_role("heading", name=re.compile("Você escreve"))).to_be_visible()
        if screenshots:
            page.screenshot(path=screenshots / "inicio.png", full_page=True)
        page.locator('input[type="file"]').set_input_files(ROOT / "samples/originais/02-hierarquia.docx")
        page.get_by_role("button", name="Iniciar normalização").click()
        expect(page.get_by_role("heading", name="Configure seu documento")).to_be_visible()
        page.get_by_label("Fonte", exact=True).select_option("Arial")
        page.get_by_label("Nome dos autores").fill("Autora Fictícia")
        page.get_by_label("Título do trabalho").fill("Organização de acervos")
        page.get_by_label("Cidade", exact=True).fill("Cidade Modelo")
        page.get_by_label("Ano", exact=True).fill("2026")
        page.get_by_label("Gerar capa", exact=True).check()
        page.get_by_label("Gerar folha de rosto").check()
        page.get_by_label("Gerar sumário").check()
        page.get_by_role("button", name="Formatar documento").click()
        expect(page.get_by_role("heading", name="Seu documento está pronto")).to_be_visible(timeout=70_000)
        expect(page.get_by_text(re.compile("Integridade verificada"))).to_be_visible()
        expect(page.get_by_title("Prévia do documento formatado")).to_be_visible()
        preview = page.locator("iframe").get_attribute("src").split("#")[0]
        response = page.request.get(f"{url.rstrip('/')}{preview}")
        assert response.ok and response.body().startswith(b"%PDF-")
        if screenshots:
            page.screenshot(path=screenshots / "resultado.png", full_page=True)
        with page.expect_download() as download:
            page.get_by_role("link", name="Baixar DOCX").click()
        path = download.value.path()
        with ZipFile(path) as document:
            xml = document.read("word/document.xml").decode()
            assert "Arial" in xml and "Autora Fictícia" in xml
            assert "TOC" in xml
        with page.expect_download() as download:
            page.get_by_role("link", name="Baixar PDF").click()
        pages = PdfReader(download.value.path()).pages
        assert len(pages) >= 4
        assert "SUMÁRIO" in pages[2].extract_text()
        assert "Procedimento" in pages[2].extract_text(), "O sumário PDF não contém a subseção"
        assert "1 INTRODUÇÃO" in pages[3].extract_text()
        page.get_by_role("button", name="Formatar outro documento").click()
        expect(page.get_by_role("heading", name="Envie seu documento")).to_be_visible()
        assert page.request.get(f"{url.rstrip('/')}{preview}").status == 404
        page.set_viewport_size({"width": 390, "height": 844})
        expect(page.get_by_role("button", name="Iniciar normalização")).to_be_visible()
        assert page.evaluate("document.documentElement.scrollWidth === innerWidth")
        if screenshots:
            page.screenshot(path=screenshots / "mobile.png", full_page=True)
        browser.close()
        print("Fluxo Chromium aprovado: upload, configuração, sumário PDF, prévia, dois downloads, exclusão e largura móvel.")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--url", default="http://127.0.0.1:3000")
    parser.add_argument("--chromium", help="Executável de um Chromium já instalado")
    parser.add_argument("--screenshots", type=Path)
    args = parser.parse_args()
    if args.screenshots:
        args.screenshots.mkdir(parents=True, exist_ok=True)
    check(args.url, args.chromium, args.screenshots)
