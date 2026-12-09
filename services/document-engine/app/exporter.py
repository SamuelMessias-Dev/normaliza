import os
import shutil
import signal
import subprocess
from pathlib import Path
from uuid import uuid4

from pypdf import PdfReader

from .engine import PROFILE
from .package import DocumentError
from .render_validation import cache_toc, verify_pdf

TIMEOUT = int(os.getenv("PDF_TIMEOUT_SECONDS", "45"))


def stop(process):
    if process.poll() is None and os.name == "posix":
        try:
            os.killpg(process.pid, signal.SIGKILL)
        except ProcessLookupError:
            pass
    elif process.poll() is None:
        process.kill()
    process.wait()


def export_pdf(source: Path, report):
    pdf = render(source, report)
    reader = PdfReader(pdf)
    if not reader.pages:
        raise DocumentError("O PDF gerado não contém páginas.")
    report.pages = len(reader.pages)
    entries = verify_pdf(reader, report)
    if entries:
        cache_toc(source, entries)
        render(source, report)
        reopened = PdfReader(pdf)
        if len(reopened.pages) != report.pages or verify_pdf(reopened, report) != entries:
            raise DocumentError("O DOCX com o sumário atualizado não reproduziu a paginação validada.")
        report.changes.append("Sumário e paginação conferidos novamente após reabrir o DOCX final.")
    return pdf


def render(source: Path, report):
    office = os.getenv("SOFFICE_BIN") or shutil.which("libreoffice") or shutil.which("soffice")
    if not office:
        raise DocumentError("LibreOffice indisponível. Configure o conversor para gerar o PDF.")
    directory = source.parent
    profile = directory / "office"
    profile.joinpath("user").mkdir(parents=True, exist_ok=True)
    profile.joinpath("user/registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<oor:items xmlns:oor="http://openoffice.org/2001/registry">'
        '<item oor:path="/org.openoffice.Office.Common/Security/Scripting">'
        '<prop oor:name="MacroSecurityLevel" oor:op="fuse"><value>3</value></prop>'
        '</item></oor:items>'
    )
    base = [office, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--nologo",
            "--nodefault", "--norestore", "--nofirststartwizard"]
    pdf = source.with_suffix(".pdf")
    uno_python = os.getenv("UNO_PYTHON", "/usr/bin/python3")
    isolated_env = {
        "PATH": os.defpath, "HOME": str(directory), "TMPDIR": str(directory),
        "LANG": "C.UTF-8", "SAL_USE_VCLPLUGIN": "svp",
    }
    office_process = None
    process = None
    try:
        pdf.unlink(missing_ok=True)
        probe = subprocess.run([uno_python, "-c", "import uno"], capture_output=True, timeout=4) if Path(uno_python).is_file() else None
        if probe is not None and probe.returncode == 0:
            pipe = f"normaliza_{uuid4().hex}"
            office_process = subprocess.Popen(
                [*base, f"--accept=pipe,name={pipe};urp;StarOffice.ServiceManager"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=isolated_env, start_new_session=True,
            )
            command = [uno_python, str(Path(__file__).with_name("uno_export.py")), pipe, str(source), str(pdf),
                       (report.pagination or {}).get("font", ""), str(PROFILE["body_pt"])]
        else:
            command = [*base, "--convert-to", "pdf:writer_pdf_Export", "--outdir", str(directory), str(source)]
            report.limitations.append("UNO indisponível. Atualize manualmente os campos do sumário antes de usar o PDF.")
        process = subprocess.Popen(command, env=isolated_env, cwd=directory, start_new_session=True,
                                   stdout=subprocess.DEVNULL,
                                   stderr=subprocess.DEVNULL)
        process.communicate(timeout=TIMEOUT)
        if process.returncode or not pdf.is_file():
            raise DocumentError("O LibreOffice não conseguiu gerar o PDF.")
        return pdf
    except subprocess.TimeoutExpired as exc:
        raise DocumentError("A conversão para PDF excedeu o tempo limite.") from exc
    except (OSError, ValueError) as exc:
        if isinstance(exc, DocumentError):
            raise
        raise DocumentError("Falha ao gerar ou ler o PDF.") from exc
    finally:
        for child in (process, office_process):
            if child is not None:
                stop(child)
        shutil.rmtree(profile, ignore_errors=True)
