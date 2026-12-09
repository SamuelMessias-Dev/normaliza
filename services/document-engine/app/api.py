import asyncio
import hashlib
import hmac
import logging
import os
import re
import secrets
import shutil
from concurrent.futures import ThreadPoolExecutor
from contextlib import asynccontextmanager
from dataclasses import dataclass
from pathlib import Path
from threading import RLock
from time import monotonic

from docx import Document
from fastapi import Cookie, FastAPI, File, HTTPException, Response, UploadFile
from fastapi.exceptions import RequestValidationError
from fastapi.responses import FileResponse, JSONResponse
from starlette.datastructures import Headers

from .engine import PROFILE, normalize
from .exporter import export_pdf
from .models import Options, Report, Stage, Status
from .package import DocumentError, MAX_UPLOAD, validate_docx
from .structure import MetadataContext, extract, resolve_metadata

DATA = Path(os.getenv("DATA_DIR", "/tmp/normaliza")).resolve()
TTL = int(os.getenv("DOCUMENT_TTL_SECONDS", "3600"))
CAPACITY = int(os.getenv("MAX_JOBS", "12"))
COOKIE = "normaliza_session"
ACTIVE = {Stage.QUEUED, Stage.VALIDATING, Stage.CLASSIFYING, Stage.FORMATTING, Stage.VERIFYING, Stage.EXPORTING}
IDENTIFIER = re.compile(r"[a-f0-9]{32}")
TOKEN = re.compile(r"[a-zA-Z0-9_-]{43}")
LOG = logging.getLogger("normaliza")
lock = RLock()


@dataclass
class Job:
    directory: Path
    owner: bytes
    expires: float
    report: Report
    status: Stage = Stage.UPLOADED
    message: str | None = None
    readers: int = 0
    receiving: bool = True
    source: MetadataContext | None = None


jobs: dict[str, Job] = {}


def purge():
    with lock:
        for identifier, job in list(jobs.items()):
            if job.expires <= monotonic() and job.status not in ACTIVE and not job.readers and not job.receiving:
                shutil.rmtree(job.directory, ignore_errors=True)
                del jobs[identifier]


async def cleanup():
    while True:
        await asyncio.sleep(min(TTL, 60))
        await asyncio.to_thread(purge)


@asynccontextmanager
async def lifespan(app):
    DATA.mkdir(mode=0o700, parents=True, exist_ok=True)
    for path in DATA.iterdir():
        if IDENTIFIER.fullmatch(path.name) and path.is_dir() and not path.is_symlink():
            shutil.rmtree(path)
    app.state.worker = ThreadPoolExecutor(max_workers=1, thread_name_prefix="document")
    janitor = asyncio.create_task(cleanup())
    try:
        yield
    finally:
        janitor.cancel()
        await asyncio.gather(janitor, return_exceptions=True)
        await asyncio.to_thread(app.state.worker.shutdown, wait=True)
        with lock:
            for job in jobs.values():
                shutil.rmtree(job.directory, ignore_errors=True)
            jobs.clear()


class LimitDocuments:
    def __init__(self, app):
        self.app = app

    async def __call__(self, scope, receive, send):
        if scope["type"] != "http" or not scope["path"].startswith("/api/v1/documents"):
            await self.app(scope, receive, send)
            return
        limit = MAX_UPLOAD + 64 * 1024 if scope["path"] == "/api/v1/documents" else 32 * 1024
        size = Headers(scope=scope).get("content-length", "0")
        if not size.isdecimal() or int(size) > limit:
            await JSONResponse({"detail": "A solicitação excede o limite permitido."},
                               status_code=413)(scope, receive, send)
            return
        received = 0

        async def bounded_receive():
            nonlocal received
            message = await receive()
            received += len(message.get("body", b""))
            if received > limit:
                raise HTTPException(413, "A solicitação excede o limite permitido.")
            return message

        async def no_cache(message):
            if message["type"] == "http.response.start":
                message["headers"] = [header for header in message.get("headers", [])
                                      if header[0] != b"cache-control"]
                message["headers"].append((b"cache-control", b"private, no-store"))
            await send(message)

        await self.app(scope, bounded_receive, no_cache)


app = FastAPI(title="Normaliza • Motor de documentos", version="1.0.0", lifespan=lifespan)
app.add_middleware(LimitDocuments)


@app.exception_handler(RequestValidationError)
async def invalid_request(_request, exc):
    return JSONResponse(status_code=422, content={"detail": "Revise os dados informados.", "errors": [
        {"field": ".".join(map(str, item["loc"])), "message": item["msg"]} for item in exc.errors()
    ]})


def digest(token):
    return hashlib.sha256(token.encode()).digest()


def lookup(identifier, cookie):
    purge()
    job = jobs.get(identifier)
    if not job or not cookie or not TOKEN.fullmatch(cookie) or not hmac.compare_digest(job.owner, digest(cookie)):
        raise HTTPException(404, "Documento indisponível ou sessão expirada.")
    return job


@app.get("/health")
def health():
    return {"status": "ok"}


@app.get("/api/v1/profiles")
def profiles():
    return [{**PROFILE, "max_upload_bytes": MAX_UPLOAD}]


@app.post("/api/v1/documents", response_model=Status, status_code=201)
def upload(response: Response, file: UploadFile = File(...), normaliza_session: str | None = Cookie(None)):
    if not file.filename or not file.filename.lower().endswith(".docx"):
        raise HTTPException(415, "Envie um arquivo Word no formato .docx.")
    token = normaliza_session if normaliza_session and TOKEN.fullmatch(normaliza_session) else secrets.token_urlsafe(32)
    identifier = secrets.token_hex(16)
    directory = DATA / identifier
    with lock:
        purge()
        if len(jobs) >= CAPACITY:
            raise HTTPException(429, "A fila local está cheia. Tente novamente em instantes.")
        directory.mkdir(mode=0o700)
        job = Job(directory, digest(token), monotonic() + TTL,
                  Report(id=identifier, status=Stage.UPLOADED, profile=PROFILE["id"], version=PROFILE["version"]))
        jobs[identifier] = job
    try:
        total = 0
        with (directory / "original.docx").open("wb") as destination:
            while chunk := file.file.read(128 * 1024):
                total += len(chunk)
                if total > MAX_UPLOAD:
                    raise HTTPException(413, "O arquivo excede o limite de upload.")
                destination.write(chunk)
        validate_docx(directory / "original.docx")
        try:
            source = extract(Document(directory / "original.docx")).metadata_context()
        except (KeyError, TypeError, ValueError) as exc:
            raise DocumentError("Não foi possível interpretar o conteúdo acadêmico do DOCX.") from exc
    except BaseException as exc:
        with lock:
            jobs.pop(identifier, None)
            shutil.rmtree(directory, ignore_errors=True)
        if isinstance(exc, DocumentError):
            raise HTTPException(422, str(exc)) from exc
        raise
    with lock:
        job.source = source
        job.receiving = False
        job.expires = monotonic() + TTL
    response.set_cookie(COOKIE, token, httponly=True, samesite="strict",
                        secure=os.getenv("COOKIE_SECURE", "false").lower() == "true", max_age=TTL * 2)
    return Status(id=identifier, status=Stage.UPLOADED,
                  metadata={k:v for k,v in source.metadata.model_dump().items() if v})


def run(job, options):
    started = monotonic()
    report = job.report

    def progress(stage):
        with lock:
            job.status = Stage(stage)

    try:
        original = job.directory / "original.docx"
        progress(Stage.VALIDATING)
        validate_docx(original)
        result = normalize(original, job.directory, options, report, progress)
        progress(Stage.EXPORTING)
        export_pdf(result, report)
        final, message = Stage.COMPLETED, None
    except DocumentError as exc:
        final, message = Stage.FAILED, str(exc)
    except Exception as exc:
        LOG.error("Processamento interrompido (%s)", type(exc).__name__)
        final, message = Stage.FAILED, "Ocorreu uma falha inesperada durante o processamento."
    with lock:
        if final == Stage.FAILED:
            for name in ("normalizado.docx", "normalizado.pdf"):
                (job.directory / name).unlink(missing_ok=True)
        report.elapsed_seconds = round(monotonic() - started, 3)
        report.status = job.status = final
        report.message = job.message = message
        job.expires = monotonic() + TTL


@app.post("/api/v1/documents/{identifier}/normalize", response_model=Status, status_code=202)
def start(identifier: str, options: Options, normaliza_session: str | None = Cookie(None)):
    with lock:
        job = lookup(identifier, normaliza_session)
        if options.font not in PROFILE["fonts"]:
            raise HTTPException(422, "Fonte indisponível no perfil.")
        if job.status != Stage.UPLOADED:
            raise HTTPException(409, "O documento já foi enviado para processamento.")
        if job.source is None:
            raise HTTPException(409, "Os dados do documento ainda estão sendo identificados.")
        try:
            resolve_metadata(job.source, options)
        except DocumentError as exc:
            raise HTTPException(422, str(exc)) from exc
        job.status = Stage.QUEUED
        app.state.worker.submit(run, job, options)
        return Status(id=identifier, status=Stage.QUEUED)


@app.get("/api/v1/documents/{identifier}/status", response_model=Status)
def status(identifier: str, normaliza_session: str | None = Cookie(None)):
    with lock:
        job = lookup(identifier, normaliza_session)
        return Status(id=identifier, status=job.status, message=job.message)


@app.get("/api/v1/documents/{identifier}/report", response_model=Report)
def report(identifier: str, normaliza_session: str | None = Cookie(None)):
    with lock:
        job = lookup(identifier, normaliza_session)
        if job.status not in {Stage.COMPLETED, Stage.FAILED}:
            raise HTTPException(409, "Relatório ainda indisponível.")
        return job.report


def file_response(identifier, cookie, extension, disposition):
    from starlette.background import BackgroundTask

    with lock:
        job = lookup(identifier, cookie)
        if job.status != Stage.COMPLETED:
            raise HTTPException(409, "Arquivo ainda indisponível.")
        job.readers += 1

    def release():
        with lock:
            job.readers -= 1

    content_type = ("application/pdf" if extension == "pdf"
                    else "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
    return FileResponse(job.directory / f"normalizado.{extension}", media_type=content_type,
                        filename=f"normalizado.{extension}", content_disposition_type=disposition,
                        headers={"Cache-Control": "private, no-store", "X-Content-Type-Options": "nosniff"},
                        background=BackgroundTask(release))


@app.get("/api/v1/documents/{identifier}/preview")
def preview(identifier: str, normaliza_session: str | None = Cookie(None)):
    return file_response(identifier, normaliza_session, "pdf", "inline")


@app.get("/api/v1/documents/{identifier}/download/{extension}")
def download(identifier: str, extension: str, normaliza_session: str | None = Cookie(None)):
    if extension not in {"docx", "pdf"}:
        raise HTTPException(404, "Formato indisponível.")
    return file_response(identifier, normaliza_session, extension, "attachment")


@app.delete("/api/v1/documents/{identifier}", status_code=204)
def delete(identifier: str, normaliza_session: str | None = Cookie(None)):
    with lock:
        job = lookup(identifier, normaliza_session)
        if job.status in ACTIVE or job.readers:
            raise HTTPException(409, "Aguarde o processamento ou o download antes de excluir.")
        shutil.rmtree(job.directory)
        del jobs[identifier]
    return Response(status_code=204)
