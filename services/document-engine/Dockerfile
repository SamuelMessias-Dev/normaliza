# syntax=docker/dockerfile:1
FROM python:3.12-slim-bookworm
WORKDIR /app
RUN --mount=type=bind,source=.,target=/build,readonly \
    --mount=type=secret,id=proxy_ca \
    apt-get update \
    && apt-get install -y --no-install-recommends libreoffice-writer python3-uno fonts-liberation \
    && rm -rf /var/lib/apt/lists/* \
    && if [ -f /run/secrets/proxy_ca ]; then export PIP_CERT=/run/secrets/proxy_ca; fi \
    && pip install --no-cache-dir -r /build/services/document-engine/requirements.txt \
    && cp -r /build/services/document-engine/app /app/app \
    && cp -r /build/config /app/config \
    && useradd --uid 10001 --no-log-init --create-home engine \
    && chown -R engine:engine /app
USER engine
ENV RULES_DIR=/app/config/rules DATA_DIR=/tmp/normaliza PYTHONDONTWRITEBYTECODE=1
EXPOSE 8000
CMD ["uvicorn","app.api:app","--host","0.0.0.0","--port","8000","--no-access-log"]
