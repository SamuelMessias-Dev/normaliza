# syntax=docker/dockerfile:1
FROM node:22-bookworm-slim AS build
WORKDIR /app
ENV NEXT_TELEMETRY_DISABLED=1
RUN --mount=type=bind,source=.,target=/src,readonly \
    --mount=type=secret,id=proxy_ca \
    --mount=type=tmpfs,target=/root/.npm \
    cp -r /src/. /app/ \
    && if [ -f /run/secrets/proxy_ca ]; then export NODE_EXTRA_CA_CERTS=/run/secrets/proxy_ca; fi \
    && npm ci \
    && npm run build \
    && cp -r .next/static .next/standalone/.next/static \
    && mv .next/standalone /release \
    && rm -rf /app
FROM node:22-bookworm-slim
ENV NODE_ENV=production NEXT_TELEMETRY_DISABLED=1 HOSTNAME=0.0.0.0 PORT=3000
COPY --from=build --chown=node:node /release /app
WORKDIR /app
USER node
EXPOSE 3000
CMD ["node", "server.js"]
