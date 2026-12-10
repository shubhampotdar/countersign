# syntax=docker/dockerfile:1
#
# Countersign as a container image (D25): built in one stage, run in another as the
# unprivileged `node` user, with all data in one volume, /data.
#
#   docker build -t countersign .
#   docker run -d -p 127.0.0.1:4300:4300 -v countersign-data:/data \
#     -e COUNTERSIGN_BASE_URL=https://countersign.example.com countersign
#
# Or `docker compose up -d` with docker-compose.yml. docs/self-hosting.md has the rest.
# This file was written and checked (tests/server/packaging.test.ts) on a machine without
# Docker: the steps it runs were run there without a container, but the image itself was not
# built there.

ARG NODE_IMAGE=node:22-bookworm-slim

# ---- build: the web app and the server bundles, into dist/
FROM ${NODE_IMAGE} AS build
WORKDIR /app
COPY package.json package-lock.json ./
RUN npm ci --no-audit --no-fund
COPY . .
RUN npm run build

# ---- run
FROM ${NODE_IMAGE}
WORKDIR /app
ENV NODE_ENV=production \
    NODE_OPTIONS="--disable-warning=ExperimentalWarning --expose-gc" \
    COUNTERSIGN_DATA=/data \
    COUNTERSIGN_HOST=0.0.0.0 \
    COUNTERSIGN_PORT=4300 \
    COUNTERSIGN_DIST=/app/dist/web

# Everything is bundled except the worker pool, which finds its own files: the version is the
# one package-lock.json holds (a test checks they agree).
RUN npm install --no-save --no-audit --no-fund --omit=dev piscina@5.4.0 \
    && npm cache clean --force

COPY --from=build /app/dist/web ./dist/web
COPY --from=build /app/dist/server ./dist/server
COPY package.json ./
COPY examples ./examples

# `countersign <command>` inside the container: backup, restore, user, migrate
RUN printf '#!/bin/sh\nexec node /app/dist/server/countersign.js "$@"\n' > /usr/local/bin/countersign \
    && chmod 755 /usr/local/bin/countersign \
    && mkdir -p /data && chown node:node /data

USER node
VOLUME ["/data"]
EXPOSE 4300

# /healthz answers while the process is up; it is exempt from the Host check
HEALTHCHECK --interval=30s --timeout=5s --start-period=20s --retries=3 \
    CMD ["node", "-e", "fetch('http://127.0.0.1:' + (process.env.COUNTERSIGN_PORT || 4300) + '/healthz').then((r) => process.exit(r.ok ? 0 : 1), () => process.exit(1))"]

# The server drains requests on SIGTERM, within COUNTERSIGN_SHUTDOWN_SECONDS (30)
STOPSIGNAL SIGTERM
CMD ["node", "/app/dist/server/countersign.js", "serve"]
