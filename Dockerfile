# syntax=docker/dockerfile:1

FROM node:22-slim AS builder
WORKDIR /app

COPY package.json tsconfig.json ./
RUN npm install --no-audit --no-fund

COPY src ./src
RUN npm run build

FROM node:22-slim AS runtime
WORKDIR /app

ENV NODE_ENV=production \
    MEMORY_SERVER_HOST=0.0.0.0 \
    MEMORY_SERVER_PORT=8787 \
    CONNECTOR_HOST=0.0.0.0 \
    CONNECTOR_PORT=8790

# Zero runtime npm dependencies: only package.json (ESM type) and compiled dist/ are needed.
COPY --from=builder /app/package.json ./package.json
COPY --from=builder /app/dist ./dist

RUN mkdir -p /app/data && chown -R node:node /app
USER node

EXPOSE 8787 8790

# Run either `federated-server` (Direction B, default) or `worker` (Direction A).
# Examples:
#   docker run --env-file .env -p 8790:8790 <image> federated-server
#   docker run --env-file .env -p 8787:8787 <image> worker
ENTRYPOINT ["/bin/sh", "-c", "case \"$1\" in worker) shift; exec node dist/src/memory-worker.js \"$@\" ;; federated-server) shift; exec node dist/src/federated-mcp-server.js \"$@\" ;; *) exec node \"$@\" ;; esac", "--"]
CMD ["federated-server"]
