# Build from the repository root: docker build -f deploy/Dockerfile --build-arg PUBLIC_URL=https://mail.example.org .
FROM --platform=$BUILDPLATFORM node:22-bookworm-slim AS build
WORKDIR /src
COPY . .
ENV ELECTRON_SKIP_BINARY_DOWNLOAD=1
RUN npm ci --no-audit --no-fund
ARG PUBLIC_URL
RUN test -n "$PUBLIC_URL" \
 && npm run build -w @ultrahuman/server \
 && VITE_ULTRAHUMAN_SERVER_URL="$PUBLIC_URL" npm run build -w @ultrahuman/web

# Native modules must match the target platform, so runtime packages install there.
FROM node:22-bookworm-slim AS deps
WORKDIR /app
COPY . .
RUN npm ci --omit=dev -w @ultrahuman/server --no-audit --no-fund

FROM node:22-bookworm-slim
WORKDIR /app
ENV NODE_ENV=production ULTRAHUMAN_DATA_DIR=/data ULTRAHUMAN_WEB_DIR=/app/web
COPY --from=deps /app/node_modules ./node_modules
COPY --from=deps /app/packages/core ./packages/core
COPY --from=deps /app/apps/server/package.json ./apps/server/package.json
COPY --from=build /src/apps/server/dist ./apps/server/dist
COPY --from=build /src/apps/web/dist ./web
RUN mkdir -m 700 /data && chown node:node /data
USER node
VOLUME /data
HEALTHCHECK --interval=60s --timeout=5s --start-period=30s CMD ["node", "-e", "fetch('http://127.0.0.1:7777/api/health').then(r=>process.exit(r.ok?0:1),()=>process.exit(1))"]
CMD ["node", "apps/server/dist/index.js"]
