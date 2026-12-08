# HTTP mode (mstodo-http) for Azure Container Apps.
# Build:  az acr build -r <acr> -t mstodo-mcp:<tag> .
# Runs as the unprivileged "node" user on port 3100. Sign-ins are kept in MSTODO_HTTP_STORE,
# which should be a mounted volume (Azure Files) so they survive restarts and scale-to-zero.

FROM node:24.22.3-slim AS build
WORKDIR /app
RUN corepack enable
COPY package.json pnpm-lock.yaml pnpm-workspace.yaml ./
RUN CI=true pnpm install --frozen-lockfile
COPY . .
RUN pnpm run build && CI=true pnpm prune --prod

FROM node:24.22.3-slim
ENV NODE_ENV=production \
    MSTODO_HTTP_HOST=0.0.0.0 \
    MSTODO_HTTP_PORT=3100 \
    MSTODO_HTTP_STORE=/data/http-store
WORKDIR /app
COPY --from=build --chown=node:node /app/package.json ./
COPY --from=build --chown=node:node /app/node_modules ./node_modules
COPY --from=build --chown=node:node /app/dist ./dist
RUN mkdir -p /data/http-store && chown -R node:node /data
USER node
EXPOSE 3100
CMD ["node", "dist/http.js"]
