FROM node:24.14.0-bookworm-slim AS build
WORKDIR /app
COPY . .
RUN --mount=type=cache,target=/root/.npm \
    npm ci && npm run build && npm prune --omit=dev \
    && mkdir -p /runtime/scripts \
    && mv build node_modules package.json drizzle /runtime/ \
    && cp scripts/migrate.js /runtime/scripts/

FROM node:24.14.0-bookworm-slim
WORKDIR /app
ENV NODE_ENV=production HOST=0.0.0.0 PORT=3000
COPY --from=build --chown=node:node /runtime/ ./
USER node
CMD ["node", "build"]
