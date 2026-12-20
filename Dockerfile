# Multi-stage build for Excel MCP Server (stdio transport)
FROM node:20-alpine AS builder

WORKDIR /app

COPY package.json package-lock.json tsconfig.json ./
RUN npm ci

COPY src ./src
RUN npm run build

FROM node:20-alpine AS runner

WORKDIR /app

ENV NODE_ENV=production
ENV MCP_LOG_LEVEL=warn
ENV MCP_TOOL_PROFILE=minimal

COPY package.json package-lock.json ./
RUN npm ci --omit=dev && npm cache clean --force

COPY --from=builder /app/dist ./dist

# Run as non-root user for container security
USER node

ENTRYPOINT ["node", "dist/index.js"]
