FROM node:24-alpine

WORKDIR /app

COPY package.json package-lock.json ./
RUN npm ci --omit=dev

COPY src ./src

RUN addgroup -S mcp && adduser -S mcp -G mcp
USER mcp

HEALTHCHECK --interval=30s --timeout=5s --start-period=5s --retries=3 \
  CMD node --check /app/src/index.js || exit 1

CMD ["npm", "start"]
