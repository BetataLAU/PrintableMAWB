FROM node:22-alpine

WORKDIR /app

ENV NODE_ENV=production \
    PORT=8080 \
    DATA_DIR=/data

COPY package.json package-lock.json ./
RUN npm ci

COPY tsconfig.json vite.config.ts index.html ./
COPY CHANGELOG.md README.md ./
COPY src ./src
COPY scripts ./scripts
COPY assets ./assets

RUN npm run build

EXPOSE 8080
VOLUME ["/data"]

CMD ["npx", "tsx", "src/server/index.ts"]
