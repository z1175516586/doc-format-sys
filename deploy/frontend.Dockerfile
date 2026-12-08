FROM node:22-bookworm-slim AS build

WORKDIR /build
COPY frontend/package.json frontend/package-lock.json ./
RUN npm ci --no-audit --no-fund
COPY frontend/ ./
RUN npm run build

FROM nginx:stable-alpine
COPY deploy/nginx.conf /etc/nginx/conf.d/default.conf
COPY --from=build /build/dist/ /usr/share/nginx/html/

HEALTHCHECK --interval=5s --timeout=4s --start-period=5s --retries=12 \
    CMD wget -q -T 3 -O /dev/null http://127.0.0.1/ \
    && wget -q -T 3 -O /dev/null http://127.0.0.1/api/v1/health
