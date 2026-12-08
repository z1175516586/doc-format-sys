FROM python:3.11-slim-bookworm

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DFS_LAYOUT_ENGINE=libreoffice \
    DFS_DATA_DIR=/var/lib/doc-format-sys/data \
    DFS_TEMPLATE_DIR=/var/lib/doc-format-sys/templates \
    DFS_LOG_DIR=/var/lib/doc-format-sys/logs

RUN sed -i 's|http://deb.debian.org|https://deb.debian.org|g' /etc/apt/sources.list.d/debian.sources \
    && apt-get -o APT::Update::Error-Mode=any update \
    && apt-get install -y --no-install-recommends \
        fontconfig fonts-liberation fonts-noto-cjk libreoffice-writer python3-uno \
    && rm -rf /var/lib/apt/lists/* \
    && /usr/bin/python3 -c 'import uno'

WORKDIR /app
COPY backend/requirements.txt .
RUN python -m pip install --no-cache-dir -r requirements.txt

RUN useradd --create-home --uid 10001 --user-group dfs \
    && mkdir -p "$DFS_DATA_DIR" "$DFS_TEMPLATE_DIR" "$DFS_LOG_DIR" \
    && chown -R dfs:dfs /var/lib/doc-format-sys

COPY backend/app ./app
COPY backend/config ./config
COPY backend/resources ./resources
COPY backend/scripts/refresh_fields.py ./scripts/refresh_fields.py

USER dfs
ENV HOME=/home/dfs

EXPOSE 8010
HEALTHCHECK --interval=5s --timeout=4s --start-period=10s --retries=10 \
    CMD ["python", "-c", "import json, urllib.request; health = json.load(urllib.request.urlopen('http://127.0.0.1:8010/api/v1/health', timeout=3)); assert health['status'] == 'ok' and health['engine']['available'] and health['engine']['refresh_fields']"]
CMD ["python", "-m", "uvicorn", "app.main:app", "--host", "0.0.0.0", "--port", "8010", "--workers", "1"]
