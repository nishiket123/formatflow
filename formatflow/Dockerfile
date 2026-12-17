FROM python:3.12-slim-bookworm

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1 \
    HOME=/home/formatflow \
    FORMATFLOW_TEMP_DIR=/var/lib/formatflow

WORKDIR /app

RUN apt-get update \
    && apt-get install -y --no-install-recommends \
        ca-certificates \
        fonts-dejavu-core \
        fonts-liberation \
        libreoffice-writer \
    && rm -rf /var/lib/apt/lists/*

COPY backend/requirements.txt ./backend/requirements.txt
RUN python -m pip install --no-cache-dir -r backend/requirements.txt

COPY backend/ ./backend/
COPY frontend/ ./frontend/
COPY googleb0606aacb1a6286c.html ./googleb0606aacb1a6286c.html

RUN groupadd --system --gid 10001 formatflow \
    && useradd --system --uid 10001 --gid formatflow \
        --create-home --home-dir /home/formatflow formatflow \
    && mkdir -p "${FORMATFLOW_TEMP_DIR}" \
    && chown -R 10001:10001 /home/formatflow "${FORMATFLOW_TEMP_DIR}"

USER 10001:10001

EXPOSE 8000

HEALTHCHECK --interval=30s --timeout=5s --start-period=60s --retries=3 \
    CMD python -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8000/health/ready', timeout=4).read()"

CMD ["waitress-serve", "--listen=0.0.0.0:8000", "backend.main:app"]
