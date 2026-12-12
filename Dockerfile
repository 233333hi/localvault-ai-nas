# Multi-arch (linux/arm64 + linux/amd64) lightweight UGREEN AI NAS container (<150 MB RSS)
FROM python:3.13-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    LOCALVAULT_HOST=0.0.0.0 \
    LOCALVAULT_PORT=8410 \
    LOCALVAULT_DATA_ROOT=/data \
    LOCALVAULT_OFFLINE_ONLY=true

WORKDIR /app

COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r /app/requirements.txt

COPY localvault/ /app/localvault/
COPY samples/ /app/samples/

RUN useradd --create-home --shell /usr/sbin/nologin nasuser \
    && mkdir -p /data/inbox/contracts /data/inbox/resumes /data/inbox/reimburse /data/inbox/redact /data/inbox/bonus_tax /data/inbox/quote /data/inbox/invoice /data/inbox/docs /data/inbox/tables \
                /data/outbox /data/processed /data/intel /data/state \
    && chown -R nasuser:nasuser /app /data

USER nasuser
EXPOSE 8410

VOLUME ["/data/inbox", "/data/outbox", "/data/processed", "/data/intel", "/data/state"]

HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 \
  CMD python -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8410/health', timeout=3)"

ENTRYPOINT ["python", "-m", "localvault.nas_app"]
