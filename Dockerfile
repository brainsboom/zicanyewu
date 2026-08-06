FROM python:3.12-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY app.py index.html ./
COPY ["上传模版.xlsx", "./上传模版.xlsx"]

ENV DATA_DIR=/data
ENV PORT=8001

VOLUME ["/data"]
EXPOSE 8001

HEALTHCHECK --interval=20s --timeout=5s --start-period=20s --retries=5 \
  CMD python -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8001/api/auth/me', timeout=3)"

CMD ["gunicorn", "--bind", "0.0.0.0:8001", "--workers", "1", "--threads", "8", "--timeout", "120", "app:app"]
