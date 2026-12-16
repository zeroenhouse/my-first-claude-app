FROM python:3.13-slim
WORKDIR /app
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY anylink ./anylink
COPY wsgi.py .
RUN useradd -m app && mkdir -p /data && chown app /data
USER app
ENV ANYLINK_DB=/data/anylink.sqlite3 PORT=8000
EXPOSE 8000
CMD ["sh", "-c", "gunicorn -w 2 -b 0.0.0.0:${PORT} --access-logfile - wsgi:app"]
