FROM python:3.13-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DATA_DIR=/data \
    HOST=0.0.0.0 \
    PORT=8000 \
    REQUIRE_AUTH=1

WORKDIR /app

COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt \
    && addgroup --system --gid 10001 app \
    && adduser --system --uid 10001 --ingroup app --no-create-home --disabled-password app \
    && install -d -o app -g app /data

COPY --chown=app:app server.py database.sql ensayo.html dashboard.html ./

USER 10001:10001
EXPOSE 8000

CMD ["python", "server.py"]