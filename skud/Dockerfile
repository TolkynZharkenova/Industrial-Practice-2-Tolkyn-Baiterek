FROM python:3.11-slim

WORKDIR /app

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1

RUN apt-get update && apt-get install -y --no-install-recommends \
    gcc \
    libpq-dev \
    && rm -rf /var/lib/apt/lists/*

# RUN apt-get update \
#    && apt-get install -y --no-install-recommends gcc libpq-dev \
#    && pip install --no-cache-dir -r requirements.txt \
#    && apt-get purge -y gcc \
#    && apt-get autoremove -y \
#    && rm -rf /var/lib/apt/lists/*


COPY requirements.txt .

RUN pip install --no-cache-dir -r requirements.txt

COPY . /app

RUN mkdir -p /data/raw /data/processed /data/tmp

EXPOSE 8000

CMD ["uvicorn", "app.api:app", "--host", "0.0.0.0", "--port", "8000"]