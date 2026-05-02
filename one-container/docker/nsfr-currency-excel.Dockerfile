FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DEBIAN_FRONTEND=noninteractive

RUN apt-get update && apt-get install -y \
    ca-certificates \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /srv/nsfr-currency-excel

COPY nsfr-currency-excel /srv/nsfr-currency-excel

RUN pip install --no-cache-dir --upgrade pip \
    && if [ -f requirements.txt ]; then pip install --no-cache-dir -r requirements.txt; fi

RUN mkdir -p /data/nsfr-currency-excel/input /data/nsfr-currency-excel/output

CMD ["uvicorn", "app.api:app", "--host", "0.0.0.0", "--port", "8000"]