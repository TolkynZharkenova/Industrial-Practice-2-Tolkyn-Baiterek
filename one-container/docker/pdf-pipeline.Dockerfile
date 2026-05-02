FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DEBIAN_FRONTEND=noninteractive

RUN apt-get update && apt-get install -y \
    ca-certificates \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /srv/pdf-pipeline

COPY pdf-pipeline /srv/pdf-pipeline

RUN pip install --no-cache-dir --upgrade pip \
    && if [ -f /srv/pdf-pipeline/parser/requirements.txt ]; then pip install --no-cache-dir -r /srv/pdf-pipeline/parser/requirements.txt; fi

RUN mkdir -p /data/pdf-pipeline/input /data/pdf-pipeline/output

CMD ["uvicorn", "parser.api:app", "--host", "0.0.0.0", "--port", "8000"]