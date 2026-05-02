FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DATA_DIR=/data \
    PYTHON_KEYRING_BACKEND=keyring.backends.null.Keyring \
    DBUS_SESSION_BUS_ADDRESS=""

RUN apt-get update && apt-get install -y \
    ca-certificates \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /srv/projects-dub-removal

COPY projects-dub-removal /srv/projects-dub-removal

RUN pip install --no-cache-dir --upgrade pip \
    && if [ -f requirements.txt ]; then pip install --no-cache-dir -r requirements.txt; fi

RUN mkdir -p /data/projects-dub-removal/input /data/projects-dub-removal/output

CMD ["uvicorn", "app.api:app", "--host", "0.0.0.0", "--port", "8000"]