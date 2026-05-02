FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    DEBIAN_FRONTEND=noninteractive \
    PYTHON_KEYRING_BACKEND=keyring.backends.null.Keyring \
    DBUS_SESSION_BUS_ADDRESS=""

RUN apt-get update && apt-get install -y \
    wget \
    curl \
    unzip \
    gnupg \
    chromium \
    chromium-driver \
    fonts-liberation \
    libnss3 \
    libatk-bridge2.0-0 \
    libx11-xcb1 \
    libxcb1 \
    libxcomposite1 \
    libxdamage1 \
    libxrandr2 \
    libgbm1 \
    libasound2 \
    libatk1.0-0 \
    libcups2 \
    libdrm2 \
    libxext6 \
    libxfixes3 \
    libxrender1 \
    libglib2.0-0 \
    libgtk-3-0 \
    libnspr4 \
    ca-certificates \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /srv/national-bank-excel

COPY national-bank-excel /srv/national-bank-excel

RUN pip install --no-cache-dir --upgrade pip \
    && if [ -f requirements.txt ]; then pip install --no-cache-dir -r requirements.txt; fi

RUN mkdir -p /data/national-bank-excel/input /data/national-bank-excel/output

CMD ["uvicorn", "app.api:app", "--host", "0.0.0.0", "--port", "8000"]