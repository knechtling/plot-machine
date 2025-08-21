# syntax=docker/dockerfile:1

FROM python:3.12-slim AS base

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    PORT=8050

# Install system deps for building wheels (pandas, openpyxl, xlrd)
RUN apt-get update -y && apt-get install -y --no-install-recommends \
    build-essential \
    git \
    curl \
    libatlas-base-dev \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

# Install Python dependencies first (leverage Docker layer caching)
COPY requirements.txt ./
RUN pip install --upgrade pip && pip install -r requirements.txt

# Copy application code
COPY . .

# Expose the default Dash port
EXPOSE ${PORT}

# Healthcheck (optional)
HEALTHCHECK --interval=30s --timeout=5s --retries=3 CMD curl -f http://127.0.0.1:${PORT}/ || exit 1

# Use gunicorn to serve the Dash app
# Dash app object is 'server' in app.py (WSGI entrypoint: app:server)
CMD ["gunicorn", "-w", "2", "-k", "gthread", "-b", "0.0.0.0:8050", "app:server"]

