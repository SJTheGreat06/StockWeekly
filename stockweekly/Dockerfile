FROM python:3.11-slim

WORKDIR /app

# Install system dependencies
RUN apt-get update && apt-get install -y --no-install-recommends \
    gcc \
    && rm -rf /var/lib/apt/lists/*

# Copy requirements first for better caching
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Copy application files
COPY scripts/ ./scripts/

# Create reports directory
RUN mkdir -p /app/reports

# Set environment
ENV PYTHONUNBUFFERED=1

CMD ["python", "scripts/fetch_data.py"]