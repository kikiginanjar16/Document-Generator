FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1

WORKDIR /app

# system deps (optional but helpful for some environments)
RUN apt-get update && apt-get install -y --no-install-recommends     curl   && rm -rf /var/lib/apt/lists/*

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

EXPOSE 8000

CMD ["bash", "-lc", "python -c 'import os; print("Starting...")' && uvicorn main:app --host 0.0.0.0 --port ${PORT:-8000}"]
