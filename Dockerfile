FROM python:3.11-slim

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY scraper.py server.py .

# Default envs (override in Cloud Run UI)
ENV PYTHONUNBUFFERED=1
ENV SHEET_NAME=Tenders
ENV PAGE_PARAM=page
ENV PAGE_FROM=1
ENV PAGE_TO=1
ENV START_URL=https://tenders.ge/?f=tags&s=it-equipment

CMD ["python", "server.py"]
