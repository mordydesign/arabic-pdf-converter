FROM python:3.12-slim
# tesseract: Arabic OCR. libreoffice-*: office-to-pdf tool (free).
# fonts-noto-core + fonts-liberation: Arabic/Latin rendering in office files.
# NOTE: LibreOffice grows the image by roughly 600MB and a conversion can
# use ~300MB RAM — watch the free Railway box (0.5GB) on first deploy.
RUN apt-get update && apt-get install -y --no-install-recommends \
    tesseract-ocr tesseract-ocr-ara tesseract-ocr-eng \
    libreoffice-writer libreoffice-calc libreoffice-impress \
    fonts-noto-core fonts-liberation curl \
    && rm -rf /var/lib/apt/lists/*
# Arabic OCR quality: replace the small tessdata_fast Arabic model with
# tessdata_best (Apache-2.0) — measurably better on scanned Arabic.
RUN curl -fsSL -o /usr/share/tesseract-ocr/5/tessdata/ara.traineddata \
    https://github.com/tesseract-ocr/tessdata_best/raw/main/ara.traineddata \
    || curl -fsSL -o /usr/share/tesseract-ocr/4.00/tessdata/ara.traineddata \
    https://github.com/tesseract-ocr/tessdata_best/raw/main/ara.traineddata
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .
CMD ["sh","-c","gunicorn app:app --bind 0.0.0.0:${PORT:-10000} --workers 1 --threads 4 --timeout 180 --graceful-timeout 30 --max-requests 200 --max-requests-jitter 40 --keep-alive 5"]
