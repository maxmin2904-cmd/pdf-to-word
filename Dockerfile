FROM python:3.12-slim

# Install LibreOffice (Word->PDF), Tesseract 5 Vietnamese OCR (ultra-low RAM),
# and full Vietnamese-compatible office fonts (Liberation, DejaVu, Noto, Carlito/Calibri, Caladea/Cambria)
RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice-writer \
    libreoffice-core \
    tesseract-ocr \
    tesseract-ocr-vie \
    tesseract-ocr-eng \
    fonts-liberation \
    fonts-dejavu-core \
    fonts-noto-core \
    fonts-crosextra-carlito \
    fonts-crosextra-caladea \
    libglib2.0-0 \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

# Use lean Render requirements (fits comfortably inside Render Free 512MB RAM)
COPY requirements-render.txt .
RUN pip install --no-cache-dir -r requirements-render.txt

COPY index.html manifest.json server.py pdf_engine.py com_worker.py mp_pdf2docx_worker.py ./
COPY css ./css
COPY js ./js
COPY assets ./assets

ENV LOW_MEMORY_MODE=1
ENV TEMP_ROOT=/tmp/pdftoword_jobs
ENV PORT=10000

EXPOSE 10000

CMD ["sh", "-c", "uvicorn server:app --host 0.0.0.0 --port ${PORT:-10000} --workers 1"]
