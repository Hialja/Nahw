FROM python:3.12-slim

ENV DEBIAN_FRONTEND=noninteractive \
    PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    TESSDATA_PREFIX=/opt/docdesk/tessdata

RUN apt-get update && apt-get install -y --no-install-recommends \
        tesseract-ocr \
        tesseract-ocr-ara \
        tesseract-ocr-eng \
        libreoffice-writer \
        fonts-noto \
        fonts-noto-core \
        curl \
        ca-certificates \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /opt/docdesk
COPY pyproject.toml requirements.lock ./
RUN python -m pip install --no-cache-dir -r requirements.lock

COPY docdesk ./docdesk
# Install the project itself, not just its dependencies: this creates the
# /usr/local/bin/docdesk console script used as the entrypoint.
RUN python -m pip install --no-cache-dir .
COPY download-tessdata.sh ./download-tessdata.sh
RUN chmod +x download-tessdata.sh && ./download-tessdata.sh

COPY pdf2docx.sh docx2pdf.sh README.md ./

ENTRYPOINT ["docdesk"]
CMD ["--help"]
