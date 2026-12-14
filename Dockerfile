FROM python:3.14-slim AS app
ENV TZ=Africa/Kigali PYTHONUNBUFFERED=1 PYTHONDONTWRITEBYTECODE=1
RUN apt-get update -o Acquire::Retries=5 \
    && apt-get install -y -o Acquire::Retries=5 --no-install-recommends tzdata chromium fonts-liberation \
    && rm -rf /var/lib/apt/lists/*
# an antivirus that checks HTTPS (e.g. Avast) needs its root certificate here, see certs/README.md
COPY certs/ /usr/local/share/ca-certificates/extra/
RUN update-ca-certificates
ENV SSL_CERT_FILE=/etc/ssl/certs/ca-certificates.crt REQUESTS_CA_BUNDLE=/etc/ssl/certs/ca-certificates.crt \
    PIP_CERT=/etc/ssl/certs/ca-certificates.crt HTTPLIB2_CA_CERTS=/etc/ssl/certs/ca-certificates.crt
RUN useradd --create-home app
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY .streamlit/ .streamlit/
COPY reconciliation_app/ reconciliation_app/
# .config must belong to app before the sign-in folder is mounted in it, or Chromium cannot start;
# the Debian launcher clears CHROMIUM_FLAGS given from outside, so --no-sandbox goes in chromium.d
RUN mkdir -p output /home/app/.config && chown -R app /app /home/app/.config \
    && echo 'export CHROMIUM_FLAGS="$CHROMIUM_FLAGS --no-sandbox"' > /etc/chromium.d/no-sandbox
# the code date comes last: a new date then rebuilds only this step, not Chromium and the packages
ARG CODE_DATE=unknown
ENV BANK_RECON_CODE_DATE=$CODE_DATE
USER app
EXPOSE 8501
HEALTHCHECK CMD python -c "import urllib.request; urllib.request.urlopen('http://localhost:8501/_stcore/health')"
CMD ["streamlit", "run", "reconciliation_app/app.py", "--server.address=0.0.0.0"]

FROM app AS test
USER root
COPY requirements-dev.txt .
RUN pip install --no-cache-dir -r requirements-dev.txt
HEALTHCHECK NONE
COPY tests/ tests/
RUN chown -R app /app
USER app
CMD ["python", "-m", "pytest", "-q"]
