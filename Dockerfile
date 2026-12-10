FROM python:3.12-slim

# pandoc does the HTML -> Word conversion
RUN apt-get update \
 && apt-get install -y --no-install-recommends pandoc \
 && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY app.py scc_clean.py to_docx.py server.py ./
# the CanLII converter, served at /canlii/
COPY canlii/app.py canlii/canlii_clean.py canlii/canlii_docx.py ./canlii/
# the Alberta legislation reader, served at /alberta/ (with its converted Acts)
COPY alberta/app.py alberta/akp2xml.py alberta/xml2html.py alberta/alberta-legislation.xsd ./alberta/
COPY alberta/data ./alberta/data

ENV SCC_WORKDIR=/tmp CANLII_WORKDIR=/tmp ALBERTA_LIBRARY=/tmp/alberta-library
EXPOSE 8000
# one worker (conversions run one at a time), a few threads for page loads
CMD ["gunicorn", "--bind", "0.0.0.0:8000", "--workers", "1", "--threads", "4", "--timeout", "180", "server:app"]
