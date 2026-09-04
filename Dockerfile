FROM python:3.11-slim

# 1. Install headless LibreOffice Writer for .doc -> .docx conversion
RUN apt-get update && apt-get install -y --no-install-recommends \
    libreoffice-writer-nogui \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /var/task

# 2. Install AWS Lambda Runtime Interface Client and Python dependencies
COPY requirements.txt .
RUN pip install --no-cache-dir awslambdaric -r requirements.txt

# 3. Copy application files and template assets
COPY doctoppt.py lambda_function.py ./
COPY cover/ ./cover/
COPY rd/ ./rd/
COPY template/ ./template/

# 4. Entry point and handler for Lambda execution
ENTRYPOINT [ "/usr/local/bin/python", "-m", "awslambdaric" ]
CMD [ "lambda_function.lambda_handler" ]