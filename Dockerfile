FROM python:3.12-slim

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY src/ ./src/
COPY data/ ./data/

ENTRYPOINT ["python", "-m", "src.report_pipeline"]
CMD ["--input-dir", "data/input", "--output", "output/master_report.xlsx"]
