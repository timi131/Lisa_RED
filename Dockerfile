FROM python:3.12-slim
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 HOME=/home/sms
RUN useradd --create-home --uid 10001 sms
WORKDIR /app
COPY requirements.txt .
RUN python -m pip install --no-cache-dir -r requirements.txt
COPY calculator.py word_report.py app.py start.py styles.css ./
COPY .streamlit/config.toml .streamlit/config.toml
COPY examples/contacts.csv examples/config.json ./examples/
USER sms
EXPOSE 8501
ENTRYPOINT ["python", "/app/start.py"]
