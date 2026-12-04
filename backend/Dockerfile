FROM python:3.10-slim

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY *.py .

EXPOSE 5176
CMD ["nice", "-n", "10", "ionice", "-c2", "-n7", "python", "main.py"]
