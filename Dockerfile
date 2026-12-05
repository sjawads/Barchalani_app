FROM python:3.12-slim
WORKDIR /app
COPY requirements.txt /app/requirements.txt
RUN pip install --no-cache-dir -r /app/requirements.txt
COPY app/ /app/app/
ENV BARCHALANI_HOST=0.0.0.0 BARCHALANI_PORT=8000 BARCHALANI_DB=/data/barchalani.db
VOLUME ["/data"]
EXPOSE 8000
WORKDIR /app/app
CMD ["python3", "server.py"]
