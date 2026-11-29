FROM python:3.12-slim
WORKDIR /app
COPY app/ /app/app/
ENV BARCHALANI_HOST=0.0.0.0 BARCHALANI_PORT=8000 BARCHALANI_DB=/data/barchalani.db
VOLUME ["/data"]
EXPOSE 8000
WORKDIR /app/app
CMD ["python3", "server.py"]
