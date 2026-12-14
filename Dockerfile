FROM python:3.12-slim
ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1
WORKDIR /app
COPY server.py manifest.json ./
COPY publish_public_key.json /app/publish_public_key.json
COPY payload ./payload
RUN mkdir /data && chown 65532:65532 /data
USER 65532:65532
EXPOSE 8080
CMD ["python","server.py"]
