FROM python:3.12-slim
WORKDIR /app
RUN pip install --no-cache-dir openpyxl
COPY app/ /app/
ENV EXAM_DB=/data/exam.db PORT=8088
EXPOSE 8088
CMD ["python3", "server.py"]
