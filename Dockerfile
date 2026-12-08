FROM python:3.11-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY jobhunter_app.py .
COPY icon-192.png .
COPY icon-512.png .
EXPOSE 8000
CMD ["python", "jobhunter_app.py", "--no-autofetch", "--headless"]
