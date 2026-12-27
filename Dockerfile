FROM python:3.11-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY 26dec_1150.py .
COPY ATS.js .
COPY run-local.bat .
COPY poster_discover.png poster_match.png poster_prepare.png poster_track.png .
ENV HOST=0.0.0.0
ENV NO_BROWSER=1
ENV RENDER=1
EXPOSE 8000
CMD ["python", "26dec_1150.py"]
