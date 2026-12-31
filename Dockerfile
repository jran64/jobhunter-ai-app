FROM python:3.11-slim
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY 26dec_1150.py /app/26dec_1150.py
COPY ATS.js /app/ATS.js
COPY run-local.bat /app/run-local.bat
COPY poster_*.png /app/
COPY static/ /app/static/
COPY pwa_twa_patch.py /app/pwa_twa_patch.py
ENV HOST=0.0.0.0
ENV NO_BROWSER=1
ENV RENDER=1
EXPOSE 8000
CMD ["python", "26dec_1150.py"]
