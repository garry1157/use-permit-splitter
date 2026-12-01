FROM python:3.11-slim

# 安裝系統依賴：tesseract + poppler
RUN apt-get update && apt-get install -y \
    tesseract-ocr \
    poppler-utils \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

# 建立必要資料夾
RUN mkdir -p data tessdata uploads jobs

EXPOSE 5000

# 使用 gunicorn，並讀取 Render 的 PORT（延長 timeout 以應付 OCR）
CMD ["sh", "-c", "gunicorn --bind 0.0.0.0:${PORT:-5000} --workers 1 --timeout 300 --graceful-timeout 60 app:app"]
