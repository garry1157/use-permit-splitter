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
RUN mkdir -p data tessdata uploads

EXPOSE 5000

CMD ["python", "app.py"]
