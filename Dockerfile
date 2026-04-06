# Образ для API генерации договоров (n8n Create Contract Tool)
FROM python:3.11-slim

WORKDIR /app

# Зависимости
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# Код приложения и веб-интерфейс
COPY src/ ./src/
COPY api.py main.py .
COPY static/ ./static/

# Порт API
EXPOSE 8000

# Запуск API
CMD ["uvicorn", "api:app", "--host", "0.0.0.0", "--port", "8000"]
