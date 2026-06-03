FROM python:3.12-slim

WORKDIR /app

# Копіюємо тільки залежності для швидкого кешування
COPY requirements.txt ./
RUN pip install --no-cache-dir -r requirements.txt

# Копіюємо весь код у контейнер
COPY . /app

EXPOSE 5000

ENV FLASK_APP=app.py
ENV FLASK_RUN_HOST=0.0.0.0

CMD ["gunicorn", "app:app", "--config", "gunicorn.conf.py"]
