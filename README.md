# Python Flask MySQL Login Demo

Цей проєкт створює просту веб-авторизацію для MySQL бази даних.

## Що включено
- SQL для створення таблиці `users`
- сторінка авторизації `/login`
- захищена головна сторінка `/`
- збереження пароля у зашифрованому вигляді (bcrypt)

## Встановлення

1. Створіть і активуйте віртуальне оточення:

```bash
python -m venv .venv
.\.venv\Scripts\activate
```

2. Встановіть залежності:

```bash
pip install -r requirements.txt
```

3. Скопіюйте `.env.example` у `.env` і заповніть свої параметри MySQL:

```bash
copy .env.example .env
```

4. Створіть таблицю у MySQL:

```sql
source create_table.sql;
```

5. Додайте користувача вручну або використайте `create_user.py` для створення тестового облікового запису.

## Запуск

```bash
python app.py
```

Відкрийте у браузері `http://127.0.0.1:5000/login`.

## Запуск у Docker

1. Скопіюйте `.env.example` у `.env` та заповніть параметри.
2. Запустіть Docker Compose:

```bash
docker compose up --build
```

3. Відкрийте `http://127.0.0.1:5000/login`.

При необхідності можна зупинити контейнери:

```bash
docker compose down
```

## Запуск через Gunicorn

Для реального навантаження використовується Gunicorn з конфігурацією з файла `gunicorn.conf.py`.

```bash
pip install -r requirements.txt
gunicorn app:app --config gunicorn.conf.py
```

Можна переозначити параметри через змінні середовища:

- `GUNICORN_BIND`
- `GUNICORN_WORKERS`
- `GUNICORN_THREADS`
- `GUNICORN_TIMEOUT`
- `GUNICORN_MAX_REQUESTS`

## Параметри в `.env`

- `FLASK_SECRET_KEY`
- `MYSQL_HOST`
- `MYSQL_PORT`
- `MYSQL_USER`
- `MYSQL_PASSWORD`
- `MYSQL_DATABASE`

## SQL

Таблиця `users` містить:
- `id`
- `username`
- `first_name`
- `last_name`
- `email`
- `password`
- `status`

Пароль зберігається у захищеному вигляді.
