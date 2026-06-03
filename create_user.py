import os
from dotenv import load_dotenv
import mysql.connector
from mysql.connector import Error
from werkzeug.security import generate_password_hash

load_dotenv()


def get_db_connection():
    return mysql.connector.connect(
        host=os.getenv("MYSQL_HOST", "127.0.0.1"),
        port=int(os.getenv("MYSQL_PORT", 3306)),
        user=os.getenv("MYSQL_USER", "root"),
        password=os.getenv("MYSQL_PASSWORD", ""),
        database=os.getenv("MYSQL_DATABASE", "testdb"),
        auth_plugin="mysql_native_password",
    )


def create_user(username: str, first_name: str, last_name: str, email: str, password: str, must_change_password: bool = False):
    hashed_password = generate_password_hash(password)
    try:
        connection = get_db_connection()
        cursor = connection.cursor()
        cursor.execute(
            "INSERT INTO users (username, first_name, last_name, email, password, status, must_change_password) VALUES (%s, %s, %s, %s, %s, 'active', %s)",
            (username, first_name, last_name, email, hashed_password, int(must_change_password)),
        )
        connection.commit()
        print(f"Користувача {username} створено.")
    except Error as error:
        print(f"Помилка при створенні користувача: {error}")
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Create a new user in the MySQL users table")
    parser.add_argument("username")
    parser.add_argument("first_name")
    parser.add_argument("last_name")
    parser.add_argument("email")
    parser.add_argument("password")
    parser.add_argument(
        "--must-change-password",
        action="store_true",
        help="Require the user to change their password on first login",
    )
    args = parser.parse_args()

    create_user(
        args.username,
        args.first_name,
        args.last_name,
        args.email,
        args.password,
        must_change_password=args.must_change_password,
    )
