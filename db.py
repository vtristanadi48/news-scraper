import logging
import os
from pathlib import Path

import mysql.connector
from dotenv import load_dotenv
from mysql.connector import IntegrityError


logger = logging.getLogger(__name__)
_DUPLICATE_ENTRY_ERROR = 1062
_VALID_STATUSES = {"success", "partial", "failed"}


def get_connection():
    """Create a MySQL connection using credentials from the project .env file."""
    load_dotenv(Path(__file__).resolve().with_name(".env"))

    required_settings = ("DB_HOST", "DB_USER", "DB_NAME")
    missing_settings = [
        setting for setting in required_settings if not os.getenv(setting)
    ]
    if os.getenv("DB_PASSWORD") is None:
        missing_settings.append("DB_PASSWORD")
    if missing_settings:
        raise RuntimeError(
            "Missing required database settings: " + ", ".join(missing_settings)
        )

    try:
        port = int(os.getenv("DB_PORT", "3306"))
    except ValueError as exc:
        raise ValueError("DB_PORT must be a valid integer") from exc

    try:
        return mysql.connector.connect(
            host=os.environ["DB_HOST"],
            port=port,
            user=os.environ["DB_USER"],
            password=os.environ["DB_PASSWORD"],
            database=os.environ["DB_NAME"],
        )
    except mysql.connector.Error:
        logger.exception("Could not connect to the MySQL database")
        raise


def url_exists(url: str) -> bool:
    """Return whether an article with this URL is already stored."""
    connection = get_connection()
    cursor = None
    try:
        cursor = connection.cursor()
        cursor.execute("SELECT 1 FROM news_articles WHERE url = %s LIMIT 1", (url,))
        return cursor.fetchone() is not None
    except mysql.connector.Error:
        logger.exception("Could not check whether article URL exists")
        raise
    finally:
        if cursor is not None:
            cursor.close()
        connection.close()


def insert_article(article: dict[str, object]) -> bool:
    """Insert an article, returning False if its URL is already stored."""
    connection = get_connection()
    cursor = None
    try:
        cursor = connection.cursor()
        cursor.execute(
            """
            INSERT INTO news_articles
                (title, url, source, published_at, summary)
            VALUES (%s, %s, %s, %s, %s)
            """,
            (
                article["title"],
                article["url"],
                article["source"],
                article.get("published_at"),
                article.get("summary", ""),
            ),
        )
        connection.commit()
        return True
    except IntegrityError as exc:
        connection.rollback()
        if exc.errno == _DUPLICATE_ENTRY_ERROR:
            return False
        logger.exception("Could not insert article")
        raise
    except mysql.connector.Error:
        connection.rollback()
        logger.exception("Could not insert article")
        raise
    finally:
        if cursor is not None:
            cursor.close()
        connection.close()


def log_worker_run(
    total_new_articles: int, status: str, notes: str = ""
) -> None:
    """Record the outcome of a worker run."""
    if status not in _VALID_STATUSES:
        raise ValueError(
            "status must be one of: " + ", ".join(sorted(_VALID_STATUSES))
        )

    connection = get_connection()
    cursor = None
    try:
        cursor = connection.cursor()
        cursor.execute(
            """
            INSERT INTO scraper_logs (total_new_articles, status, notes)
            VALUES (%s, %s, %s)
            """,
            (total_new_articles, status, notes or None),
        )
        connection.commit()
    except mysql.connector.Error:
        connection.rollback()
        logger.exception("Could not record worker run")
        raise
    finally:
        if cursor is not None:
            cursor.close()
        connection.close()