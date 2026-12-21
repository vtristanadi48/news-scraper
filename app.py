import logging
import os
import secrets
from threading import Lock

import mysql.connector
from flask import Flask, flash, redirect, render_template, request, url_for

from db import get_connection
from worker import main as run_worker


app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("FLASK_SECRET_KEY") or secrets.token_hex(32)
logger = logging.getLogger(__name__)
worker_lock = Lock()

SOURCE_FILTERS = {
    "antara": ("ANTARA News", "Antara", "ANTARA"),
    "kompas": ("Kompas.com", "Kompas"),
    "detik": ("Detik.com", "Detik"),
    "tempo": ("Tempo.co", "Tempo"),
    "cnbc": ("CNBC Indonesia", "CNBC"),
}
SOURCE_LABELS = {
    "antara": "Antara",
    "kompas": "Kompas",
    "detik": "Detik",
    "tempo": "Tempo",
    "cnbc": "CNBC",
}


@app.post("/run-worker")
def run_worker_route():
    if not worker_lock.acquire(blocking=False):
        flash("Worker sedang berjalan. Silakan coba lagi setelah selesai.", "warning")
        return redirect(url_for("index"))

    try:
        run_worker()
    except Exception:
        logger.exception("Worker execution failed")
        flash(
            "Worker mengalami error. Periksa log aplikasi dan Riwayat worker.",
            "danger",
        )
    else:
        flash(
            "Worker selesai dijalankan. Cek Riwayat worker untuk detail.",
            "success",
        )
    finally:
        worker_lock.release()

    return redirect(url_for("index"))


def _database_error_response(template: str, **context):
    logger.exception("Could not load data from MySQL")
    context["error_message"] = (
        "Data tidak dapat dimuat. Periksa koneksi dan konfigurasi database."
    )
    return render_template(template, **context), 503


@app.get("/")
def index():
    selected_source = request.args.get("source", "").strip().lower()
    if selected_source not in SOURCE_FILTERS:
        selected_source = ""
    search_query = request.args.get("q", "").strip()[:200]

    connection = None
    cursor = None
    try:
        connection = get_connection()
        cursor = connection.cursor(dictionary=True)

        cursor.execute(
            """
            SELECT COUNT(*) AS total_articles,
                   COUNT(DISTINCT source) AS source_count
            FROM news_articles
            """
        )
        stats = cursor.fetchone()

        cursor.execute(
            """
            SELECT run_at
            FROM scraper_logs
            ORDER BY run_at DESC, id DESC
            LIMIT 1
            """
        )
        latest_run = cursor.fetchone()

        conditions = []
        parameters = []
        if selected_source:
            source_values = SOURCE_FILTERS[selected_source]
            placeholders = ", ".join(["%s"] * len(source_values))
            conditions.append(f"source IN ({placeholders})")
            parameters.extend(source_values)
        if search_query:
            conditions.append("title LIKE %s")
            parameters.append(f"%{search_query}%")

        where_clause = (
            " WHERE " + " AND ".join(conditions) if conditions else ""
        )
        cursor.execute(
            """
            SELECT id, title, url, source, published_at, summary, created_at
            FROM news_articles
            """
            + where_clause
            + """
            ORDER BY COALESCE(published_at, created_at) DESC, created_at DESC
            """,
            tuple(parameters),
        )
        articles = cursor.fetchall()
    except (mysql.connector.Error, RuntimeError, ValueError):
        return _database_error_response(
            "index.html",
            articles=[],
            stats={"total_articles": 0, "source_count": 0},
            latest_run=None,
            source_filters=SOURCE_LABELS,
            selected_source=selected_source,
            search_query=search_query,
        )
    finally:
        if cursor is not None:
            cursor.close()
        if connection is not None:
            connection.close()

    return render_template(
        "index.html",
        articles=articles,
        stats=stats,
        latest_run=latest_run["run_at"] if latest_run else None,
        source_filters=SOURCE_LABELS,
        selected_source=selected_source,
        search_query=search_query,
    )


@app.get("/logs")
def logs():
    connection = None
    cursor = None
    try:
        connection = get_connection()
        cursor = connection.cursor(dictionary=True)
        cursor.execute(
            """
            SELECT id, run_at, total_new_articles, status, notes
            FROM scraper_logs
            ORDER BY run_at DESC, id DESC
            """
        )
        runs = cursor.fetchall()
    except (mysql.connector.Error, RuntimeError, ValueError):
        return _database_error_response("logs.html", runs=[])
    finally:
        if cursor is not None:
            cursor.close()
        if connection is not None:
            connection.close()

    return render_template("logs.html", runs=runs)


if __name__ == "__main__":
    app.run()
