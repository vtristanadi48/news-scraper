import logging
import os
import re
import secrets
from threading import Lock
from urllib.parse import urljoin, urlsplit

import mysql.connector
import requests
from bs4 import BeautifulSoup
from flask import (
    Flask,
    Response,
    flash,
    redirect,
    render_template,
    request,
    url_for,
)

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
GENERATOR_SELECTION_LIMIT = 5
ARTICLE_REQUEST_TIMEOUT = 8
ARTICLE_USER_AGENT = "Mozilla/5.0 (compatible; NewsScraper/1.0)"
ALLOWED_ARTICLE_DOMAINS = (
    "antaranews.com",
    "kompas.com",
    "detik.com",
    "tempo.co",
    "cnbcindonesia.com",
)
BOILERPLATE_TEXT = re.compile(
    r"\b(baca juga|baca selengkapnya|berita terkait|berita lainnya|"
    r"komentar|kolom komentar|iklan|advertisement|simak juga|"
    r"berita pilihan|artikel terkait|bisa dilihat di bawah ini|"
    r"lihat (?:foto|gambar|video)|ikuti kami|ikuti akun|ikuti media sosial|"
    r"klik di sini|read more|subscribe)\b",
    re.IGNORECASE,
)
CAPTION_TEXT = re.compile(
    r"^(?:foto|photo|kredit foto|sumber foto|keterangan foto|gambar|dok\.?)\s*[:\-]"
    r"|^(?:KOMPAS\.com|ANTARA(?:\.com)?|DETIK(?:COM)?|TEMPO(?:\.CO)?|"
    r"CNBC(?:\s+Indonesia)?)(?:\s*[/|:-])",
    re.IGNORECASE,
)
RAW_URL = re.compile(r"https?://\S+", re.IGNORECASE)
TYPO_FIXES = {
    "aktifitas": "aktivitas",
    "ijin": "izin",
    "resiko": "risiko",
    "sekedar": "sekadar",
    "silahkan": "silakan",
    "praktek": "praktik",
    "nasehat": "nasihat",
    "merubah": "mengubah",
    "dimana": "di mana",
    "disini": "di sini",
    "disana": "di sana",
    "diatas": "di atas",
    "dibawah": "di bawah",
}
ABBREVIATION = re.compile(
    r"\b(Dr|Prof|Ir|No|St|Jl|Kpd|Tn|Ny|Sdr|Mr|Mrs|Ms)\.",
    re.IGNORECASE,
)
CONTENT_SELECTORS = (
    '[itemprop="articleBody"]',
    ".read__content",
    ".detail__body",
    ".article-content",
    ".content-article",
    ".content-detail",
    ".article-body",
    "article",
    "main",
)


def _parse_article_ids(values):
    article_ids = []
    for value in values:
        try:
            article_id = int(value)
        except (TypeError, ValueError):
            continue
        if article_id > 0 and article_id not in article_ids:
            article_ids.append(article_id)
    return article_ids


def _fetch_articles_by_ids(article_ids):
    if not article_ids:
        return []

    connection = get_connection()
    cursor = None
    try:
        cursor = connection.cursor(dictionary=True)
        placeholders = ", ".join(["%s"] * len(article_ids))
        cursor.execute(
            f"""
            SELECT id, title, url, source, published_at, summary
            FROM news_articles
            WHERE id IN ({placeholders})
            """,
            tuple(article_ids),
        )
        found = {article["id"]: article for article in cursor.fetchall()}
        return [found[article_id] for article_id in article_ids if article_id in found]
    finally:
        if cursor is not None:
            cursor.close()
        connection.close()


def _is_allowed_article_url(url):
    if not isinstance(url, str):
        return False
    try:
        parsed = urlsplit(url)
    except ValueError:
        return False
    hostname = (parsed.hostname or "").lower()
    return (
        parsed.scheme in {"http", "https"}
        and any(
            hostname == domain or hostname.endswith(f".{domain}")
            for domain in ALLOWED_ARTICLE_DOMAINS
        )
    )


def _extract_article_text(html):
    soup = BeautifulSoup(html, "html.parser")
    for element in soup.select(
        "script, style, noscript, nav, header, footer, aside, form, iframe, "
        "dialog, [role='dialog'], "
        "[role='navigation'], [class*='comment'], [id*='comment'], "
        "[class*='related'], [id*='related'], [class*='advert'], [id*='advert'], "
        "[class*='ads-'], [id*='ads-'], .twitter-tweet, blockquote.twitter-tweet, "
        ".instagram-media, .fb-post, .fb-xfbml-parse-ignore, "
        "[class*='social-embed'], [class*='embed-social'], [class*='embed-twitter'], "
        "[class*='popup'], [class*='modal']"
    ):
        element.decompose()

    content = soup.body or soup
    for selector in CONTENT_SELECTORS:
        candidate = soup.select_one(selector)
        if candidate is not None:
            content = candidate
            break
    paragraphs = []
    total_length = 0
    for paragraph in content.find_all("p"):
        text = _clean_generator_text(paragraph.get_text(" ", strip=True))
        if (
            len(text) < 35
            or BOILERPLATE_TEXT.search(text)
            or CAPTION_TEXT.search(text)
        ):
            continue
        if text in paragraphs:
            continue
        remaining = 4000 - total_length
        if remaining <= 0:
            break
        if len(text) > remaining:
            text = text[:remaining].rsplit(" ", 1)[0].strip()
        if text:
            paragraphs.append(text)
            total_length += len(text)
        if len(paragraphs) >= 8:
            break
    return "\n\n".join(paragraphs)


def _fix_common_typos(text):
    for typo, correction in TYPO_FIXES.items():
        pattern = re.compile(rf"\b{typo}\b", re.IGNORECASE)
        text = pattern.sub(
            lambda match: (
                correction.capitalize()
                if match.group(0)[:1].isupper()
                else correction
            ),
            text,
        )
    return text


def _split_sentences(text):
    protected = ABBREVIATION.sub(
        lambda match: match.group(0)[:-1] + "\u0001",
        text,
    )
    segments = [
        " ".join(segment.split())
        for segment in re.split(r"(?<=[.!?])\s+|\n+", protected)
        if segment.strip()
    ]
    segments = [segment.replace("\u0001", ".") for segment in segments]
    segments = [
        segment
        for segment in segments
        if not BOILERPLATE_TEXT.search(segment)
        and not CAPTION_TEXT.search(segment)
    ]

    merged = []
    short_buffer = []
    for segment in segments:
        if len(segment) < 45:
            short_buffer.append(segment)
            continue
        if short_buffer:
            segment = " ".join(short_buffer + [segment])
            short_buffer = []
        merged.append(segment)
    if short_buffer:
        merged.append(" ".join(short_buffer))
    return merged


def _clean_generator_text(text):
    text = RAW_URL.sub("", text or "")
    text = re.sub(r"\s+([,.;:!?])", r"\1", text)
    text = _fix_common_typos(text)
    text = " ".join(text.split())
    sentences = [
        sentence
        for sentence in _split_sentences(text)
        if not BOILERPLATE_TEXT.search(sentence)
        and not CAPTION_TEXT.search(sentence)
    ]
    return " ".join(sentences).strip()


def _fetch_article_text(url):
    if not _is_allowed_article_url(url):
        logger.info("Skipping article text fetch for an unapproved host")
        return ""

    response = None
    try:
        response = requests.get(
            url,
            headers={"User-Agent": ARTICLE_USER_AGENT},
            timeout=ARTICLE_REQUEST_TIMEOUT,
            allow_redirects=False,
        )
        if response.is_redirect:
            location = response.headers.get("Location")
            if not location:
                return ""
            redirected_url = urljoin(url, location)
            response.close()
            response = None
            if not _is_allowed_article_url(redirected_url):
                return ""
            response = requests.get(
                redirected_url,
                headers={"User-Agent": ARTICLE_USER_AGENT},
                timeout=ARTICLE_REQUEST_TIMEOUT,
                allow_redirects=False,
            )
        if response.status_code != 200:
            return ""
        return _extract_article_text(response.content)
    except requests.RequestException:
        logger.warning("Could not retrieve article text from %s", url, exc_info=True)
        return ""
    finally:
        if response is not None:
            response.close()


def _prepare_generator_articles(articles):
    for article in articles:
        summary = (article.get("summary") or "").strip()
        article["generator_content"] = (
            _fetch_article_text(article["url"])
            if len(summary) < 120
            else ""
        ) or summary
    return articles


def _article_sentences(article):
    content = _clean_generator_text(
        article.get("generator_content") or article.get("summary") or ""
    )
    if not content:
        return []

    title_text = _clean_generator_text(article["title"]) or article["title"].strip()
    title = title_text.casefold().strip(" .!?")
    sentences = []
    seen = set()
    for raw_sentence in _split_sentences(content):
        sentence = " ".join(raw_sentence.split()).strip(" -\t")
        normalized = sentence.casefold().strip(" .!?")
        if normalized == title:
            continue
        if sentence.casefold().startswith(title):
            sentence = sentence[len(title_text):].lstrip(" \t:—-.,;")
            normalized = sentence.casefold().strip(" .!?")
        if len(sentence) < 20 or not normalized or normalized in seen:
            continue
        seen.add(normalized)
        sentences.append(sentence)
    return sentences


def _categorized_points(sentences):
    categories = {
        "Latar Belakang": [],
        "Perkembangan & Data": [],
        "Tantangan & Langkah Berikutnya": [],
        "Detail Utama": [],
    }
    for sentence in sentences:
        lowered = sentence.casefold()
        if re.search(
            r"\b(latar belakang|berawal|bermula|sejak|berlokasi|"
            r"di wilayah|di kota|di kabupaten|di provinsi|akibat)\b",
            lowered,
        ):
            category = "Latar Belakang"
        elif re.search(
            r"(%|\b(data|jumlah|total|sebanyak|mencapai|meningkat|"
            r"menurun|naik|turun|tercatat|angka)\b|\d)",
            lowered,
        ):
            category = "Perkembangan & Data"
        elif re.search(
            r"\b(akan|rencana|menargetkan|target|berencana|langkah|"
            r"upaya|tantangan|diharapkan|perlu)\b",
            lowered,
        ):
            category = "Tantangan & Langkah Berikutnya"
        else:
            category = "Detail Utama"
        categories[category].append(sentence)
    return [(label, points) for label, points in categories.items() if points]


def _published_label(article):
    published_at = article.get("published_at")
    return (
        published_at.strftime("%d %B %Y, %H:%M")
        if published_at
        else "Tanggal tidak tercatat"
    )


def _generator_title(article):
    return _clean_generator_text(article.get("title", "")) or "Judul tidak tersedia"


def _make_article_draft(articles, markdown=False):
    heading = "##" if markdown else ""
    title = (
        _generator_title(articles[0])
        if len(articles) == 1
        else f"Rangkuman Berita: {len(articles)} Isu Pilihan"
    )
    lines = [f"# {title}" if markdown else title, ""]

    if len(articles) == 1:
        article = articles[0]
        sentences = _article_sentences(article)
        lead = sentences[0] if sentences else (
            "Ringkasan tidak tersedia. Informasi yang tercatat hanya berupa judul berita."
        )
        remaining_points = _categorized_points(sentences[1:])
        lines.extend([f"{heading} Pembuka" if markdown else "PEMBUKA", lead])
        if remaining_points:
            lines.extend(["", f"{heading} Poin Utama" if markdown else "POIN UTAMA"])
            for category, points in remaining_points:
                lines.extend(
                    [
                        "",
                        f"### {category}" if markdown else category.upper(),
                        *(f"- {point}" for point in points),
                    ]
                )
    else:
        lines.extend(
            [
                f"{heading} Pembuka" if markdown else "PEMBUKA",
                (
                    f"Draf ini merangkum {len(articles)} berita pilihan. "
                    "Poin di bawah dirangkum dari keterangan yang tersedia."
                ),
                "",
            ]
        )

    seen_content = set()
    for article in articles:
        if len(articles) == 1:
            continue
        lines.extend(
            [
                "",
                (
                    f"### {_generator_title(article)}"
                    if markdown
                    else _generator_title(article)
                ),
            ]
        )
        sentences = _article_sentences(article)
        if sentences:
            normalized_lead = sentences[0].casefold().strip(" .!?")
            if normalized_lead not in seen_content:
                lines.append(sentences[0])
                seen_content.add(normalized_lead)
        else:
            fallback = "Ringkasan tidak tersedia; hanya judul berita yang tercatat."
            if fallback.casefold() not in seen_content:
                lines.append(fallback)
                seen_content.add(fallback.casefold())

        unique_points = []
        for sentence in sentences[1:]:
            normalized = sentence.casefold().strip(" .!?")
            if normalized not in seen_content:
                seen_content.add(normalized)
                unique_points.append(sentence)
        for category, points in _categorized_points(unique_points):
            lines.extend(
                [
                    "",
                    f"#### {category}" if markdown else category.upper(),
                    *(f"- {point}" for point in points),
                ]
            )

    lines.extend(["", f"{heading} Konteks dan Sumber" if markdown else "KONTEKS DAN SUMBER"])
    for article in articles:
        lines.extend(
            [
                "",
                f"- Sumber: {article['source']}",
                f"- Tanggal terbit: {_published_label(article)}",
                f"- Kredit dan tautan asli: {article['url']}",
            ]
        )
    return "\n".join(lines).strip()


def _make_carousel_slides(articles):
    if len(articles) == 1:
        title = _generator_title(articles[0])
    else:
        title = f"Rangkuman {len(articles)} Berita Pilihan"

    all_points = []
    seen_points = set()
    for article in articles:
        for point in _article_sentences(article)[1:]:
            normalized = point.casefold().strip(" .!?")
            if normalized not in seen_points:
                seen_points.add(normalized)
                all_points.append(point)
    structured_points = [
        f"{category}: {point}"
        for category, points in _categorized_points(all_points)
        for point in points
    ]
    key_points = structured_points[:3] or [
        "Detail tambahan tidak tersedia pada ringkasan yang tersimpan."
    ]
    detail_points = structured_points[3:6]
    contexts = [
        f"{article['source']} | {_published_label(article)}"
        for article in articles
    ]
    references = [f"{article['source']}: {article['url']}" for article in articles]
    return [
        {"label": "Cover / Judul", "title": title, "items": []},
        {"label": "Poin Utama", "title": "Inti Berita", "items": key_points},
        {
            "label": "Detail / Konteks",
            "title": "Informasi Pendukung",
            "items": detail_points + contexts,
        },
        {"label": "Sumber & Referensi", "title": "Baca Sumber Asli", "items": references},
    ]


def _render_generator(article_ids, result_page=False):
    connection = None
    cursor = None
    try:
        selected_articles = _prepare_generator_articles(
            _fetch_articles_by_ids(article_ids)
        )
        available_articles = []
        if not result_page:
            connection = get_connection()
            cursor = connection.cursor(dictionary=True)
            cursor.execute(
                """
                SELECT id, title, source, published_at
                FROM news_articles
                ORDER BY COALESCE(published_at, created_at) DESC, created_at DESC
                LIMIT 100
                """
            )
            available_articles = cursor.fetchall()
    except (mysql.connector.Error, RuntimeError, ValueError):
        logger.exception("Could not load articles for the content generator")
        return (
            render_template(
                "generator_result.html" if result_page else "generator.html",
                available_articles=[],
                selected_articles=[],
                selected_ids=[],
                article_text="",
                carousel_text="",
                slides=[],
                error_message=(
                    "Berita tidak dapat dimuat. Periksa koneksi dan konfigurasi database."
                ),
            ),
            503,
        )
    finally:
        if cursor is not None:
            cursor.close()
        if connection is not None:
            connection.close()

    selected_ids = [article["id"] for article in selected_articles]
    if result_page and not selected_articles:
        flash("Berita yang dipilih tidak ditemukan. Silakan pilih ulang.", "warning")
        return redirect(url_for("generator"))

    article_text = _make_article_draft(selected_articles) if selected_articles else ""
    slides = _make_carousel_slides(selected_articles) if selected_articles else []
    carousel_text = "\n\n".join(
        "\n".join(
            [f"Slide {index} ({slide['label']})", slide["title"]]
            + [f"- {item}" for item in slide["items"]]
        )
        for index, slide in enumerate(slides, start=1)
    )
    return render_template(
        "generator_result.html" if result_page else "generator.html",
        available_articles=available_articles,
        selected_articles=selected_articles,
        selected_ids=selected_ids,
        article_text=article_text,
        carousel_text=carousel_text,
        slides=slides,
        error_message=None,
    )


@app.route("/generator", methods=["GET", "POST"])
def generator():
    if request.method == "POST":
        article_ids = _parse_article_ids(request.form.getlist("article_ids"))
        if not article_ids:
            flash("Pilih setidaknya satu berita untuk membuat draf.", "warning")
            return redirect(url_for("generator"))
        if len(article_ids) > GENERATOR_SELECTION_LIMIT:
            flash(
                f"Pilih maksimal {GENERATOR_SELECTION_LIMIT} berita dalam satu draf.",
                "warning",
            )
            return redirect(url_for("generator"))
        return redirect(url_for("generator_result", article_id=article_ids))

    values = request.args.getlist("article_id")
    values.extend(request.args.getlist("article_ids"))
    article_ids = _parse_article_ids(values)
    if article_ids:
        return redirect(url_for("generator_result", article_id=article_ids))
    return _render_generator([])


@app.get("/generator/result")
def generator_result():
    values = request.args.getlist("article_id")
    values.extend(request.args.getlist("article_ids"))
    article_ids = _parse_article_ids(values)
    if not article_ids:
        flash("Pilih berita terlebih dahulu untuk membuat draf.", "warning")
        return redirect(url_for("generator"))
    if len(article_ids) > GENERATOR_SELECTION_LIMIT:
        flash(
            f"Pilih maksimal {GENERATOR_SELECTION_LIMIT} berita dalam satu draf.",
            "warning",
        )
        return redirect(url_for("generator"))
    return _render_generator(article_ids, result_page=True)


@app.get("/generator/download/<kind>")
def download_generator(kind):
    if kind not in {"article.txt", "article.md", "slides.txt"}:
        return "Format unduhan tidak didukung.", 404

    values = request.args.getlist("article_id")
    values.extend(request.args.getlist("article_ids"))
    article_ids = _parse_article_ids(values)
    if not article_ids or len(article_ids) > GENERATOR_SELECTION_LIMIT:
        return "Pilih antara satu dan lima berita terlebih dahulu.", 400

    try:
        articles = _prepare_generator_articles(_fetch_articles_by_ids(article_ids))
    except (mysql.connector.Error, RuntimeError, ValueError):
        logger.exception("Could not create generator download")
        return "Data berita tidak dapat dimuat.", 503
    if not articles:
        return "Berita yang dipilih tidak ditemukan.", 404

    if kind == "slides.txt":
        slides = _make_carousel_slides(articles)
        content = "\n\n".join(
            "\n".join(
                [f"Slide {index} ({slide['label']})", slide["title"]]
                + [f"- {item}" for item in slide["items"]]
            )
            for index, slide in enumerate(slides, start=1)
        )
    else:
        content = _make_article_draft(articles, markdown=kind == "article.md")
    return Response(
        content,
        mimetype="text/markdown" if kind == "article.md" else "text/plain",
        headers={"Content-Disposition": f'attachment; filename="{kind}"'},
    )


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
