import logging
import os
import re
import secrets
from datetime import timedelta, timezone
from io import BytesIO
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
    send_file,
    url_for,
)
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from db import get_connection
from worker import main as run_worker
from pptx.enum.shapes import MSO_SHAPE


app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("FLASK_SECRET_KEY") or secrets.token_hex(32)
logger = logging.getLogger(__name__)
worker_lock = Lock()
WIB = timezone(timedelta(hours=7))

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
ALLOWED_IMAGE_DOMAINS = ALLOWED_ARTICLE_DOMAINS + ("detik.net.id",)
MAX_IMAGE_BYTES = 8 * 1024 * 1024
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


def _fetch_article_page(url):
    if not _is_allowed_article_url(url):
        logger.info("Skipping article page fetch for an unapproved host")
        return None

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
                return None
            redirected_url = urljoin(url, location)
            response.close()
            response = None
            if not _is_allowed_article_url(redirected_url):
                return None
            response = requests.get(
                redirected_url,
                headers={"User-Agent": ARTICLE_USER_AGENT},
                timeout=ARTICLE_REQUEST_TIMEOUT,
                allow_redirects=False,
            )
        if response.status_code != 200:
            return None
        return response.content
    except requests.RequestException:
        logger.warning("Could not retrieve article page from %s", url, exc_info=True)
        return None
    finally:
        if response is not None:
            response.close()


def _is_allowed_image_url(url):
    if not isinstance(url, str):
        return False
    try:
        parsed = urlsplit(url)
    except ValueError:
        return False
    hostname = (parsed.hostname or "").lower()
    return (
        parsed.scheme in {"http", "https"}
        and parsed.username is None
        and parsed.password is None
        and any(
            hostname == domain or hostname.endswith(f".{domain}")
            for domain in ALLOWED_IMAGE_DOMAINS
        )
    )


def _extract_article_image_url(html, page_url):
    soup = BeautifulSoup(html, "html.parser")
    for attribute, value in (("property", "og:image"), ("name", "twitter:image")):
        meta = soup.find("meta", attrs={attribute: value})
        image_url = meta.get("content", "").strip() if meta else ""
        if image_url:
            image_url = urljoin(page_url, image_url)
            if _is_allowed_image_url(image_url):
                return image_url
    return ""


def _prepare_generator_articles(articles):
    for article in articles:
        summary = (article.get("summary") or "").strip()
        page = _fetch_article_page(article["url"])
        article["generator_content"] = (
            _extract_article_text(page)
            if page is not None and len(summary) < 120
            else ""
        ) or summary
        article["generator_image_url"] = (
            _extract_article_image_url(page, article["url"])
            if page is not None
            else ""
        )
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


def _wib_datetime(published_at):
    if published_at is None:
        return None
    if published_at.tzinfo is None:
        # Scraped publication dates are stored as naive UTC in MySQL DATETIME.
        published_at = published_at.replace(tzinfo=timezone.utc)
    return published_at.astimezone(WIB)


def _published_label(article):
    published_at = _wib_datetime(article.get("published_at"))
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
    title = (
        _generator_title(articles[0])
        if len(articles) == 1
        else f"Rangkuman {len(articles)} Berita Pilihan"
    )
    slides = [
        {
            "type": "cover",
            "label": "Cover / Judul",
            "title": title,
            "items": [],
            "source": articles[0]["source"],
            "published_at": _published_label(articles[0]),
            "image_url": articles[0].get("generator_image_url", ""),
        }
    ]
    seen_points = set()
    for article in articles:
        for category, points in _categorized_points(_article_sentences(article)[1:]):
            for point in points:
                normalized = point.casefold().strip(" .!?")
                if normalized in seen_points:
                    continue
                seen_points.add(normalized)
                slides.append(
                    {
                        "type": "point",
                        "label": f"Poin Utama {len(slides):02d}",
                        "title": category,
                        "items": [point],
                        "source": article["source"],
                        "published_at": _published_label(article),
                        "image_url": article.get("generator_image_url", ""),
                        "image_position": ("center", "top", "bottom")[
                            (len(slides) - 1) % 3
                        ],
                    }
                )
                if len(slides) == 4:
                    break
            if len(slides) == 4:
                break
        if len(slides) == 4:
            break
    if len(slides) == 1:
        slides.append(
            {
                "type": "point",
                "label": "Poin Utama 02",
                "title": "Informasi tambahan",
                "items": [
                    "Informasi tambahan belum tersedia pada ringkasan atau isi artikel."
                ],
                "source": articles[0]["source"],
                "published_at": _published_label(articles[0]),
            }
        )

    references = [
        {
            "title": _generator_title(article),
            "source": article["source"],
            "published_at": _published_label(article),
            "url": article["url"],
        }
        for article in articles
    ]
    slides.append(
        {
            "type": "references",
            "label": "Sumber & Penutup",
            "title": "Baca berita selengkapnya",
            "items": [
                f"{article['source']}: {article['url']}" for article in articles
            ],
            "references": references,
            "qr_url": (
                references[0]["url"]
                if references and _is_allowed_article_url(references[0]["url"])
                else ""
            ),
        }
    )
    return slides


def _set_slide_background(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(color)


def _add_pptx_text(
    slide,
    text,
    x,
    y,
    width,
    height,
    font_size,
    color,
    bold=False,
    alignment=PP_ALIGN.LEFT,
):
    box = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(width), Inches(height)
    )
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    frame.margin_left = Inches(0.04)
    frame.margin_right = Inches(0.04)
    frame.margin_top = Inches(0.03)
    frame.margin_bottom = Inches(0.03)
    paragraph = frame.paragraphs[0]
    paragraph.text = text
    paragraph.alignment = alignment
    for run in paragraph.runs:
        run.font.name = "Aptos"
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor.from_string(color)
    return box


def _shorten_slide_text(text, limit=230):
    text = " ".join(text.split())
    if len(text) <= limit:
        return text
    return text[: limit - 1].rsplit(" ", 1)[0].rstrip(" ,;:-") + "…"


def _add_content_slide(presentation, label, title, items, page_number):
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    _set_slide_background(slide, "F7F9FC")
    accent = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.13)
    )
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor.from_string("2563EB")
    accent.line.fill.background()

    _add_pptx_text(
        slide,
        f"{label.upper()}  {page_number:02d}",
        0.8,
        0.55,
        11.7,
        0.35,
        13,
        "2563EB",
        bold=True,
    )
    _add_pptx_text(
        slide,
        _shorten_slide_text(title, 100),
        0.8,
        0.95,
        11.7,
        0.8,
        29,
        "172033",
        bold=True,
    )

    body = slide.shapes.add_textbox(
        Inches(0.95), Inches(2.0), Inches(11.45), Inches(4.75)
    )
    frame = body.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.TOP
    frame.margin_left = Inches(0.05)
    frame.margin_right = Inches(0.05)
    frame.margin_top = Inches(0.05)
    frame.margin_bottom = Inches(0.05)
    for index, item in enumerate(items):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = f"•  {_shorten_slide_text(item)}"
        for run in paragraph.runs:
            run.font.name = "Aptos"
            run.font.size = Pt(19)
            run.font.color.rgb = RGBColor.from_string("243247")
        paragraph.space_after = Pt(18)
        paragraph.level = 0

    _add_pptx_text(
        slide,
        "INDONEWS",
        0.8,
        7.05,
        6.0,
        0.2,
        10,
        "718096",
        bold=True,
    )
    _add_pptx_text(
        slide,
        f"{page_number:02d}",
        11.8,
        7.05,
        0.7,
        0.2,
        10,
        "718096",
        alignment=PP_ALIGN.RIGHT,
    )
    return slide


def _add_reference_slide(presentation, articles):
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    _set_slide_background(slide, "14233F")
    _add_pptx_text(
        slide,
        "SUMBER & REFERENSI",
        0.8,
        0.45,
        11.7,
        0.35,
        13,
        "93C5FD",
        bold=True,
    )
    _add_pptx_text(
        slide,
        "Baca selengkapnya di sumber asli",
        0.8,
        0.8,
        11.7,
        0.65,
        27,
        "FFFFFF",
        bold=True,
    )

    positions = [
        (0.8 + (index % 2) * 5.95, 1.75 + (index // 2) * 1.62)
        for index in range(len(articles))
    ]
    for article, (x, y) in zip(articles, positions):
        card = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(5.65), Inches(1.42)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor.from_string("203451")
        card.line.color.rgb = RGBColor.from_string("3B5272")

        _add_pptx_text(
            slide,
            f"{article['source']} · {_published_label(article)}",
            x + 0.18,
            y + 0.12,
            5.25,
            0.32,
            13,
            "BFDBFE",
            bold=True,
        )
        url_box = _add_pptx_text(
            slide,
            article["url"],
            x + 0.18,
            y + 0.48,
            5.25,
            0.78,
            12,
            "FFFFFF",
        )
        if article["url"].startswith(("http://", "https://")):
            url_box.text_frame.paragraphs[0].runs[0].hyperlink.address = article["url"]

    _add_pptx_text(
        slide,
        "Terima kasih telah membaca.",
        0.8,
        6.85,
        11.7,
        0.35,
        14,
        "BFDBFE",
    )
    return slide


def _build_carousel_pptx(articles):
    carousel = _make_carousel_slides(articles)
    presentation = Presentation()
    presentation.slide_width = Inches(13.333)
    presentation.slide_height = Inches(7.5)

    cover = presentation.slides.add_slide(presentation.slide_layouts[6])
    _set_slide_background(cover, "14233F")
    accent = cover.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.1), Inches(0.12), Inches(4.8)
    )
    accent.fill.solid()
    accent.fill.fore_color.rgb = RGBColor.from_string("38BDF8")
    accent.line.fill.background()
    _add_pptx_text(
        cover,
        "INDONEWS  ·  CAROUSEL BERITA",
        1.2,
        1.0,
        11.2,
        0.4,
        13,
        "93C5FD",
        bold=True,
    )
    _add_pptx_text(
        cover,
        _shorten_slide_text(carousel[0]["title"], 180),
        1.2,
        1.75,
        11.1,
        3.2,
        34,
        "FFFFFF",
        bold=True,
    )
    cover_sources = " · ".join(dict.fromkeys(article["source"] for article in articles))
    cover_dates = " · ".join(
        dict.fromkeys(_published_label(article) for article in articles)
    )
    _add_pptx_text(
        cover,
        f"Sumber: {cover_sources}\n{cover_dates}",
        1.2,
        5.35,
        11.1,
        0.85,
        15,
        "CBD5E1",
    )

    page_number = 1
    for section in carousel[1:-1]:
        items = section["items"] or [
            "Detail tambahan tidak tersedia pada ringkasan yang tersimpan."
        ]
        chunks = [items[index:index + 4] for index in range(0, len(items), 4)]
        for chunk_index, chunk in enumerate(chunks):
            title = section["title"]
            if chunk_index:
                title = f"{title} (lanjutan)"
            _add_content_slide(
                presentation,
                section["label"],
                title,
                chunk,
                page_number,
            )
            page_number += 1

    _add_reference_slide(presentation, articles)
    output = BytesIO()
    presentation.save(output)
    output.seek(0)
    return output


def _render_generator(
    article_ids,
    result_page=False,
    search_query="",
    selected_ids=None,
):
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
            query_parameters = []
            where_clauses = []
            if search_query:
                where_clauses.append("title LIKE %s")
                query_parameters.append(f"%{search_query}%")
            retained_ids = _parse_article_ids(selected_ids or [])
            if search_query and retained_ids:
                where_clauses.append(
                    "id IN (" + ", ".join(["%s"] * len(retained_ids)) + ")"
                )
                query_parameters.extend(retained_ids)
            where_sql = (
                "WHERE " + " OR ".join(where_clauses) if where_clauses else ""
            )
            order_sql = "COALESCE(published_at, created_at) DESC, created_at DESC"
            if not search_query and retained_ids:
                placeholders = ", ".join(["%s"] * len(retained_ids))
                order_sql = (
                    f"(id IN ({placeholders})) DESC, " + order_sql
                )
                query_parameters.extend(retained_ids)
            cursor.execute(
                f"""
                SELECT id, title, source, published_at
                FROM news_articles
                {where_sql}
                ORDER BY {order_sql}
                LIMIT 100
                """,
                tuple(query_parameters),
            )
            available_articles = cursor.fetchall()
            for article in available_articles:
                localized_date = _wib_datetime(article.get("published_at"))
                article["published_at_display"] = (
                    localized_date.strftime("%d %b %Y, %H:%M")
                    if localized_date
                    else "Tanggal tidak tercatat"
                )
    except (mysql.connector.Error, RuntimeError, ValueError):
        logger.exception("Could not load articles for the content generator")
        return (
            render_template(
                "generator_result.html" if result_page else "generator.html",
                available_articles=[],
                selected_articles=[],
                selected_ids=_parse_article_ids(selected_ids or []),
                search_query=search_query,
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

    selected_ids = (
        [article["id"] for article in selected_articles]
        if result_page
        else _parse_article_ids(selected_ids or [])
    )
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
        search_query=search_query,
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

    if "q" in request.args:
        search_query = request.args.get("q", "").strip()[:200]
        selected_ids = _parse_article_ids(request.args.getlist("selected_id"))
        return _render_generator(
            [],
            search_query=search_query,
            selected_ids=selected_ids,
        )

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


@app.get("/generator/download-pptx")
def download_generator_pptx():
    values = request.args.getlist("article_id")
    values.extend(request.args.getlist("article_ids"))
    article_ids = _parse_article_ids(values)
    if not article_ids or len(article_ids) > GENERATOR_SELECTION_LIMIT:
        return "Pilih antara satu dan lima berita terlebih dahulu.", 400

    try:
        articles = _prepare_generator_articles(_fetch_articles_by_ids(article_ids))
    except (mysql.connector.Error, RuntimeError, ValueError):
        logger.exception("Could not load articles for PowerPoint export")
        return "Data berita tidak dapat dimuat.", 503
    if not articles:
        return "Berita yang dipilih tidak ditemukan.", 404

    try:
        output = _build_carousel_pptx(articles)
    except (KeyError, TypeError, ValueError):
        logger.exception("Could not generate PowerPoint carousel")
        return "File PowerPoint tidak dapat dibuat.", 500

    return send_file(
        output,
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "presentationml.presentation"
        ),
        as_attachment=True,
        download_name=f"carousel-{articles[0]['id']}.pptx",
    )


@app.get("/image-proxy")
def image_proxy():
    image_url = request.args.get("url", "")
    if not _is_allowed_image_url(image_url):
        return "Image URL tidak diizinkan.", 404

    response = None
    try:
        response = requests.get(
            image_url,
            headers={"User-Agent": ARTICLE_USER_AGENT},
            timeout=ARTICLE_REQUEST_TIMEOUT,
            allow_redirects=False,
            stream=True,
        )
        if response.is_redirect:
            location = response.headers.get("Location")
            if not location:
                return "Gambar tidak ditemukan.", 404
            redirected_url = urljoin(image_url, location)
            response.close()
            response = None
            if not _is_allowed_image_url(redirected_url):
                return "URL pengalihan gambar tidak diizinkan.", 404
            response = requests.get(
                redirected_url,
                headers={"User-Agent": ARTICLE_USER_AGENT},
                timeout=ARTICLE_REQUEST_TIMEOUT,
                allow_redirects=False,
                stream=True,
            )

        content_type = response.headers.get("Content-Type", "").split(";", 1)[0].lower()
        if response.status_code != 200 or content_type not in {
            "image/jpeg",
            "image/png",
            "image/webp",
            "image/gif",
        }:
            return "Gambar tidak tersedia.", 404

        content_length = response.headers.get("Content-Length")
        if content_length and int(content_length) > MAX_IMAGE_BYTES:
            return "Ukuran gambar terlalu besar.", 413

        image_data = bytearray()
        for chunk in response.iter_content(chunk_size=64 * 1024):
            image_data.extend(chunk)
            if len(image_data) > MAX_IMAGE_BYTES:
                return "Ukuran gambar terlalu besar.", 413
        if not image_data:
            return "Gambar tidak tersedia.", 404
        return Response(
            bytes(image_data),
            mimetype=content_type,
            headers={
                "Cache-Control": "public, max-age=3600",
                "X-Content-Type-Options": "nosniff",
            },
        )
    except (requests.RequestException, ValueError):
        logger.warning("Could not proxy article image", exc_info=True)
        return "Gambar tidak dapat dimuat.", 404
    finally:
        if response is not None:
            response.close()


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
        for article in articles:
            localized_date = _wib_datetime(article.get("published_at"))
            article["published_at_display"] = (
                localized_date.strftime("%d %b %Y, %H:%M")
                if localized_date
                else "-"
            )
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
