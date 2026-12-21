import logging
import re
from datetime import datetime, timezone
from urllib.parse import urljoin, urlsplit, urlunsplit

import requests
from bs4 import BeautifulSoup


INDEX_URL = "https://news.detik.com/indeks"
USER_AGENT = "Mozilla/5.0 (compatible; NewsScraper/1.0)"
REQUEST_TIMEOUT = 15
SOURCE_NAME = "Detik.com"
_WHITESPACE = re.compile(r"\s+")

logger = logging.getLogger(__name__)


def _clean_text(value: str) -> str:
    return _WHITESPACE.sub(" ", value).strip()


def _article_url(href: str) -> str | None:
    absolute_url = urljoin(INDEX_URL, href)
    parts = urlsplit(absolute_url)
    hostname = (parts.hostname or "").lower()
    if (
        not (hostname == "detik.com" or hostname.endswith(".detik.com"))
        or re.search(r"/d-\d+(?:/|$)", parts.path) is None
    ):
        return None

    return urlunsplit((parts.scheme, parts.netloc, parts.path, "", ""))


def _format_published_at(card) -> str | None:
    date_tag = card.select_one(".media__date [d-time], time[datetime]")
    if date_tag is None:
        return None

    timestamp = date_tag.get("d-time")
    if timestamp:
        try:
            published = datetime.fromtimestamp(int(timestamp), tz=timezone.utc)
        except (OverflowError, OSError, TypeError, ValueError):
            return None
        return published.replace(tzinfo=None).strftime("%Y-%m-%d %H:%M:%S")

    value = date_tag.get("datetime", "")
    try:
        published = datetime.fromisoformat(value.strip().replace("Z", "+00:00"))
    except ValueError:
        return None

    if published.tzinfo is not None:
        published = published.astimezone(timezone.utc).replace(tzinfo=None)
    return published.strftime("%Y-%m-%d %H:%M:%S")


def fetch_articles(limit: int = 10) -> list[dict]:
    """Fetch recent article candidates from the Detik.com news index."""
    if limit <= 0:
        return []

    try:
        response = requests.get(
            INDEX_URL,
            headers={"User-Agent": USER_AGENT},
            timeout=REQUEST_TIMEOUT,
        )
        response.raise_for_status()
    except requests.RequestException:
        logger.exception("Could not retrieve the Detik.com news index")
        raise

    soup = BeautifulSoup(response.content, "html.parser")
    articles = []
    seen_urls = set()
    for card in soup.select("article.list-content__item"):
        anchor = card.select_one(
            ".media__title a[href], h1 a[href], h2 a[href], h3 a[href], h4 a[href]"
        )
        if anchor is None:
            continue

        url = _article_url(anchor.get("href", "").strip())
        if not url or url in seen_urls:
            continue

        title = _clean_text(anchor.get_text(" ", strip=True))
        if not title:
            image = anchor.find("img", alt=True)
            title = _clean_text(image.get("alt", "")) if image else ""
        if not title:
            continue

        seen_urls.add(url)
        summary_tag = card.select_one(".media__desc, p")
        articles.append(
            {
                "title": title,
                "url": url,
                "source": SOURCE_NAME,
                "published_at": _format_published_at(card),
                "summary": (
                    _clean_text(summary_tag.get_text(" ", strip=True))
                    if summary_tag is not None
                    else ""
                ),
            }
        )
        if len(articles) >= limit:
            break

    return articles
