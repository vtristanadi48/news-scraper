import logging
import re
from datetime import datetime, timezone
from urllib.parse import urljoin, urlsplit, urlunsplit

import requests
from bs4 import BeautifulSoup


INDEX_URL = "https://www.kompas.com/"
USER_AGENT = "Mozilla/5.0 (compatible; NewsScraper/1.0)"
REQUEST_TIMEOUT = 15
SOURCE_NAME = "Kompas.com"
_WHITESPACE = re.compile(r"\s+")

logger = logging.getLogger(__name__)


def _clean_text(value: str) -> str:
    return _WHITESPACE.sub(" ", value).strip()


def _article_url(href: str) -> str | None:
    absolute_url = urljoin(INDEX_URL, href)
    parts = urlsplit(absolute_url)
    hostname = (parts.hostname or "").lower()
    if (
        not (hostname == "kompas.com" or hostname.endswith(".kompas.com"))
        or "/read/" not in parts.path
    ):
        return None

    return urlunsplit((parts.scheme, parts.netloc, parts.path, "", ""))


def _find_card(anchor):
    card = anchor.find_parent("article")
    if card is not None:
        return card

    parent = anchor.parent
    for _ in range(4):
        if parent is None:
            break
        if parent.find("p") is not None or parent.find("time") is not None:
            return parent
        parent = parent.parent
    return anchor


def _format_published_at(card) -> str | None:
    time_tag = card.find("time")
    if time_tag is None:
        return None

    value = time_tag.get("datetime") or time_tag.get_text(" ", strip=True)
    if not value:
        return None

    try:
        published = datetime.fromisoformat(value.strip().replace("Z", "+00:00"))
    except ValueError:
        return None

    if published.tzinfo is not None:
        published = published.astimezone(timezone.utc).replace(tzinfo=None)
    return published.strftime("%Y-%m-%d %H:%M:%S")


def fetch_articles(limit: int = 10) -> list[dict]:
    """Fetch recent article candidates from the official Kompas.com homepage."""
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
        logger.exception("Could not retrieve the Kompas.com homepage")
        raise

    soup = BeautifulSoup(response.content, "html.parser")
    articles = []
    seen_urls = set()
    for anchor in soup.select("a[href*='/read/']"):
        url = _article_url(anchor.get("href", ""))
        if not url or url in seen_urls:
            continue

        heading = anchor.find(["h1", "h2", "h3", "h4"])
        title = _clean_text(
            heading.get_text(" ", strip=True)
            if heading is not None
            else anchor.get_text(" ", strip=True)
        )
        if not title:
            image = anchor.find("img", alt=True)
            title = _clean_text(image.get("alt", "")) if image else ""
        if not title:
            continue

        card = _find_card(anchor)
        summary_tag = card.find("p")
        summary = (
            _clean_text(summary_tag.get_text(" ", strip=True))
            if summary_tag is not None
            else ""
        )
        if summary == title:
            summary = ""

        seen_urls.add(url)
        articles.append(
            {
                "title": title,
                "url": url,
                "source": SOURCE_NAME,
                "published_at": _format_published_at(card),
                "summary": summary,
            }
        )
        if len(articles) >= limit:
            break

    return articles