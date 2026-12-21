import logging
import time

import feedparser
import requests
from bs4 import BeautifulSoup


FEED_URL = "https://www.cnbcindonesia.com/news/rss"
USER_AGENT = "Mozilla/5.0 (compatible; NewsScraper/1.0)"
REQUEST_TIMEOUT = 15
SOURCE_NAME = "CNBC Indonesia"

logger = logging.getLogger(__name__)


def _format_published_at(entry: dict) -> str | None:
    published = entry.get("published_parsed") or entry.get("updated_parsed")
    if published is None:
        return None

    try:
        return time.strftime("%Y-%m-%d %H:%M:%S", published)
    except (OverflowError, TypeError, ValueError):
        return None


def _clean_summary(value: str) -> str:
    return " ".join(BeautifulSoup(value, "html.parser").get_text(" ").split())


def fetch_articles(limit: int = 10) -> list[dict]:
    """Fetch recent article candidates from the CNBC Indonesia RSS feed."""
    if limit <= 0:
        return []

    try:
        response = requests.get(
            FEED_URL,
            headers={"User-Agent": USER_AGENT},
            timeout=REQUEST_TIMEOUT,
        )
        response.raise_for_status()
    except requests.RequestException:
        logger.exception("Could not retrieve the CNBC Indonesia RSS feed")
        raise

    feed = feedparser.parse(response.content)
    if feed.bozo and not feed.entries:
        raise ValueError("The CNBC Indonesia RSS feed could not be parsed")

    articles = []
    seen_urls = set()
    for entry in feed.entries:
        title = " ".join(entry.get("title", "").split())
        url = entry.get("link", "").strip()
        if not title or not url or url in seen_urls:
            continue

        seen_urls.add(url)
        articles.append(
            {
                "title": title,
                "url": url,
                "source": SOURCE_NAME,
                "published_at": _format_published_at(entry),
                "summary": _clean_summary(
                    entry.get("summary", entry.get("description", ""))
                ),
            }
        )
        if len(articles) >= limit:
            break

    return articles
