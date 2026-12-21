from importlib import import_module

from db import insert_article, log_worker_run, url_exists


SCRAPER_NAMES = ("antara", "kompas", "detik", "tempo", "cnbc")
ARTICLES_PER_SOURCE = 2
CANDIDATE_LIMIT = 10


def main() -> None:
    total_new_articles = 0
    failures = []

    for source in SCRAPER_NAMES:
        source_new_articles = 0
        try:
            scraper = import_module(f"scrapers.{source}")
            articles = scraper.fetch_articles(limit=CANDIDATE_LIMIT)

            for article in articles:
                if source_new_articles >= ARTICLES_PER_SOURCE:
                    break

                if url_exists(article["url"]):
                    continue

                if insert_article(article):
                    source_new_articles += 1
                    total_new_articles += 1

            print(
                f"{source}: {source_new_articles} berita baru "
                f"(maksimal {ARTICLES_PER_SOURCE})"
            )
        except Exception as exc:
            failures.append(f"{source}: {exc}")
            print(f"{source}: gagal - {exc}")

    if total_new_articles == ARTICLES_PER_SOURCE * len(SCRAPER_NAMES):
        status = "success"
    elif total_new_articles:
        status = "partial"
    else:
        status = "failed"

    notes = "; ".join(failures)
    print(
        f"Ringkasan: {total_new_articles}/"
        f"{ARTICLES_PER_SOURCE * len(SCRAPER_NAMES)} berita baru; "
        f"status={status}"
    )
    log_worker_run(total_new_articles, status, notes)


if __name__ == "__main__":
    main()