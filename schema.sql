CREATE DATABASE IF NOT EXISTS news_scraper
    CHARACTER SET utf8mb4
    COLLATE utf8mb4_unicode_ci;

USE news_scraper;

CREATE TABLE IF NOT EXISTS news_articles (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    title VARCHAR(500) NOT NULL,
    url VARCHAR(768) NOT NULL,
    source VARCHAR(100) NOT NULL,
    published_at DATETIME NULL,
    summary TEXT,
    created_at TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,
    PRIMARY KEY (id),
    UNIQUE KEY uq_news_articles_url (url)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS scraper_logs (
    id BIGINT UNSIGNED NOT NULL AUTO_INCREMENT,
    run_at DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
    total_new_articles INT NOT NULL,
    status ENUM('success', 'partial', 'failed') NOT NULL,
    notes TEXT NULL,
    PRIMARY KEY (id)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;