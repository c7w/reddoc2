"""
Scraper for 新华社 / 新华网 (xinhuanet.com).

Articles from Xinhua typically start with "新华社[地点]xx年xx月xx日电".
Footnote format: 新华社北京2026年3月5日电。
"""
import re
import requests
from datetime import date
from bs4 import BeautifulSoup

from .base import (
    BaseScraper,
    Article,
    extract_article_titles,
    extract_body_paragraphs,
    normalize_quotes,
)

# Pattern: 新华社XX xx年xx月xx日电 or 新华社XX xx月xx日电
RE_XINHUA_SOURCE = re.compile(
    r"((?:新华社|人民日报|光明日报|中新社|中央广播电视总台)"
    r".{0,10}?\d{1,4}年?\d{1,2}月\d{1,2}日电)"
)


class XinhuaScraper(BaseScraper):
    source_type = "xinhua"
    display_name = "新华社"

    def fetch_article_list(
        self, start_date: date, end_date: date, **kwargs
    ) -> list[Article]:
        """
        Fetch recent articles from xinhuanet.com homepage.
        Xinhua doesn't have a clean date-range API, so we scrape the main
        news listing pages and filter by date.
        """
        articles: list[Article] = []
        urls_to_try = [
            "https://www.xinhuanet.com/politics/leaders/xjp/index.htm",
            "https://www.xinhuanet.com/home.htm",
        ]

        seen_urls: set[str] = set()

        for page_url in urls_to_try:
            try:
                resp = requests.get(page_url, headers=self.HEADERS, timeout=15)
                resp.encoding = "utf-8"
                soup = BeautifulSoup(resp.text, "lxml")

                for a_tag in soup.find_all("a", href=True):
                    href = a_tag["href"]
                    if not href.startswith("http"):
                        if href.startswith("//"):
                            href = "https:" + href
                        elif href.startswith("/"):
                            href = "https://www.xinhuanet.com" + href
                        else:
                            continue

                    if href in seen_urls:
                        continue

                    # xinhuanet article URLs contain date: /2026-03/05/c_...
                    date_match = re.search(r"/(\d{4})-(\d{2})/(\d{2})/", href)
                    if not date_match:
                        continue

                    art_date = date(
                        int(date_match.group(1)),
                        int(date_match.group(2)),
                        int(date_match.group(3)),
                    )
                    if not (start_date <= art_date <= end_date):
                        continue

                    title = a_tag.get_text(strip=True)
                    if not title or len(title) < 4:
                        continue

                    seen_urls.add(href)
                    articles.append(
                        Article(
                            title=title,
                            source_type=self.source_type,
                            url=href,
                            date=art_date,
                            date_str=art_date.isoformat(),
                        )
                    )
            except Exception as e:
                print(f"  [WARN] Failed to fetch {page_url}: {e}")

        articles.sort(key=lambda a: a.date)
        return articles

    def fetch_article_detail(self, article: Article) -> Article:
        """Fetch full article HTML and extract body, footnote, titles."""
        if not article.url:
            return article

        try:
            resp = requests.get(article.url, headers=self.HEADERS, timeout=15)
            resp.encoding = "utf-8"
            html = resp.text
        except Exception as e:
            print(f"  [ERROR] Failed to fetch {article.url}: {e}")
            return article

        soup = BeautifulSoup(html, "lxml")

        # Try to find article content container
        content_div = (
            soup.find("div", id="detail")
            or soup.find("div", class_="article")
            or soup.find("div", id="p-detail")
        )
        if content_div is None:
            content_div = soup.find("body")

        content_html = str(content_div) if content_div else ""
        article.content_html = content_html

        # Extract footnote (新华社...电)
        article.footnote = self._extract_xinhua_footnote(content_html)

        # Extract titles
        article.title_lines = extract_article_titles(content_html)
        if not article.title_lines:
            article.title_lines = [article.title]

        # Extract body
        article.body_paragraphs = extract_body_paragraphs(
            content_html, source_footnote=article.footnote
        )

        return article

    @staticmethod
    def _extract_xinhua_footnote(content_html: str) -> str:
        if not content_html:
            return ""
        soup = BeautifulSoup(content_html, "lxml")
        for p in soup.find_all("p"):
            text = p.get_text(strip=True)
            if not text:
                continue
            # Skip title-only paragraphs
            strong_tags = p.find_all("strong")
            if strong_tags and all(
                child.name in ("strong", "b")
                or (isinstance(child, str) and not child.strip())
                for child in p.children
            ):
                continue
            match = RE_XINHUA_SOURCE.search(text)
            if match:
                return match.group(1)
            break
        return ""
