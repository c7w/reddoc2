"""
Scraper for 新华社 / 新华网 (news.cn).

The primary domain is now news.cn (xinhuanet.com redirects there).
Article URLs: https://www.news.cn/{section}/YYYYMMDD/{hash}/c.html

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
)

# Match date in news.cn URL: /YYYYMMDD/
RE_URL_DATE = re.compile(r"/(\d{4})(\d{2})(\d{2})/[0-9a-f]+/c\.html")

# Xinhua source line — may or may not include 年
RE_XINHUA_SOURCE = re.compile(
    r"((?:新华社|人民日报|光明日报|中新社|中央广播电视总台)"
    r"(.{0,10}?)(\d{1,4}年)?(\d{1,2})月(\d{1,2})日电)"
)

# Sections to scrape from the homepage / sub-pages
SCRAPE_URLS = [
    "https://www.news.cn/",
    "https://www.news.cn/politics/leaders/xijinping/index.htm",
    "https://www.news.cn/politics/xxjxs/index.htm",
]


class XinhuaScraper(BaseScraper):
    source_type = "xinhua"
    display_name = "新华社"

    def fetch_article_list(
        self, start_date: date, end_date: date, **kwargs
    ) -> list[Article]:
        articles: list[Article] = []
        seen_urls: set[str] = set()

        for page_url in SCRAPE_URLS:
            try:
                resp = requests.get(page_url, headers=self.HEADERS, timeout=15)
                resp.encoding = "utf-8"
                if resp.status_code != 200:
                    continue
                soup = BeautifulSoup(resp.text, "lxml")

                for a_tag in soup.find_all("a", href=True):
                    href = a_tag["href"]
                    if not href.startswith("http"):
                        if href.startswith("//"):
                            href = "https:" + href
                        elif href.startswith("/"):
                            href = "https://www.news.cn" + href
                        else:
                            continue

                    if href in seen_urls:
                        continue

                    m = RE_URL_DATE.search(href)
                    if not m:
                        continue

                    art_date = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                    if not (start_date <= art_date <= end_date):
                        continue

                    # Skip non-article links (photos, videos, etc.)
                    if "/photo/" in href or "/video/" in href:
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

        content_div = (
            soup.find("span", id="detailContent")
            or soup.find("div", id="detail")
            or soup.find("div", class_="content")
            or soup.find("div", id="p-detail")
            or soup.find("article")
        )
        if content_div is None:
            content_div = soup.find("body")

        content_html = str(content_div) if content_div else ""
        article.content_html = content_html

        article.footnote = self._extract_xinhua_footnote(content_html, article.date)
        if not article.footnote:
            article.footnote = "来源：新华社。"
        article.source_label = article.footnote if article.footnote else "新华社"

        article.title_lines = extract_article_titles(content_html)
        if not article.title_lines:
            # Try <title> tag as fallback
            page_title = soup.find("title")
            if page_title:
                article.title_lines = [page_title.get_text(strip=True).split("-")[0].strip()]
            elif article.title:
                article.title_lines = [article.title]

        if not article.title and article.title_lines:
            article.title = article.title_lines[0]

        article.body_paragraphs = extract_body_paragraphs(
            content_html, source_footnote=article.footnote
        )

        return article

    def _extract_xinhua_footnote(self, content_html: str, article_date: date | None = None) -> str:
        """
        Extract "新华社XX X月X日电" from article body.
        Per requirements, the footnote must include the year.
        If the original text omits the year, we add it from article_date.
        """
        if not content_html:
            return ""
        soup = BeautifulSoup(content_html, "lxml")
        for p in soup.find_all("p"):
            text = p.get_text(strip=True)
            if not text:
                continue
            # Skip image captions (楷体 styled)
            style = p.find("span", style=True)
            if style and "楷体" in (style.get("style") or ""):
                continue
            strong_tags = p.find_all("strong")
            if strong_tags and all(
                child.name in ("strong", "b", "span")
                or (isinstance(child, str) and not child.strip())
                for child in p.children
            ):
                continue
            match = RE_XINHUA_SOURCE.search(text)
            if match:
                full = match.group(1)
                has_year = match.group(3)
                if not has_year and article_date:
                    # Insert year before the month
                    month = match.group(4)
                    insert_pos = full.find(f"{month}月")
                    if insert_pos >= 0:
                        full = full[:insert_pos] + f"{article_date.year}年" + full[insert_pos:]
                return full
            break
        return ""
