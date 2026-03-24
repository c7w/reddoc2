"""
Scraper for 《求是》杂志 / 求是网 (qstheory.cn).

Footnote format: 来源：《求是》2026年第1期。
If the article has "这是习近平总书记…的讲话", that's added as extra footnote.
"""
import re
import requests
from datetime import date
from bs4 import BeautifulSoup
from urllib.parse import urljoin

from .base import (
    BaseScraper,
    Article,
    extract_article_titles,
    extract_body_paragraphs,
)


class QiushiScraper(BaseScraper):
    source_type = "qiushi"
    display_name = "《求是》"

    CATALOG_URL = "https://www.qstheory.cn/qs/mulu.htm"

    def fetch_article_list(
        self, start_date: date, end_date: date, **kwargs
    ) -> list[Article]:
        """
        Fetch articles from the Qiushi magazine catalog page.
        The catalog lists issues with links to individual articles.
        """
        articles: list[Article] = []
        try:
            resp = requests.get(self.CATALOG_URL, headers=self.HEADERS, timeout=15)
            resp.encoding = "utf-8"
            soup = BeautifulSoup(resp.text, "lxml")
        except Exception as e:
            print(f"  [ERROR] Failed to fetch Qiushi catalog: {e}")
            return articles

        # Find issue links — they usually contain year and issue number
        issue_links: list[tuple[str, str]] = []
        for a_tag in soup.find_all("a", href=True):
            text = a_tag.get_text(strip=True)
            # Match patterns like "2026年第3期" or links to specific issues
            issue_match = re.search(r"(\d{4})年第(\d+)期", text)
            if issue_match:
                year = int(issue_match.group(1))
                issue_num = issue_match.group(2)
                href = a_tag["href"]
                if not href.startswith("http"):
                    href = urljoin(self.CATALOG_URL, href)
                issue_links.append((href, f"{year}年第{issue_num}期"))

        for issue_url, issue_label in issue_links:
            try:
                issue_arts = self._fetch_issue(
                    issue_url, issue_label, start_date, end_date
                )
                articles.extend(issue_arts)
            except Exception as e:
                print(f"  [WARN] Failed to fetch Qiushi issue {issue_label}: {e}")

        articles.sort(key=lambda a: a.date)
        return articles

    def _fetch_issue(
        self,
        issue_url: str,
        issue_label: str,
        start_date: date,
        end_date: date,
    ) -> list[Article]:
        """Fetch articles from a single Qiushi issue page."""
        resp = requests.get(issue_url, headers=self.HEADERS, timeout=15)
        resp.encoding = "utf-8"
        soup = BeautifulSoup(resp.text, "lxml")

        articles: list[Article] = []
        for a_tag in soup.find_all("a", href=True):
            href = a_tag["href"]
            title = a_tag.get_text(strip=True)
            if not title or len(title) < 4:
                continue
            if not href.startswith("http"):
                href = urljoin(issue_url, href)
            if "qstheory.cn" not in href:
                continue
            # Try to extract date from URL path segments
            date_match = re.search(r"/(\d{4})-(\d{2})/(\d{2})/", href)
            if date_match:
                art_date = date(
                    int(date_match.group(1)),
                    int(date_match.group(2)),
                    int(date_match.group(3)),
                )
            else:
                art_date = start_date

            if not (start_date <= art_date <= end_date):
                continue

            source_label = f"《求是》{issue_label}"
            articles.append(
                Article(
                    title=title,
                    source_type=self.source_type,
                    source_label=source_label,
                    url=href,
                    date=art_date,
                    date_str=art_date.isoformat(),
                    footnote=f"来源：{source_label}。",
                )
            )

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
            soup.find("div", class_="highlight")
            or soup.find("div", class_="article")
            or soup.find("div", id="content")
        )
        if content_div is None:
            content_div = soup.find("body")

        content_html = str(content_div) if content_div else ""
        article.content_html = content_html

        article.title_lines = extract_article_titles(content_html)
        if not article.title_lines:
            article.title_lines = [article.title]

        article.body_paragraphs = extract_body_paragraphs(content_html)

        # Extract extra footnote (※这是习近平总书记...)
        article.extra_footnote = self._extract_extra_footnote(content_html)

        return article

    @staticmethod
    def _extract_extra_footnote(content_html: str) -> str:
        if not content_html:
            return ""
        soup = BeautifulSoup(content_html, "lxml")
        for p in soup.find_all("p"):
            text = p.get_text(strip=True)
            if text.startswith("※") or text.startswith("*"):
                match = re.search(r"[※*]\s*(这是.+)", text)
                if match:
                    return match.group(1)
        return ""
