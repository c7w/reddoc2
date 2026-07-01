"""
Scraper for 《求是》杂志 / 求是网 (qstheory.cn).

Site structure:
  Catalog  → https://www.qstheory.cn/qs/mulu.htm
  Year     → e.g. /20251231/{hash}/c.html  (lists issues for 2026)
  Issue    → e.g. /20260314/{hash}/c.html  (lists articles for issue 6)
  Article  → e.g. /20260314/{hash}/c.html  (individual article)

Footnote format: 来源：《求是》2026年第6期。
Extra footnote: 这是习近平总书记…的讲话的一部分。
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
    normalize_text_line,
)

RE_ISSUE_LABEL = re.compile(r"《求是》(\d{4})年第(\d+)期")
RE_URL_DATE = re.compile(r"/(\d{4})(\d{2})(\d{2})/")


class QiushiScraper(BaseScraper):
    source_type = "qiushi"
    display_name = "《求是》"

    CATALOG_URL = "https://www.qstheory.cn/qs/mulu.htm"

    def fetch_article_list(
        self, start_date: date, end_date: date, **kwargs
    ) -> list[Article]:
        articles: list[Article] = []

        # Step 1: Fetch catalog page → get year links
        try:
            resp = requests.get(self.CATALOG_URL, headers=self.HEADERS, timeout=15)
            resp.encoding = "utf-8"
            soup = BeautifulSoup(resp.text, "lxml")
        except Exception as e:
            print(f"  [ERROR] Failed to fetch Qiushi catalog: {e}")
            return articles

        year_links: list[tuple[str, str]] = []
        for a_tag in soup.find_all("a", href=True):
            text = a_tag.get_text(strip=True)
            href = urljoin(self.CATALOG_URL, a_tag["href"])
            # Look for year links like "2026年", "2025年"
            year_match = re.match(r"(\d{4})年$", text)
            if year_match:
                year = int(year_match.group(1))
                if year >= start_date.year and year <= end_date.year:
                    year_links.append((href, text))

        # Step 2: For each year, fetch issue list
        for year_url, year_text in year_links:
            try:
                resp = requests.get(year_url, headers=self.HEADERS, timeout=15)
                resp.encoding = "utf-8"
                soup = BeautifulSoup(resp.text, "lxml")
            except Exception as e:
                print(f"  [WARN] Failed to fetch Qiushi year {year_text}: {e}")
                continue

            for a_tag in soup.find_all("a", href=True):
                text = a_tag.get_text(strip=True)
                href = urljoin(year_url, a_tag["href"])
                m = RE_ISSUE_LABEL.search(text)
                if not m:
                    continue
                issue_year = int(m.group(1))
                issue_num = m.group(2)
                issue_label = f"《求是》{issue_year}年第{issue_num}期"

                # Step 3: Fetch articles from this issue
                try:
                    issue_arts = self._fetch_issue_articles(
                        href, issue_label, start_date, end_date
                    )
                    articles.extend(issue_arts)
                except Exception as e:
                    print(f"  [WARN] Failed to fetch issue {issue_label}: {e}")

        articles.sort(key=lambda a: a.date)
        return articles

    def _fetch_issue_articles(
        self,
        issue_url: str,
        issue_label: str,
        start_date: date,
        end_date: date,
    ) -> list[Article]:
        resp = requests.get(issue_url, headers=self.HEADERS, timeout=15)
        resp.encoding = "utf-8"
        soup = BeautifulSoup(resp.text, "lxml")

        articles: list[Article] = []
        seen: set[str] = set()

        for a_tag in soup.find_all("a", href=True):
            href = urljoin(issue_url, a_tag["href"])
            title = a_tag.get_text(strip=True)
            if not title or len(title) < 4:
                continue
            if href in seen:
                continue
            if "qstheory.cn" not in href:
                continue
            # Skip navigation / non-article links
            if href == issue_url:
                continue
            if "sitemap" in href or "qssyggw" in href:
                continue

            seen.add(href)

            # Extract date from URL
            dm = RE_URL_DATE.search(href)
            if dm:
                art_date = date(int(dm.group(1)), int(dm.group(2)), int(dm.group(3)))
            else:
                art_date = start_date

            if not (start_date <= art_date <= end_date):
                continue

            articles.append(
                Article(
                    title=title,
                    source_type=self.source_type,
                    source_label=issue_label,
                    url=href,
                    date=art_date,
                    date_str=art_date.isoformat(),
                    footnote=f"来源：{issue_label}。",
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
            or soup.find("div", class_="content")
        )
        if content_div is None:
            content_div = soup.find("body")

        content_html = str(content_div) if content_div else ""
        article.content_html = content_html

        article.title_lines = extract_article_titles(content_html)
        if not article.title_lines:
            page_title = soup.find("title")
            if page_title:
                article.title_lines = [page_title.get_text(strip=True).split("-")[0].strip()]
            elif article.title:
                article.title_lines = [article.title]

        if not article.title and article.title_lines:
            article.title = article.title_lines[0]

        issue_label = self._extract_issue_label(soup)
        if not article.source_label or article.source_label == "《求是》":
            article.source_label = issue_label or "《求是》"
        if not article.footnote or article.footnote == "来源：《求是》。":
            article.footnote = f"来源：{article.source_label}。"

        article.extra_footnote, extra_line = self._extract_extra_footnote(content_html)
        article.body_paragraphs = extract_body_paragraphs(
            content_html,
            strip_prefixes=self._source_strip_prefixes(article),
            drop_exact_lines=[extra_line] if extra_line else [],
        )

        return article

    @staticmethod
    def _extract_issue_label(soup: BeautifulSoup) -> str:
        """Find 《求是》YYYY年第N期 from article metadata or nearby page text."""
        candidates: list[str] = []
        for selector in [
            "meta[name='source']",
            "meta[name='publishsource']",
            "meta[property='article:published_time']",
            "title",
        ]:
            el = soup.select_one(selector)
            if not el:
                continue
            candidates.append(el.get("content", "") if el.name == "meta" else el.get_text(" ", strip=True))
        body_text = soup.get_text(" ", strip=True)
        candidates.append(body_text[:5000])

        for text in candidates:
            match = RE_ISSUE_LABEL.search(text or "")
            if match:
                return f"《求是》{match.group(1)}年第{match.group(2)}期"
        return ""

    @staticmethod
    def _extract_extra_footnote(content_html: str) -> tuple[str, str]:
        if not content_html:
            return "", ""
        soup = BeautifulSoup(content_html, "lxml")
        for p in soup.find_all("p"):
            text = normalize_text_line(p.get_text(" ", strip=False))
            if text.startswith("※") or text.startswith("*"):
                match = re.search(r"[※*]\s*(这是.+)", text)
                if match:
                    return match.group(1), text
        return "", ""

    @staticmethod
    def _source_strip_prefixes(article: Article) -> list[str]:
        prefixes = [
            article.footnote,
            article.footnote.rstrip("。"),
            f"来源：{article.source_label}。",
            f"来源：{article.source_label}",
            article.source_label,
        ]
        return [normalize_text_line(prefix) for prefix in prefixes if prefix]
