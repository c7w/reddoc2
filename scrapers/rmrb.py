"""
Scraper for 《人民日报》电子版 (paper.people.com.cn).

Footnote format: 来源：《人民日报》2026年3月2日第09版。

The electronic edition URL pattern:
  https://paper.people.com.cn/rmrb/pc/layout/YYYYMM/DD/node_01.html
Each "node" is a page/version of the newspaper.
"""
import re
import requests
from datetime import date, timedelta
from bs4 import BeautifulSoup
from urllib.parse import urljoin

from .base import (
    BaseScraper,
    Article,
    extract_body_paragraphs,
    merge_segments,
    parse_segments,
    normalize_quotes,
    normalize_text_line,
)


class RmrbScraper(BaseScraper):
    source_type = "rmrb"
    display_name = "《人民日报》"

    BASE_URL = "https://paper.people.com.cn/rmrb/pc/layout"

    def _layout_url(self, d: date, node: str = "node_01") -> str:
        return f"{self.BASE_URL}/{d.strftime('%Y%m')}/{d.strftime('%d')}/{node}.html"

    def fetch_article_list(
        self, start_date: date, end_date: date, **kwargs
    ) -> list[Article]:
        articles: list[Article] = []
        current = start_date
        while current <= end_date:
            try:
                arts = self._fetch_day(current)
                articles.extend(arts)
            except Exception as e:
                print(f"  [WARN] Failed to fetch RMRB for {current}: {e}")
            current += timedelta(days=1)
        return articles

    def _fetch_day(self, d: date) -> list[Article]:
        """Fetch all articles from all pages for a single day."""
        front_url = self._layout_url(d, "node_01")
        try:
            resp = requests.get(front_url, headers=self.HEADERS, timeout=15)
            resp.encoding = "utf-8"
        except Exception:
            return []

        if resp.status_code != 200:
            return []

        soup = BeautifulSoup(resp.text, "lxml")
        articles: list[Article] = []
        seen_urls: set[str] = set()

        # Discover all page nodes from the front page navigation
        page_nodes = ["node_01"]
        for a_tag in soup.find_all("a", href=True):
            href = a_tag["href"]
            node_match = re.search(r"(node_\d+)\.html", href)
            if node_match and node_match.group(1) not in page_nodes:
                page_nodes.append(node_match.group(1))

        for node in page_nodes:
            page_num = node.replace("node_", "")
            page_url = self._layout_url(d, node)
            try:
                if node != "node_01":
                    resp = requests.get(page_url, headers=self.HEADERS, timeout=15)
                    resp.encoding = "utf-8"
                    soup = BeautifulSoup(resp.text, "lxml")

                for a_tag in soup.find_all("a", href=True):
                    href = a_tag["href"]
                    # Article links look like: content_XXXXXXX.html or nw.D...
                    if "content_" not in href and "nw." not in href:
                        continue
                    full_url = urljoin(page_url, href)
                    if full_url in seen_urls:
                        continue
                    seen_urls.add(full_url)

                    title = a_tag.get_text(strip=True)
                    if not title or len(title) < 2:
                        continue

                    source_label = (
                        f"《人民日报》{d.year}年{d.month}月{d.day}日"
                        f"第{page_num}版"
                    )
                    articles.append(
                        Article(
                            title=title,
                            source_type=self.source_type,
                            source_label=source_label,
                            url=full_url,
                            date=d,
                            date_str=d.isoformat(),
                            footnote=f"来源：{source_label}。",
                        )
                    )
            except Exception as e:
                print(f"  [WARN] Failed to fetch RMRB page {node} on {d}: {e}")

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
            soup.find("div", id="ozoom")
            or soup.find("div", class_="article")
            or soup.find("div", class_="text_c")
        )
        if content_div is None:
            content_div = soup.find("body")

        content_html = str(content_div) if content_div else ""
        article.content_html = content_html

        # Extract titles from centered bold paragraphs
        title_lines: list[str] = []
        if content_div:
            for p in content_div.find_all("p"):
                classes = p.get("class", [])
                is_centered = any("center" in c.lower() for c in classes)
                style = p.get("style", "")
                if "text-align" in style and "center" in style:
                    is_centered = True
                if not is_centered:
                    if title_lines:
                        break
                    continue
                text = p.get_text(strip=True)
                if text:
                    title_lines.append(text)

        article.title_lines = title_lines if title_lines else [article.title]
        if not article.title and article.title_lines:
            article.title = article.title_lines[0]
        if not article.footnote:
            article.footnote = "来源：《人民日报》。"
        if not article.source_label:
            article.source_label = "《人民日报》"
        article.extra_footnote, extra_line = self._extract_extra_footnote(content_html)
        article.body_paragraphs = extract_body_paragraphs(
            content_html,
            strip_prefixes=self._source_strip_prefixes(article),
            drop_exact_lines=[extra_line] if extra_line else [],
        )

        # footnote was pre-set from the page number info during list fetch
        # but also check for extra footnote text
        return article

    @staticmethod
    def _extract_extra_footnote(content_html: str) -> tuple[str, str]:
        """Check for ※这是习近平总书记... type descriptions."""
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
