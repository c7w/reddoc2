"""
Scraper for 新华社 / 新华网 (news.cn).

The primary domain is now news.cn (xinhuanet.com redirects there).
Article URLs: https://www.news.cn/{section}/YYYYMMDD/{hash}/c.html

Footnote format: 新华社北京2026年3月5日电。
"""
import re
import requests
from datetime import date
from dataclasses import dataclass, field
from bs4 import BeautifulSoup

from .base import (
    BaseScraper,
    Article,
    extract_article_titles,
    extract_body_paragraphs,
    is_caption_paragraph,
    is_title_block,
    normalize_text_line,
)

# Match date in common news.cn / xinhuanet URL forms
RE_URL_DATE_PATTERNS = [
    re.compile(r"/(\d{4})(\d{2})(\d{2})/[0-9a-f]+/c\.html"),
    re.compile(r"/(\d{4})-(\d{2})/(\d{2})/c_[^.]+\.htm"),
]

# Xinhua source line — may or may not include 年 or inline reporter
RE_XINHUA_SOURCE = re.compile(
    r"^(?P<prefix>"
    r"(?P<agency>新华社|新华网|人民日报|光明日报|中新社|中央广播电视总台)"
    r"(?P<location>.{0,12}?)"
    r"(?:(?P<year>\d{4})年)?(?P<month>\d{1,2})月(?P<day>\d{1,2})日电"
    r"(?:[（(](?P<inline_reporter>记者[^）)]{1,40})[）)])?"
    r")"
)
RE_XINHUA_REPORTER_LINE = re.compile(
    r"^(?:新华社|新华网)?(?:“新华视点”)?记者[^。！？]{1,50}$"
)

# Sections to scrape from the homepage / sub-pages
SCRAPE_URLS = [
    "https://www.news.cn/",
    "https://www.news.cn/politics/leaders/xijinping/index.htm",
    "https://www.news.cn/politics/xxjxs/index.htm",
]


@dataclass
class XinhuaLeadInfo:
    footnote: str = ""
    source_label: str = ""
    strip_prefixes: list[str] = field(default_factory=list)
    drop_lines: list[str] = field(default_factory=list)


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

                    art_date = self._extract_date_from_url(href)
                    if not art_date:
                        continue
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

        url_date = self._extract_date_from_url(article.url)
        if url_date is not None:
            article.date = url_date
            article.date_str = url_date.isoformat()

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

        lead_info = self._extract_xinhua_lead(
            content_html,
            article.date,
            article.title_lines,
        )
        article.footnote = lead_info.footnote
        if not article.footnote:
            article.footnote = "来源：新华社。"
        article.source_label = lead_info.source_label or article.footnote or "新华社"

        article.body_paragraphs = extract_body_paragraphs(
            content_html,
            strip_prefixes=lead_info.strip_prefixes,
            drop_exact_lines=lead_info.drop_lines,
        )

        return article

    @staticmethod
    def _extract_date_from_url(url: str) -> date | None:
        for pattern in RE_URL_DATE_PATTERNS:
            match = pattern.search(url)
            if not match:
                continue
            try:
                return date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
            except ValueError:
                return None
        return None

    def _extract_xinhua_lead(
        self,
        content_html: str,
        article_date: date | None = None,
        title_lines: list[str] | None = None,
    ) -> XinhuaLeadInfo:
        """Extract source metadata and body cleanup hints from the lead."""
        if not content_html:
            return XinhuaLeadInfo()

        soup = BeautifulSoup(content_html, "lxml")
        candidates: list[str] = []
        for p in soup.find_all("p"):
            text = normalize_text_line(p.get_text(" ", strip=False))
            if not text:
                continue
            if is_caption_paragraph(p, text):
                continue
            if is_title_block(p):
                continue
            candidates.append(text)
            if len(candidates) >= 4:
                break

        if not candidates:
            return XinhuaLeadInfo()

        lead = candidates[0]
        match = RE_XINHUA_SOURCE.match(lead)
        if not match:
            return XinhuaLeadInfo()

        agency = match.group("agency")
        location = match.group("location") or ""
        year = match.group("year") or (str(article_date.year) if article_date else "")
        month = match.group("month")
        day = match.group("day")
        raw_prefix = match.group("prefix")

        footnote_core = f"{agency}{location}{year}年{month}月{day}日电" if year else raw_prefix
        footnote = f"{footnote_core}。"
        drop_lines: list[str] = []

        remainder = normalize_text_line(lead[len(raw_prefix):])
        if remainder and self._looks_like_title_line(remainder, title_lines or []):
            drop_lines.append(remainder)

        if len(candidates) > 1 and RE_XINHUA_REPORTER_LINE.match(candidates[1]):
            drop_lines.append(candidates[1])

        return XinhuaLeadInfo(
            footnote=footnote,
            source_label=footnote.rstrip("。"),
            strip_prefixes=[raw_prefix],
            drop_lines=drop_lines,
        )

    @staticmethod
    def _looks_like_title_line(text: str, title_lines: list[str]) -> bool:
        text = normalize_text_line(text)
        if not text:
            return False

        if text.startswith(("题：", "题:")):
            return True

        normalized_titles = {
            normalize_text_line(title).lstrip("题：").lstrip("题:") for title in title_lines if title
        }
        normalized_text = text.lstrip("题：").lstrip("题:")
        if normalized_text in normalized_titles:
            return True

        return len(text) <= 80 and not any(mark in text for mark in "。！？")
