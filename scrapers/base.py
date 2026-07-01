"""
Base scraper and Article data model.

Article is the fundamental unit — an independent entity that can come from
web scraping or manual input.
"""
import re
import uuid
from dataclasses import dataclass, field, asdict
from datetime import date, datetime
from typing import Optional

from bs4 import BeautifulSoup, NavigableString


@dataclass
class Article:
    """
    A single article, independent of any collection.

    Fields
    ------
    id          : Unique identifier (UUID string).
    title       : Display title.
    source_type : One of "xinhua", "rmrb", "qiushi", "gov", "people", "manual".
    source_label: Human-readable source, e.g. "新华社北京2026年3月5日电".
    url         : Original URL (empty for manual articles).
    date        : Publication date.
    content_html: Raw HTML body (empty for manual articles that provide text).
    footnote    : Primary footnote text.
    extra_footnote: Secondary footnote (e.g. "这是习近平总书记…的讲话").
    title_lines : Title broken into display lines.
    body_paragraphs: Rich-text segments list.
                     Each paragraph: [{"text": str, "bold": bool}, ...]
    """
    id: str = field(default_factory=lambda: uuid.uuid4().hex[:12])
    title: str = ""
    source_type: str = "manual"
    source_label: str = ""
    url: str = ""
    date: date = field(default_factory=date.today)
    date_str: str = ""
    content_html: str = ""
    footnote: str = ""
    extra_footnote: str = ""
    title_lines: list[str] = field(default_factory=list)
    body_paragraphs: list[list[dict]] = field(default_factory=list)

    def to_dict(self) -> dict:
        d = asdict(self)
        d["date"] = self.date.isoformat()
        return d

    @classmethod
    def from_dict(cls, d: dict) -> "Article":
        d = dict(d)
        if isinstance(d.get("date"), str):
            d["date"] = date.fromisoformat(d["date"])
        return cls(**{k: v for k, v in d.items() if k in cls.__dataclass_fields__})


# ─── Shared text utilities ────────────────────────────

RE_REPORTER = re.compile(r"[（\(]\s*记者[^）\)]{1,30}[）\)]\s*$")
RE_CAPTION_CREDIT = re.compile(
    r"(?:新华社记者[^。]{0,24}摄|新华社发|人民图片[^。]{0,24}(?:摄|/摄)|"
    r"[^。]{0,24}(?:供图|制图|摄制|摄影)|[^。]{0,24}/摄)\s*$"
)
RE_STAFF_LINE = re.compile(
    r"^(?:"
    r"(?:责任编辑|编辑|责编|校对|审核|监制|统筹|策划|制作|出品)"
    r"|(?:文字|文字记者|摄影|摄像|视频|海报|海报设计|设计|记录|整理)"
    r")[:：]\s*[^。！？]{1,80}$"
)
RE_BOILERPLATE_LINE = re.compile(
    r"(?:"
    r"客户端下载|客户端|手机人民网|扫描二维码|关注我们|返回首页|更多精彩|"
    r"相关新闻|相关链接|延伸阅读|版权声明|本网专稿|打印本页|关闭窗口"
    r")"
)
RE_GENERIC_SOURCE_LEAD = re.compile(
    r"^(?P<prefix>"
    r"(?:新华社|新华网|人民日报|光明日报|中新社|中央广播电视总台)"
    r"[^。！？\n]{0,24}?"
    r"(?:\d{1,4}年)?\d{1,2}月\d{1,2}日电"
    r"(?:[（(]记者[^）)]{1,40}[）)])?"
    r")"
)


def normalize_quotes(text: str) -> str:
    """Replace ASCII quotes with full-width Chinese quotes."""
    result = []
    open_dq = True
    open_sq = True
    for ch in text:
        if ch == '"':
            result.append("\u201c" if open_dq else "\u201d")
            open_dq = not open_dq
        elif ch == "'":
            result.append("\u2018" if open_sq else "\u2019")
            open_sq = not open_sq
        else:
            result.append(ch)
    return "".join(result)


def normalize_text_line(text: str) -> str:
    """Collapse whitespace into a single-line string."""
    return re.sub(r"\s+", " ", text or "").strip()


def parse_segments(element) -> list[dict]:
    """Walk element children and return [{text, bold}, ...]."""
    segments: list[dict] = []
    for child in element.children:
        if isinstance(child, NavigableString):
            t = normalize_quotes(re.sub(r"\s+", " ", str(child)))
            if t:
                segments.append({"text": t, "bold": False})
        elif child.name in ("strong", "b"):
            t = normalize_quotes(re.sub(r"\s+", " ", child.get_text()))
            if t:
                segments.append({"text": t, "bold": True})
        else:
            segments.extend(parse_segments(child))
    return segments


def merge_segments(segments: list[dict]) -> list[dict]:
    """Merge consecutive runs with the same bold flag."""
    if not segments:
        return []
    merged = [dict(segments[0])]
    for seg in segments[1:]:
        if seg["bold"] == merged[-1]["bold"]:
            merged[-1]["text"] += seg["text"]
        else:
            merged.append(dict(seg))
    if merged:
        merged[0]["text"] = merged[0]["text"].lstrip()
        merged[-1]["text"] = merged[-1]["text"].rstrip()
    return [s for s in merged if s["text"].strip()]


def _is_centered(tag) -> bool:
    """Check if an HTML element is centered via class, style, align attr, or parent."""
    classes = tag.get("class", [])
    if any("center" in c.lower() for c in classes):
        return True
    style = (tag.get("style") or "").replace(" ", "").lower()
    if "text-align:center" in style:
        return True
    if tag.get("align", "").lower() == "center":
        return True
    parent = tag.parent
    if parent and parent.name == "center":
        return True
    return False


def _is_title_block(tag) -> bool:
    """Check if a <p> looks like a title: centered, or all-bold/all-strong."""
    if _is_centered(tag):
        return True
    children = [c for c in tag.children if not (isinstance(c, str) and not c.strip())]
    if children and all(getattr(c, "name", None) in ("strong", "b") for c in children):
        text = tag.get_text(strip=True)
        if len(text) < 80:
            return True
    return False


def is_title_block(tag) -> bool:
    """Public wrapper for title-like paragraph detection."""
    return _is_title_block(tag)


def _collect_style_blob(tag) -> str:
    parts: list[str] = []
    if tag.get("style"):
        parts.append(tag["style"])
    parts.extend(tag.get("class", []))
    for span in tag.find_all("span"):
        if span.get("style"):
            parts.append(span["style"])
        parts.extend(span.get("class", []))
    return " ".join(parts).lower()


def is_caption_paragraph(tag, text: str = "") -> bool:
    """Heuristically detect image/chart caption paragraphs."""
    text = normalize_text_line(text or tag.get_text(" ", strip=False))
    if not text:
        return False

    style_blob = _collect_style_blob(tag)
    has_caption_style = any(
        keyword in style_blob for keyword in ("楷体", "仿宋", "fangsong")
    )
    has_caption_credit = bool(RE_CAPTION_CREDIT.search(text))
    has_figure_marker = "图为" in text or text.startswith(("上图：", "下图："))

    if has_caption_credit and (has_caption_style or has_figure_marker):
        return True

    if has_caption_style and (
        text.startswith("这是")
        or re.match(r"^\d{1,4}年?\d{1,2}月\d{1,2}日", text)
        or has_figure_marker
    ):
        return True

    return False


def is_noise_paragraph(text: str) -> bool:
    """Detect obvious page chrome, staff credits, and non-article utility text."""
    text = normalize_text_line(text)
    if not text:
        return True
    if RE_STAFF_LINE.match(text):
        return True
    if len(text) <= 80 and RE_BOILERPLATE_LINE.search(text):
        return True
    return False


def extract_leading_source_prefix(text: str) -> str:
    """Extract a leading newswire/source prefix from a paragraph."""
    text = normalize_text_line(text)
    match = RE_GENERIC_SOURCE_LEAD.match(text)
    return match.group("prefix") if match else ""


def _consume_prefix(text: str, prefix: str) -> str:
    if prefix and text.startswith(prefix):
        return text[len(prefix):].lstrip()
    return text


def _strip_prefix_from_segments(segments: list[dict], prefixes: list[str]) -> list[dict]:
    """Remove the first matching prefix from merged segments."""
    if not segments or not prefixes:
        return segments

    combined = "".join(seg["text"] for seg in segments)
    prefix = next((p for p in prefixes if p and combined.startswith(p)), "")
    if not prefix:
        return segments

    remaining = len(prefix)
    new_segments: list[dict] = []
    for seg in segments:
        text = seg["text"]
        if remaining:
            if len(text) <= remaining:
                remaining -= len(text)
                continue
            text = text[remaining:]
            remaining = 0
        new_seg = dict(seg)
        new_seg["text"] = text
        new_segments.append(new_seg)

    if new_segments:
        new_segments[0]["text"] = new_segments[0]["text"].lstrip()
    return [seg for seg in new_segments if seg["text"].strip()]


def extract_body_paragraphs(
    content_html: str,
    source_footnote: str = "",
    strip_prefixes: Optional[list[str]] = None,
    drop_exact_lines: Optional[list[str]] = None,
    remove_captions: bool = True,
) -> list[list[dict]]:
    """
    Extract body paragraphs from HTML, skipping centered title paragraphs
    at the top. Preserves centered sub-headings within the body.
    """
    if not content_html:
        return []

    soup = BeautifulSoup(content_html, "lxml")
    body_paragraphs: list[list[dict]] = []
    found_body = False
    prefixes = [normalize_text_line(p) for p in (strip_prefixes or []) if p]
    if source_footnote:
        prefixes.append(normalize_text_line(source_footnote))
    prefixes = sorted(set(prefixes), key=len, reverse=True)
    drop_lines = {
        normalize_text_line(line) for line in (drop_exact_lines or []) if line
    }

    for p in soup.find_all("p"):
        text = normalize_text_line(p.get_text(" ", strip=False))
        if not text:
            continue
        if is_noise_paragraph(text):
            continue
        if remove_captions and is_caption_paragraph(p, text):
            continue
        if text in drop_lines:
            continue
        centered = _is_centered(p)
        if not found_body and _is_title_block(p):
            continue
        found_body = True

        segments = merge_segments(parse_segments(p))
        if not segments:
            continue

        if not body_paragraphs and prefixes:
            segments = _strip_prefix_from_segments(segments, prefixes)
            if not segments:
                continue
            if normalize_text_line("".join(seg["text"] for seg in segments)) in drop_lines:
                continue

        if not body_paragraphs:
            generic_prefix = extract_leading_source_prefix(
                "".join(seg["text"] for seg in segments)
            )
            if generic_prefix:
                segments = _strip_prefix_from_segments(segments, [generic_prefix])
                if not segments:
                    continue
                if normalize_text_line("".join(seg["text"] for seg in segments)) in drop_lines:
                    continue

        if centered:
            for seg in segments:
                seg["centered"] = True
        body_paragraphs.append(segments)

    if body_paragraphs:
        last_seg = body_paragraphs[-1][-1]
        cleaned = RE_REPORTER.sub("", last_seg["text"]).rstrip()
        if cleaned:
            last_seg["text"] = cleaned
        else:
            body_paragraphs[-1].pop()
            if not body_paragraphs[-1]:
                body_paragraphs.pop()

    return body_paragraphs


def extract_article_titles(content_html: str) -> list[str]:
    """Extract centered / heading title lines from article HTML."""
    if not content_html:
        return []
    soup = BeautifulSoup(content_html, "lxml")

    # Strategy 1: look for <h1>, <h2>, <h3> inside the content
    for tag_name in ["h1", "h2", "h3"]:
        for h in soup.find_all(tag_name):
            text = h.get_text(strip=True)
            if text and len(text) > 3:
                return [text]

    # Strategy 2: collect leading centered <p> blocks
    title_lines: list[str] = []
    for p in soup.find_all("p"):
        if _is_title_block(p):
            text = p.get_text(strip=True)
            if text:
                title_lines.append(text)
        else:
            if title_lines:
                break
    return title_lines


class BaseScraper:
    """Interface that every source-specific scraper must implement."""

    source_type: str = ""
    display_name: str = ""

    HEADERS = {
        "User-Agent": (
            "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        ),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    }

    def fetch_article_list(
        self, start_date: date, end_date: date, **kwargs
    ) -> list[Article]:
        raise NotImplementedError

    def fetch_article_detail(self, article: Article) -> Article:
        """Populate body_paragraphs, footnote, title_lines on the article."""
        raise NotImplementedError
