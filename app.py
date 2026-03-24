"""
RedDoc2 Web Application
Flask backend providing APIs for Article management, Collection editing,
and document generation.

Concepts:
  - Article: independent entity (scraped or manually added)
  - Collection: a publication composed of categorised Articles
"""
import json
import re
import time
import uuid
from datetime import date
from pathlib import Path
from urllib.parse import urlparse

from flask import Flask, jsonify, request, send_file

from scrapers import SCRAPERS
from scrapers.base import (
    Article,
    extract_article_titles,
    extract_body_paragraphs,
    normalize_quotes,
)
from collection import Collection, CategoryGroup
from docgen import generate_document

app = Flask(__name__)

CONFIG_PATH = Path(__file__).parent / "web_config.json"
OUTPUT_DIR = Path(__file__).parent / "output"
STORAGE_DIR = Path(__file__).parent / "storage"
OUTPUT_DIR.mkdir(exist_ok=True)
STORAGE_DIR.mkdir(exist_ok=True)

DEFAULT_CONFIG = {
    "reviewer": "任怀艺",
    "editors": "徐特威 林萍 焦明硕",
    "website": "www.dangjian.tsinghua.edu.cn",
    "phone": "010-62772161",
}

# In-memory article pool (reset on restart)
_article_pool: dict[str, Article] = {}

# In-memory collection (single active collection for the web session)
_active_collection: Collection | None = None


def _load_config() -> dict:
    if CONFIG_PATH.exists():
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    return dict(DEFAULT_CONFIG)


def _save_config(cfg: dict):
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


# ─── Pages ───────────────────────────────────────────

@app.route("/")
def index():
    return send_file("templates/index.html")


# ─── API: Scrape articles ────────────────────────────

@app.route("/api/scrape", methods=["POST"])
def api_scrape():
    """
    Scrape articles from one or more sources.
    Body: {
        sources: ["xinhua", "rmrb", "qiushi"],
        start_date: "YYYY-MM-DD",
        end_date: "YYYY-MM-DD"
    }
    Returns list of Article dicts added to the pool.
    """
    payload = request.get_json(force=True)
    sources = payload.get("sources", [])
    start_str = payload.get("start_date", "")
    end_str = payload.get("end_date", "")

    if not start_str or not end_str:
        return jsonify({"error": "start_date and end_date are required"}), 400
    if not sources:
        return jsonify({"error": "At least one source is required"}), 400

    try:
        start_date = date.fromisoformat(start_str)
        end_date = date.fromisoformat(end_str)
    except ValueError:
        return jsonify({"error": "Invalid date format, use YYYY-MM-DD"}), 400

    new_articles: list[dict] = []
    for src_key in sources:
        scraper_cls = SCRAPERS.get(src_key)
        if not scraper_cls:
            continue
        scraper = scraper_cls()
        print(f"Scraping {src_key}...")
        try:
            arts = scraper.fetch_article_list(start_date, end_date)
            for art in arts:
                if art.id not in _article_pool:
                    _article_pool[art.id] = art
                    new_articles.append(art.to_dict())
        except Exception as e:
            print(f"  [ERROR] {src_key}: {e}")

    return jsonify({
        "new_count": len(new_articles),
        "total_pool": len(_article_pool),
        "articles": new_articles,
    })


# ─── API: Article pool ───────────────────────────────

@app.route("/api/articles")
def api_list_articles():
    """Return all articles in the pool."""
    arts = sorted(_article_pool.values(), key=lambda a: a.date, reverse=True)
    return jsonify([a.to_dict() for a in arts])


@app.route("/api/articles", methods=["POST"])
def api_add_article():
    """
    Manually add an article to the pool.
    Body: { title, source_label, date, body_text, footnote, extra_footnote }
    """
    payload = request.get_json(force=True)
    art = Article(
        id=uuid.uuid4().hex[:12],
        title=payload.get("title", ""),
        source_type="manual",
        source_label=payload.get("source_label", "手动添加"),
        url="",
        date=date.fromisoformat(payload["date"]) if payload.get("date") else date.today(),
        date_str=payload.get("date", ""),
        footnote=payload.get("footnote", ""),
        extra_footnote=payload.get("extra_footnote", ""),
        title_lines=[payload.get("title", "")],
        body_paragraphs=[],
    )

    # Parse body_text into paragraphs
    body_text = payload.get("body_text", "")
    if body_text:
        for line in body_text.split("\n"):
            line = line.strip()
            if line:
                art.body_paragraphs.append([{"text": line, "bold": False}])

    _article_pool[art.id] = art
    return jsonify(art.to_dict())


@app.route("/api/articles/<article_id>/detail", methods=["POST"])
def api_fetch_detail(article_id):
    """Fetch full detail for an article (calls the appropriate scraper)."""
    art = _article_pool.get(article_id)
    if not art:
        return jsonify({"error": "Article not found"}), 404

    scraper_cls = SCRAPERS.get(art.source_type)
    if not scraper_cls:
        return jsonify({"error": f"No scraper for source_type={art.source_type}"}), 400

    scraper = scraper_cls()
    art = scraper.fetch_article_detail(art)
    _article_pool[art.id] = art
    return jsonify(art.to_dict())


@app.route("/api/articles/from-url", methods=["POST"])
def api_from_url():
    """
    Import an article by URL. Auto-detects source type from domain.
    Body: { url: "https://..." }
    Returns the Article dict with full detail already fetched.
    """
    payload = request.get_json(force=True)
    url = payload.get("url", "").strip()
    if not url:
        return jsonify({"error": "url is required"}), 400

    source_type = _detect_source_type(url)
    print(f"  URL import: {url} -> source_type={source_type}")

    # Build a stub article
    art = Article(
        id=uuid.uuid4().hex[:12],
        title="",
        source_type=source_type,
        url=url,
        date=date.today(),
        date_str=date.today().isoformat(),
    )

    # Use the appropriate scraper to fetch detail
    scraper_cls = SCRAPERS.get(source_type)
    if scraper_cls:
        scraper = scraper_cls()
        art = scraper.fetch_article_detail(art)
    else:
        art = _generic_fetch(art)

    if not art.title:
        art.title = "(无标题)"

    _article_pool[art.id] = art
    return jsonify(art.to_dict())


@app.route("/api/articles/<article_id>", methods=["PUT"])
def api_update_article(article_id):
    """
    Update an article in the pool (for editing title, body, footnote etc).
    Body: partial Article dict with fields to update.
    """
    art = _article_pool.get(article_id)
    if not art:
        return jsonify({"error": "Article not found"}), 404

    payload = request.get_json(force=True)

    if "title" in payload:
        art.title = payload["title"]
        art.title_lines = [payload["title"]]
    if "footnote" in payload:
        art.footnote = payload["footnote"]
    if "extra_footnote" in payload:
        art.extra_footnote = payload["extra_footnote"]
    if "source_label" in payload:
        art.source_label = payload["source_label"]
    if "body_text" in payload:
        art.body_paragraphs = []
        for line in payload["body_text"].split("\n"):
            line = line.strip()
            if line:
                art.body_paragraphs.append([{"text": line, "bold": False}])

    _article_pool[art.id] = art
    return jsonify(art.to_dict())


@app.route("/api/articles/clear", methods=["POST"])
def api_clear_pool():
    """Clear all articles from the pool."""
    _article_pool.clear()
    return jsonify({"ok": True})


def _detect_source_type(url: str) -> str:
    """Detect source type from URL domain."""
    parsed = urlparse(url)
    host = parsed.hostname or ""
    if "news.cn" in host or "xinhuanet.com" in host or "xinhua" in host:
        return "xinhua"
    if "paper.people.com.cn" in host:
        return "rmrb"
    if "qstheory.cn" in host:
        return "qiushi"
    if "people.com.cn" in host:
        return "people"
    if "gov.cn" in host:
        return "gov"
    return "generic"


def _generic_fetch(article: Article) -> Article:
    """Fetch article detail from any URL using generic HTML parsing."""
    import requests
    from bs4 import BeautifulSoup

    try:
        headers = {
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
        }
        resp = requests.get(article.url, headers=headers, timeout=15)
        resp.encoding = resp.apparent_encoding or "utf-8"
        soup = BeautifulSoup(resp.text, "lxml")
    except Exception as e:
        print(f"  [ERROR] Generic fetch failed: {e}")
        return article

    # Try to get title: prefer <h1>/<h2> with text, then <title> tag
    if not article.title:
        for tag in ["h1", "h2"]:
            el = soup.find(tag)
            if el and el.get_text(strip=True):
                article.title = el.get_text(strip=True)
                break
        if not article.title and soup.title:
            raw = soup.title.get_text(strip=True)
            for sep in ["-", "_", "--", "|"]:
                raw = raw.split(sep)[0]
            article.title = raw.strip()

    # Try to extract date from URL
    dm = re.search(r"/(\d{4})[/-]?(\d{2})[/-]?(\d{2})/", article.url)
    if dm:
        try:
            article.date = date(int(dm.group(1)), int(dm.group(2)), int(dm.group(3)))
            article.date_str = article.date.isoformat()
        except ValueError:
            pass

    # Find content area — try common patterns
    content_div = (
        soup.find("div", class_="rm_txt_con")
        or soup.find("div", class_="article")
        or soup.find("div", id="content")
        or soup.find("div", class_="content")
        or soup.find("article")
        or soup.find("div", class_="text_c")
    )
    if content_div is None:
        content_div = soup.find("body")

    content_html = str(content_div) if content_div else ""
    article.content_html = content_html
    article.title_lines = extract_article_titles(content_html) or [article.title]
    article.body_paragraphs = extract_body_paragraphs(content_html)
    article.source_label = article.source_type

    return article


# ─── API: Collection ─────────────────────────────────

@app.route("/api/collection", methods=["GET"])
def api_get_collection():
    """Return the active collection."""
    global _active_collection
    if _active_collection is None:
        cfg = _load_config()
        _active_collection = Collection(
            reviewer=cfg.get("reviewer", ""),
            editors=cfg.get("editors", ""),
            website=cfg.get("website", ""),
            phone=cfg.get("phone", ""),
        )
    return jsonify(_active_collection.to_dict())


@app.route("/api/collection", methods=["POST"])
def api_update_collection():
    """
    Update the active collection.
    Body: full Collection JSON (title, abstract, period_number, total_period,
          pub_date, categories[{name, articles[{id, ...}]}], reviewer, editors, ...)
    """
    global _active_collection
    payload = request.get_json(force=True)
    _active_collection = Collection.from_dict(payload)

    # Persist last-page config
    _save_config({
        "reviewer": _active_collection.reviewer,
        "editors": _active_collection.editors,
        "website": _active_collection.website,
        "phone": _active_collection.phone,
    })

    return jsonify({"ok": True})


# ─── API: Generate document ──────────────────────────

@app.route("/api/generate", methods=["POST"])
def api_generate():
    """
    Generate the Word document from the active collection.
    Fetches article details for any article that doesn't yet have body_paragraphs.
    """
    global _active_collection
    if _active_collection is None:
        return jsonify({"error": "No active collection"}), 400

    if not _active_collection.categories:
        return jsonify({"error": "Collection has no categories"}), 400

    # Ensure all articles have detail
    for cat in _active_collection.categories:
        for i, art in enumerate(cat.articles):
            if not art.body_paragraphs and art.source_type != "manual":
                scraper_cls = SCRAPERS.get(art.source_type)
                if scraper_cls:
                    print(f"  Fetching detail: {art.title[:40]}...")
                    scraper = scraper_cls()
                    art = scraper.fetch_article_detail(art)
                    cat.articles[i] = art
                    time.sleep(0.3)

    output_filename = _active_collection.output_filename
    output_path = str(OUTPUT_DIR / output_filename)

    generate_document(_active_collection, output_path)

    # Save collection to storage
    _active_collection.save(
        STORAGE_DIR / f"collection_{_active_collection.id}.json"
    )

    return jsonify({
        "ok": True,
        "filename": output_filename,
        "download_url": f"/download/{output_filename}",
        "article_count": len(_active_collection.all_articles),
    })


# ─── API: Config ─────────────────────────────────────

@app.route("/api/config", methods=["GET"])
def api_get_config():
    return jsonify(_load_config())


@app.route("/api/config", methods=["POST"])
def api_save_config():
    cfg = request.get_json(force=True)
    _save_config(cfg)
    return jsonify({"ok": True})


# ─── Download ────────────────────────────────────────

@app.route("/download/<path:filename>")
def download_file(filename):
    filepath = OUTPUT_DIR / filename
    if not filepath.exists():
        return jsonify({"error": "File not found"}), 404
    return send_file(str(filepath), as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=30003)
