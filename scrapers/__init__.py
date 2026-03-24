from .base import BaseScraper, Article
from .xinhua import XinhuaScraper
from .rmrb import RmrbScraper
from .qiushi import QiushiScraper

SCRAPERS = {
    "xinhua": XinhuaScraper,
    "rmrb": RmrbScraper,
    "qiushi": QiushiScraper,
}

__all__ = [
    "BaseScraper",
    "Article",
    "XinhuaScraper",
    "RmrbScraper",
    "QiushiScraper",
    "SCRAPERS",
]
