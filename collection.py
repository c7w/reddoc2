"""
Collection model — a group of categorised Articles that form a single publication.

A Collection is the unit that gets exported to a Word document.
"""
import json
import uuid
from dataclasses import dataclass, field, asdict
from datetime import date
from pathlib import Path

from scrapers.base import Article


@dataclass
class CategoryGroup:
    """A named group of articles within a collection."""
    name: str
    articles: list[Article] = field(default_factory=list)

    def to_dict(self) -> dict:
        return {
            "name": self.name,
            "articles": [a.to_dict() for a in self.articles],
        }

    @classmethod
    def from_dict(cls, d: dict) -> "CategoryGroup":
        return cls(
            name=d["name"],
            articles=[Article.from_dict(a) for a in d.get("articles", [])],
        )


@dataclass
class Collection:
    """
    A single publication of 《学习参考资料》.

    Fields
    ------
    id             : Unique identifier.
    title          : Thematic title, e.g. "学习贯彻2026年全国两会精神专辑".
    abstract       : Foreword / editor's note (前言摘要).
    year           : Publication year.
    period_number  : Issue number within year, e.g. "3".
    total_period   : Cumulative issue number, e.g. "369".
    pub_date       : Publication date shown on cover.
    categories     : Ordered list of article groups.
    reviewer       : 审核 name.
    editors        : 责任编辑 names.
    website        : Footer website.
    phone          : Footer phone number.
    """
    id: str = field(default_factory=lambda: uuid.uuid4().hex[:12])
    title: str = ""
    abstract: str = ""
    year: int = field(default_factory=lambda: date.today().year)
    period_number: str = ""
    total_period: str = ""
    pub_date: date = field(default_factory=date.today)
    categories: list[CategoryGroup] = field(default_factory=list)
    reviewer: str = "任怀艺"
    editors: str = "徐特威 林萍 焦明硕"
    website: str = "www.dangjian.tsinghua.edu.cn"
    phone: str = "010-62772161"

    @property
    def all_articles(self) -> list[Article]:
        result: list[Article] = []
        for cat in self.categories:
            result.extend(cat.articles)
        return result

    @property
    def period_display(self) -> str:
        if self.period_number and self.total_period:
            return (
                f"{self.year}年第{self.period_number}期"
                f"（总第{self.total_period}期）"
            )
        return ""

    @property
    def output_filename(self) -> str:
        if self.period_number and self.total_period:
            return (
                f"学习参考资料（{self.year}年第{self.period_number}期"
                f"+总第{self.total_period}期）.docx"
            )
        return f"学习参考资料_{self.pub_date.month}月{self.pub_date.day}日.docx"

    def to_dict(self) -> dict:
        return {
            "id": self.id,
            "title": self.title,
            "abstract": self.abstract,
            "year": self.year,
            "period_number": self.period_number,
            "total_period": self.total_period,
            "pub_date": self.pub_date.isoformat(),
            "categories": [c.to_dict() for c in self.categories],
            "reviewer": self.reviewer,
            "editors": self.editors,
            "website": self.website,
            "phone": self.phone,
        }

    @classmethod
    def from_dict(cls, d: dict) -> "Collection":
        return cls(
            id=d.get("id", uuid.uuid4().hex[:12]),
            title=d.get("title", ""),
            abstract=d.get("abstract", ""),
            year=d.get("year", date.today().year),
            period_number=d.get("period_number", ""),
            total_period=d.get("total_period", ""),
            pub_date=date.fromisoformat(d["pub_date"]) if d.get("pub_date") else date.today(),
            categories=[
                CategoryGroup.from_dict(c) for c in d.get("categories", [])
            ],
            reviewer=d.get("reviewer", ""),
            editors=d.get("editors", ""),
            website=d.get("website", ""),
            phone=d.get("phone", ""),
        )

    def save(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(self.to_dict(), f, ensure_ascii=False, indent=2)

    @classmethod
    def load(cls, path: Path) -> "Collection":
        with open(path, "r", encoding="utf-8") as f:
            return cls.from_dict(json.load(f))
