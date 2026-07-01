import unittest
from datetime import date

from scrapers.base import extract_body_paragraphs
from scrapers.qiushi import QiushiScraper
from scrapers.rmrb import RmrbScraper
from scrapers.base import Article
from scrapers.xinhua import XinhuaScraper
from bs4 import BeautifulSoup
from docgen import display_article_title, display_article_title_lines


def _paragraph_texts(body_paragraphs):
    return ["".join(seg["text"] for seg in para) for para in body_paragraphs]


class ExtractionTests(unittest.TestCase):
    def test_xinhua_inline_dateline_moves_to_footnote_and_caption_removed(self):
        html = """
        <div>
          <p style="text-align:center">清清黄河丨黄河边的“乡村治理”</p>
          <p><span style="font-family: 楷体; color: #000080;">4月13日，在才堂村党组织便民服务厅，工作人员正在为村民讲解医疗保障政策。新华社记者 张龙 摄</span></p>
          <p>新华网西宁4月14日电（记者孙爱东 央秀达珍）“我们村要吃上‘黄河饭’。”</p>
        </div>
        """
        scraper = XinhuaScraper()
        lead = scraper._extract_xinhua_lead(
            html,
            article_date=date(2026, 4, 14),
            title_lines=["清清黄河丨黄河边的“乡村治理”"],
        )

        self.assertEqual(lead.footnote, "新华网西宁2026年4月14日电。")

        body = extract_body_paragraphs(
            html,
            strip_prefixes=lead.strip_prefixes,
            drop_exact_lines=lead.drop_lines,
        )
        self.assertEqual(_paragraph_texts(body), ["“我们村要吃上‘黄河饭’。”"])

    def test_xinhua_title_line_and_reporter_line_are_removed(self):
        html = """
        <div>
          <p>新华社海口4月14日电 题：封关后“首展”，第六届消博会有哪些看点</p>
          <p>新华社“新华视点”记者刘羽佳、吴茂辉</p>
          <p>这是正文第一段。</p>
        </div>
        """
        scraper = XinhuaScraper()
        lead = scraper._extract_xinhua_lead(
            html,
            article_date=date(2026, 4, 14),
            title_lines=["封关后“首展”，第六届消博会有哪些看点"],
        )

        body = extract_body_paragraphs(
            html,
            strip_prefixes=lead.strip_prefixes,
            drop_exact_lines=lead.drop_lines,
        )
        self.assertEqual(_paragraph_texts(body), ["这是正文第一段。"])

    def test_qiushi_caption_and_extra_footnote_line_are_removed(self):
        html = """
        <div>
          <p>正文首段。</p>
          <p><span style="font-family: FangSong, serif; color: #000080;">图为2025年10月20日，在江苏省宿迁市苏宿工业园区一家科技公司，工人在半导体封装测试生产线上忙碌。人民图片 方东旭/摄</span></p>
          <p>※这是习近平总书记2012年12月至2026年2月期间有关树立和践行正确政绩观重要论述的节录。</p>
          <p>正文第二段。</p>
        </div>
        """
        scraper = QiushiScraper()
        extra_footnote, extra_line = scraper._extract_extra_footnote(html)
        article = Article(
            source_type="qiushi",
            source_label="《求是》2026年第7期",
            footnote="来源：《求是》2026年第7期。",
        )

        self.assertTrue(extra_footnote.startswith("这是习近平总书记"))

        body = extract_body_paragraphs(
            html,
            strip_prefixes=scraper._source_strip_prefixes(article),
            drop_exact_lines=[extra_line],
        )
        self.assertEqual(_paragraph_texts(body), ["正文首段。", "正文第二段。"])

    def test_staff_and_page_chrome_lines_are_removed(self):
        html = """
        <div>
          <p>正文首段。</p>
          <p>文字记者：丁小溪、孙少龙、熊丰</p>
          <p>海报设计：刘雅萱</p>
          <p>客户端下载</p>
          <p>正文第二段。</p>
        </div>
        """
        body = extract_body_paragraphs(html)
        self.assertEqual(_paragraph_texts(body), ["正文首段。", "正文第二段。"])

    def test_qiushi_issue_label_can_be_inferred_from_page_text(self):
        soup = BeautifulSoup(
            "<html><body><p>来源：《求是》2025年第23期</p></body></html>",
            "lxml",
        )
        self.assertEqual(
            QiushiScraper._extract_issue_label(soup),
            "《求是》2025年第23期",
        )

    def test_article_title_display_removes_marker_and_moves_xi_prefix(self):
        self.assertEqual(
            display_article_title("推进党的自我革命要做到“五个进一步到位”※习近平"),
            "习近平：推进党的自我革命要做到“五个进一步到位”",
        )
        art = Article(
            title="",
            title_lines=["在庆祝中国共产党成立100周年大会上的讲话", "（2021年7月1日）", "习近平"],
        )
        self.assertEqual(
            display_article_title_lines(art),
            ["习近平：在庆祝中国共产党成立100周年大会上的讲话", "（2021年7月1日）"],
        )

    def test_rmrb_source_prefix_is_stripped_consistently(self):
        html = """
        <div>
          <p>来源：《人民日报》2026年4月14日第01版。正文首段。</p>
          <p>后续正文。</p>
        </div>
        """
        article = Article(
            source_type="rmrb",
            source_label="《人民日报》2026年4月14日第01版",
            footnote="来源：《人民日报》2026年4月14日第01版。",
        )

        body = extract_body_paragraphs(
            html,
            strip_prefixes=RmrbScraper._source_strip_prefixes(article),
        )
        self.assertEqual(_paragraph_texts(body), ["正文首段。", "后续正文。"])

    def test_xinhua_extracts_date_from_old_and_new_urls(self):
        scraper = XinhuaScraper()
        self.assertEqual(
            scraper._extract_date_from_url(
                "http://www.news.cn/politics/leaders/2023-09/27/c_1129889362.htm"
            ).isoformat(),
            "2023-09-27",
        )
        self.assertEqual(
            scraper._extract_date_from_url(
                "https://www.news.cn/20250331/3011737b5bbd402b8756186f386b7c9d/c.html"
            ).isoformat(),
            "2025-03-31",
        )


if __name__ == "__main__":
    unittest.main()
