import unittest

from app import app


class AppApiTests(unittest.TestCase):
    def test_batch_scrape_endpoint_is_retired(self):
        client = app.test_client()
        resp = client.post(
            "/api/scrape",
            json={
                "sources": ["xinhua"],
                "start_date": "2026-06-01",
                "end_date": "2026-07-01",
            },
        )

        self.assertEqual(resp.status_code, 410)
        self.assertIn("批量抓取功能已下线", resp.get_json()["error"])


if __name__ == "__main__":
    unittest.main()
