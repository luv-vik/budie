"""Unit tests for online web search & answer verification (Bing RSS, DDG HTML/IA, Wikipedia JSON)."""

from __future__ import annotations

import sys
import unittest
from pathlib import Path
from unittest.mock import patch

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from src.web_verifier import (  # noqa: E402
    WebSearchHit,
    _search_bing_rss,
    _search_duckduckgo_html,
    _search_wikipedia,
    score_options_against_hits,
    verify_question_and_options_online,
)


class _DummyResponse:
    def __init__(self, status_code: int = 200, text: str = "", json_data=None) -> None:
        self.status_code = status_code
        self.text = text
        self._json_data = json_data

    def json(self):
        return self._json_data


class TestWebVerifier(unittest.TestCase):
    def test_bing_rss_parsing(self):
        rss_xml = """<?xml version="1.0" encoding="utf-8" ?>
        <rss version="2.0"><channel>
          <item>
            <title>Russian translation of &lt;b&gt;Thirukkural&lt;/b&gt; presented at Global Summit</title>
            <link>https://example.com/summit-2026</link>
            <description>At the 2026 Global Cultural Summit, delegates presented the Russian translation of Thirukkural.</description>
          </item>
        </channel></rss>"""

        class FakeClient:
            def __init__(self, *a, **kw):
                pass

            def __enter__(self):
                return self

            def __exit__(self, *a):
                return False

            def get(self, url, params=None, headers=None):
                return _DummyResponse(200, text=rss_xml)

        with patch("src.web_verifier.httpx.Client", FakeClient):
            hits = _search_bing_rss("Global Summit 2026 book translation")
        self.assertEqual(len(hits), 1)
        self.assertEqual(hits[0].source, "bing")
        self.assertIn("Thirukkural", hits[0].title)
        self.assertIn("Russian translation of Thirukkural", hits[0].snippet)

    def test_duckduckgo_html_parsing(self):
        ddg_html = """
        <div class="result">
          <a class="result__a" href="https://thirukkural.io/kural-400">Kural 400 - Kalvi (Learning)</a>
          <a class="result__snippet">Thiruvalluvar regards <b>Learning (Education)</b> as the true imperishable and flawless wealth.</a>
        </div>
        """

        class FakeClient:
            def __init__(self, *a, **kw):
                pass

            def __enter__(self):
                return self

            def __exit__(self, *a):
                return False

            def post(self, url, data=None, headers=None):
                return _DummyResponse(200, text=ddg_html)

            def get(self, url, params=None, headers=None):
                return _DummyResponse(200, json_data={})

        with patch("src.web_verifier.httpx.Client", FakeClient):
            hits = _search_duckduckgo_html("Thiruvalluvar imperishable flawless wealth")
        self.assertEqual(len(hits), 1)
        self.assertEqual(hits[0].source, "ddg")
        self.assertIn("Learning (Education)", hits[0].snippet)

    def test_wikipedia_api_parsing(self):
        search_json = {
            "query": {
                "search": [
                    {
                        "title": "Tirukkural",
                        "snippet": "The <span class='searchmatch'>Tirukkural</span> opens with Chapter 1: <span class='searchmatch'>Praise of God</span> (Kadavul Vaazhthu) and Kural 1 Agaram Mudhala.",
                    }
                ]
            }
        }
        extract_json = {
            "query": {
                "pages": {
                    "1234": {
                        "extract": "Tirukkural is a classic Tamil text. Chapter 95 Medicine divides treatment into four parts: patient, physician, medicine, and medical assistant."
                    }
                }
            }
        }

        class FakeClient:
            def __init__(self, *a, **kw):
                pass

            def __enter__(self):
                return self

            def __exit__(self, *a):
                return False

            def get(self, url, params=None, headers=None):
                if params and params.get("list") == "search":
                    return _DummyResponse(200, json_data=search_json)
                return _DummyResponse(200, json_data=extract_json)

        with patch("src.web_verifier.httpx.Client", FakeClient):
            hits = _search_wikipedia("Thirukkural treatment process components")
        self.assertEqual(len(hits), 2)
        self.assertEqual(hits[0].source, "wikipedia")
        self.assertIn("four parts", hits[0].snippet.lower())

    def test_number_normalization_and_negative_question_guard(self):
        hits = [
            WebSearchHit(
                title="Thirukkural Treatment Components",
                snippet="Kural 950 states there are 4 parts in treatment: patient, physician, medicine, and attendant.",
                source="wikipedia",
            )
        ]
        opts = [
            "Option A: Two (physician, medicine)",
            "Option B: Four (patient, physician, medicine, and medical assistant)",
        ]
        scores = score_options_against_hits(
            "Into how many components does the Thirukkural divide the treatment process?",
            opts,
            hits,
        )
        self.assertGreater(scores[opts[1]], scores[opts[0]])

        # Negative question flag suppresses blind auto-recommendation
        ver_neg = verify_question_and_options_online(
            "Which of the following is NOT one of the four treatment components in Thirukkural?",
            opts,
            search_fn=lambda q, t: hits,
        )
        self.assertTrue(ver_neg.is_negative_question)
        self.assertEqual(ver_neg.recommended_option, "")


if __name__ == "__main__":
    unittest.main(verbosity=2)
