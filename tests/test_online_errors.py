"""Accès en ligne : libellé précis des erreurs et repli des actualités sur Bing."""
from datetime import datetime, timedelta, timezone
from email.utils import format_datetime
from unittest import mock

import requests

from fiche_valeur import news as news_mod
from fiche_valeur.utils import describe_error


class _Resp:
    def __init__(self, status, content=b""):
        self.status_code = status
        self.content = content

    def raise_for_status(self):
        if self.status_code >= 400:
            raise requests.HTTPError(str(self.status_code), response=self)


def test_describe_error_codes():
    assert describe_error(requests.HTTPError("x", response=_Resp(403))) == "HTTPError 403, accès refusé par le site"
    assert describe_error(requests.HTTPError("x", response=_Resp(418))) == "HTTPError 418"
    assert describe_error(requests.Timeout()) == "Timeout"


def _bing_rss():
    d = format_datetime(datetime.now(timezone.utc) - timedelta(days=3))
    old = format_datetime(datetime.now(timezone.utc) - timedelta(days=800))
    return f"""<?xml version="1.0" encoding="utf-8"?>
<rss version="2.0" xmlns:News="https://www.bing.com/news/search?q=Sonatel&amp;format=rss"><channel>
<item><title>Sonatel : chiffre d'affaires en hausse au troisième trimestre</title><link>https://ex.com/a</link>
<pubDate>{d}</pubDate><News:Source>Financial Afrik</News:Source></item>
<item><title>Sonatel : ancienne nouvelle</title><link>https://ex.com/b</link><pubDate>{old}</pubDate></item>
</channel></rss>""".encode()


def test_news_falls_back_to_bing():
    calls = []

    def fake_get(url, **kw):
        calls.append(url)
        return _Resp(503) if "news.google.com" in url else _Resp(200, _bing_rss())

    with mock.patch.object(news_mod.requests, "get", fake_get):
        n = news_mod.fetch_news("SNTS", "SONATEL SENEGAL", "SN")
    assert len(calls) == 2 and "bing.com" in calls[1]
    assert not n.error
    assert [i.source for i in n.items] == ["Financial Afrik"]          # article de plus d'un an écarté
    assert "Bing" in n.source_note and "HTTPError 503" in n.source_note


def test_news_both_sources_down_gives_precise_error():
    with mock.patch.object(news_mod.requests, "get", return_value=_Resp(429)):
        n = news_mod.fetch_news("SNTS", "SONATEL SENEGAL", "SN")
    assert "Google Actualités : HTTPError 429, trop de requêtes" in n.error
    assert "Bing Actualités : HTTPError 429" in n.error
