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


SNTS_PAGE = """<html><body>
<b>Semaine du 26 Octobre au 01 Novembre 2026</b>
<div>29/10/2026</div>
<a href="/common/actualite/afficher-fichier/29-10-2026-sonatel-sn-rapport-d-activites-3e-trimestre-2026"
   title="Consulter le document au format PDF">SONATEL SN : Rapport d'activités - 3e trimestre 2026</a>
<div>29/07/2026</div>
<a href="/common/actualite/afficher-fichier/sonatel-sn-communique-changement-importa">SONATEL SN : Communiqué - Changement important dans la Direction</a>
<div>23/04/2026</div>
<a href="/common/actualite/afficher-fichier/23-04-2026-sonatel-sn-paiement-de-dividendes-exercice-2025">SONATEL SN : Paiement de dividendes - Exercice 2025</a>
<div>16/02/2026</div>
<a href="/common/actualite/afficher-fichier/16-02-2026-sonatel-sn-etats-financiers-2025">SONATEL SN : Etats financiers 2025</a>
<div>31/10/2025</div>
<a href="/common/actualite/afficher-fichier/31-10-2025-sonatel-sn-rapport-dactivites-3eme-trimestre-2025">SONATEL SN : Rapport d'activités - 3ème trimestre 2025</a>
<a href="/common/actualite/index/SNTS?page=2">Suiv. »</a>
</body></html>"""


def test_ticker_page_listing_and_year_summary():
    from datetime import date
    from fiche_valeur import publications as pb
    pubs = pb.parse_listing(SNTS_PAGE)
    assert len(pubs) == 5
    undated = next(p for p in pubs if "Direction" in p.title)
    assert undated.published == date(2026, 7, 29)                  # date lue au-dessus du lien
    t3 = next(p for p in pubs if p.period == "T3 2026")
    assert t3.kind == "interim"
    assert next(p for p in pubs if "Etats financiers" in p.title).kind == "annuel"
    rows = pb.year_summary(pubs, 2026)
    assert [r[1] for r in rows] == ["Rapport d'activités", "Gouvernance", "Dividende", "États financiers"]
    assert rows[0][2] == "Rapport d'activités - 3e trimestre 2026"


def test_find_publications_uses_ticker_page():
    from fiche_valeur import market, publications as pb
    market._CACHE.clear()
    urls = []

    class _S:
        def get(self, url, **kw):
            urls.append(url)
            r = _Resp(200)
            r.text = SNTS_PAGE if "page=1" in url and "/index/SNTS" in url else "<html></html>"
            return r

    pb._HTML_CACHE.clear(); pb._SITE_DOWN.clear()
    with mock.patch.object(market, "_session", return_value=_S()), mock.patch.object(pb.time, "sleep"):
        pubs = pb.find_publications("SNTS", errors=[])
    assert "/common/actualite/index/SNTS?page=1" in urls[0]
    assert len(pubs) == 5
    market._CACHE.clear(); pb._HTML_CACHE.clear(); pb._SITE_DOWN.clear()


SIKA_PAGE = """<table><tr><td>30/11/2026</td><td><a href="https://www.sikafinance.com/docs/unilever-ci-unilever--transactions-sur-dossier.pdf">UNILEVER CI : UNILEVER _ Transactions Sur Dossier</a></td></tr>
<tr><td>29/10/2026</td><td><a href="/docs/sonatel-sonatel-sn--rapport-dactivites--3e-trimestre-2026.pdf">SONATEL : SONATEL SN _ Rapport d'activités - 3e trimestre 2026</a></td></tr></table>"""


def test_richbourse_timeout_falls_back_to_sikafinance():
    from datetime import date
    from fiche_valeur import market, publications as pb
    pb._HTML_CACHE.clear(); pb._SITE_DOWN.clear()
    urls = []

    class _S:
        def get(self, url, **kw):
            urls.append(url)
            if "richbourse" in url:
                raise requests.ReadTimeout("lent")
            r = _Resp(200)
            r.text = SIKA_PAGE
            return r

    errors = []
    with mock.patch.object(market, "_session", return_value=_S()), mock.patch.object(pb.time, "sleep"):
        pubs = pb.find_publications("SNTS", errors=errors)
        # deuxième appel : richbourse n'est pas réinterrogé pendant 10 minutes
        n_before = sum("richbourse" in u for u in urls)
        pb.find_publications("SNTS", errors=[])
    assert n_before == 2                                     # page du titre, deux essais, pas de liste générale
    assert sum("richbourse" in u for u in urls) == n_before
    assert len(pubs) == 1 and pubs[0].period == "T3 2026" and pubs[0].published == date(2026, 10, 29)
    assert pubs[0].pdf_url.startswith("https://www.sikafinance.com/docs/")
    assert any("ReadTimeout, après deux essais" in e for e in errors)
    assert any("sikafinance.com utilisés (1 pour SNTS)" in e for e in errors)
    pb._HTML_CACHE.clear(); pb._SITE_DOWN.clear()


def test_imf_missing_projection_years_are_flagged():
    from fiche_valeur import config, macro

    macro._IMF_CACHE.clear(); macro._IMF_LAST_FAILURE.clear()

    def fake_get(self, url, **kw):
        ind = url.split("/")[-2]
        return _ImfResp({"values": {ind: {"SEN": {"2024": 6.5, "2025": 6.7}}}})

    class _ImfResp(_Resp):
        def __init__(self, payload):
            super().__init__(200)
            self._p = payload

        def json(self):
            return self._p

    with mock.patch.object(requests.Session, "get", fake_get):
        m = macro.analyse_macro("SN", config.TEL, online=True, errors=[])
    assert any("ne publie pas de projection" in n for n in m.notes)
    assert m.value("croissance", m.year)[0] == 6.7
    macro._IMF_CACHE.clear(); macro._IMF_LAST_FAILURE.clear()
