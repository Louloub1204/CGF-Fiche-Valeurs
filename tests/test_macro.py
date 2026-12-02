"""Récupération des indicateurs FMI : succès, erreur HTTP et repli sur les valeurs embarquées."""
from unittest import mock

import requests

from fiche_valeur import config, macro


class _Resp:
    def __init__(self, status, payload=None):
        self.status_code = status
        self._payload = payload or {}

    def raise_for_status(self):
        if self.status_code >= 400:
            raise requests.HTTPError(f"{self.status_code}", response=self)

    def json(self):
        return self._payload


def _reset():
    macro._IMF_CACHE.clear()
    macro._IMF_LAST_FAILURE.clear()


def test_imf_http_error_falls_back_with_clear_message():
    _reset()
    errors = []
    with mock.patch.object(requests.Session, "get", return_value=_Resp(403)) as g, \
            mock.patch.object(macro.time, "sleep"):
        m = macro.analyse_macro("CI", config.FIN, online=True, errors=errors)
    assert g.call_count == 2                       # un indicateur, deux tentatives, puis arrêt
    assert m.value("croissance", 2026)[0] == config.MACRO_FALLBACK["CIV"]["croissance"][2026]
    assert "valeurs embarquées" in m.source
    assert any("NGDP_RPCH : HTTPError 403" in e and "valeurs embarquées" in e for e in errors)
    assert m.score is not None
    # Deuxième fiche du lot : pas de nouvel appel, même mention
    errors2 = []
    with mock.patch.object(requests.Session, "get") as g2:
        macro.analyse_macro("SN", config.TEL, online=True, errors=errors2)
    assert g2.call_count == 0 and errors2
    _reset()


def test_imf_success_and_partial_fill():
    _reset()

    def fake_get(self, url, **kw):
        ind = url.split("/")[-2]
        if ind == "BCA_NGDPD":
            return _Resp(500)
        return _Resp(200, {"values": {ind: {"CIV": {"2025": 6.4, "2026": 6.3}}}})

    errors = []
    with mock.patch.object(requests.Session, "get", fake_get), mock.patch.object(macro.time, "sleep"):
        m = macro.analyse_macro("CI", config.FIN, online=True, errors=errors)
    assert m.value("croissance", 2026)[0] == 6.3
    assert m.value("dette_publique", 2026)[0] == 6.3
    assert m.value("solde_courant", 2026)[0] is None
    assert "API DataMapper" in m.source
    assert any("BCA_NGDPD : HTTPError 500" in e for e in errors)
    _reset()
