"""Contrôles ajoutés lors de l'audit de décembre 2026 (cohérence des fiches)."""
from __future__ import annotations

from datetime import date
from pathlib import Path

import pytest

from fiche_valeur import config
from fiche_valeur.config import Settings
from fiche_valeur.macro import analyse_macro
from fiche_valeur.market import load_market_base
from fiche_valeur.parser import parse_workbook
from fiche_valeur.pipeline import run_analysis

ROOT = Path(__file__).resolve().parents[1]
EF = ROOT / "sample_data" / "demo_etats_financiers.xlsx"
SMF = ROOT / "sample_data" / "demo_base_marche.xlsx"


@pytest.fixture(scope="module")
def wb():
    return parse_workbook(EF)


@pytest.fixture(scope="module")
def mb():
    return load_market_base(SMF)


@pytest.fixture(scope="module")
def commun():
    from fiche_valeur import valorisation_commune as vc
    return vc.lire_etats_financiers(str(EF)), vc.lire_base_smf(str(SMF))


@pytest.fixture(scope="module")
def analyses(wb, mb, commun):
    st = Settings(en_ligne=False, date_arrete=date(2026, 10, 16))
    return {t: run_analysis(wb, t, st, market_base=mb, commun=commun) for t in wb.tickers}


def test_demo_lue_par_le_moteur_commun(analyses):
    """La base de démonstration suit le format SMF : toutes les justes valeurs viennent du moteur commun."""
    assert all(a.valuation.moteur_commun for a in analyses.values())


def test_moteur_commun_indisponible_signale(wb, mb):
    """Base illisible par le moteur : la note le dit, au lieu de déclarer le titre absent du classeur."""
    a = run_analysis(wb, "DAGC", Settings(en_ligne=False), market_base=mb, commun=({"DAGC": object()}, None))
    assert "Moteur commun de valorisation indisponible" in a.valuation.notes[0]
    assert not any("Titre absent du classeur" in n for n in a.valuation.notes)


def test_invalidation_coherente_avec_le_signal(analyses):
    """Signal vendeur : invalidation au-dessus du cours ; signal acheteur ou neutre : en dessous."""
    checked = 0
    for a in analyses.values():
        d, price = a.decision, a.technical.last
        if d.stop is None:
            continue
        checked += 1
        if d.signal in ("ALLÉGER", "VENDRE"):
            assert d.stop_above and d.stop > price
            assert any("au-dessus de ce seuil" in j for j in a.texts["justification"])
        else:
            assert not d.stop_above and d.stop < price
            assert any("sous ce seuil" in j for j in a.texts["justification"])
    assert checked


def test_niveaux_de_second_rang_distincts(analyses):
    for a in analyses.values():
        lv = a.technical.levels
        if lv.get("support_2") is not None:
            assert lv["support_2"] < lv["support_1"]
        if lv.get("resistance_2") is not None:
            assert lv["resistance_2"] > lv["resistance_1"]


def test_pays_devine_pour_titre_hors_referentiel(wb):
    """Titre du classeur absent du référentiel : pays tiré du code BRVM (DBQS -> Sénégal), pas Côte d'Ivoire."""
    assert "DBQS" not in config.TICKERS
    assert wb.companies["DBQS"].country == "SN"


def test_macro_a_la_date_d_arrete():
    m = analyse_macro("CI", config.FIN, online=False, as_of=date(2025, 6, 30))
    assert m.year == 2025


def test_rentabilite_faible_comparee_au_cout_des_fonds_propres(analyses):
    for a in analyses.values():
        for r in a.texts.get("vigilances", []):
            if r.startswith("Rentabilité faible"):
                assert "coût des fonds propres" in r and "%)" in r
