"""Tests hors ligne : lecture du classeur, analyses, rapports et analyseurs de flux.

Lancement : python -m pytest -q
"""
from __future__ import annotations

import io
import json
import re
from datetime import date
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from fiche_valeur import config
from fiche_valeur.config import Settings
from fiche_valeur.market import load_market_base, parse_capitalisations, parse_sika_payload
from fiche_valeur.news import parse_rss
from fiche_valeur.parser import parse_workbook
from fiche_valeur.pipeline import run_analysis
from fiche_valeur.utils import clean_text, fmt_num, fmt_pct, norm_label_core

ROOT = Path(__file__).resolve().parents[1]
EF = ROOT / "sample_data" / "demo_etats_financiers.xlsx"
SMF = ROOT / "sample_data" / "demo_base_marche.xlsx"
SIGNALS = set(config.SIGNAL_COLORS)


@pytest.fixture(scope="module")
def wb():
    return parse_workbook(EF)


@pytest.fixture(scope="module")
def mb():
    return load_market_base(SMF)


@pytest.fixture(scope="module")
def offline():
    return Settings(en_ligne=False)


@pytest.fixture(scope="module")
def analyses(wb, mb, offline):
    return {t: run_analysis(wb, t, offline, market_base=mb) for t in wb.tickers}


# --------------------------------------------------------------------------- formats

def test_percent_attached_and_no_long_dash():
    assert fmt_pct(0.125) == "12,5%"
    assert " %" not in fmt_pct(-0.034)
    assert clean_text("Marge — en hausse – 10 %") == "Marge - en hausse - 10%"
    assert fmt_num(1234567.8, 0).replace(" ", " ").replace("\xa0", " ") == "1 234 568"


def test_label_normalisation():
    assert norm_label_core("XB - Chiffre d'affaires (A+B)") == "CHIFFRE D AFFAIRES"
    assert norm_label_core("Résultat net") == "RESULTAT NET"


# --------------------------------------------------------------------------- lecture

def test_demo_workbook(wb):
    assert set(wb.tickers) == {"DBQC", "DBQS", "DAGC", "DDIC", "DTLS", "DENC"}
    kinds = {t: c.kind for t, c in wb.companies.items()}
    assert kinds["DBQC"] == "banque" and kinds["DAGC"] == "syscohada" and kinds["DTLS"] == "ifrs"
    for c in wb.companies.values():
        assert c.years[-1] == 2025
        assert c.get(c.net_income_field, 2025) is not None
        assert c.get(c.equity_field, 2025) is not None


def test_unit_harmonisation(wb):
    c = wb.companies["DDIC"]
    assert any("2021" in n and "unité" in n for n in c.notes)
    ca = [c.get("ca", y) for y in c.years]
    # Après harmonisation, aucun exercice ne s'écarte d'un facteur 10 de la médiane
    med = sorted(ca)[len(ca) // 2]
    assert all(0.1 < v / med < 10 for v in ca)


def test_formula_evaluation(tmp_path):
    """Classeur saisi avec formules non recalculées (pas de valeurs en cache)."""
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = "TEST"
    ws.append(["Test Industries SA - états financiers (en millions FCFA)"])
    ws.append(["Poste", 2023, 2024, 2025])
    ws.append(["COMPTE DE RÉSULTAT"])
    ws.append(["Chiffre d'affaires", 50000, 55000, 60500])
    ws.append(["Achats consommés", -30000, -32000, -35000])
    ws.append(["Valeur ajoutée", "=B4+B5", "=C4+C5", "=D4+D5"])
    ws.append(["Charges de personnel", -6000, -6500, -7000])
    ws.append(["Excédent brut d'exploitation", "=B6+B7", "=C6+C7", "=D6+D7"])
    ws.append(["Dotations aux amortissements", -3000, -3200, -3400])
    ws.append(["Résultat d'exploitation", "=SUM(B8:B9)", "=SUM(C8:C9)", "=SUM(D8:D9)"])
    ws.append(["Résultat net", 7000, 8100, 9400])
    ws.append(["BILAN"])
    ws.append(["Total actif", 90000, 95000, 101000])
    ws.append(["Capitaux propres", 40000, 44000, 48000])
    ws.append(["Dettes financières", 15000, 14000, 13000])
    path = tmp_path / "formules.xlsx"
    book.save(path)
    c = parse_workbook(path).companies["TEST"]
    assert c.kind == "syscohada"
    assert c.get("va", 2025) == pytest.approx(25500e6)
    assert c.get("ebe", 2025) == pytest.approx(18500e6)
    assert c.get("re", 2024) == pytest.approx(13300e6)


def test_market_base(mb):
    assert "DBQC" in mb.tickers
    assert mb.closes is not None and len(mb.closes) > 200
    assert mb.shares_total.get("DBQC")


# --------------------------------------------------------------------------- analyses

def test_signals_offline(analyses):
    for t, a in analyses.items():
        d = a.decision
        assert d.signal in SIGNALS, t
        assert 0 <= d.composite <= 100
        assert d.trace and "signal de base" in d.trace[0]
        assert a.valuation.fair_value and a.valuation.fair_value > 0
        assert a.technical.available
        for txt in a.texts.values():
            flat = " ".join(txt) if isinstance(txt, list) else str(txt)
            assert "—" not in flat, t
            assert not re.search(r"\d[ \xa0\u202f]%", flat), (t, flat)


def test_signal_diversity(analyses):
    signals = {a.decision.signal for a in analyses.values()}
    assert "ACHAT" in signals and "VENDRE" in signals


def test_major_event_forces_wait(wb, mb, offline):
    a = run_analysis(wb, "DAGC", offline, market_base=mb, major_event=True)
    assert a.decision.signal in {"ATTENDRE", "VENDRE"}


def test_manual_price_override(wb, mb, offline):
    base = run_analysis(wb, "DAGC", offline, market_base=mb)
    cheap = run_analysis(wb, "DAGC", offline, market_base=mb, overrides={"price": base.valuation.price * 0.6})
    assert cheap.valuation.upside > base.valuation.upside


# --------------------------------------------------------------------------- rapports

def test_reports(analyses):
    from pptx import Presentation

    from fiche_valeur.export import build_excel, build_screening_excel, screening_frame
    from fiche_valeur.report_pdf import build_pdf
    from fiche_valeur.report_pptx import build_pptx

    a = analyses["DBQC"]
    pdf = build_pdf(a)
    assert pdf[:4] == b"%PDF" and len(pdf) > 50_000
    assert build_pdf(a, compact=True)[:4] == b"%PDF"
    prs = Presentation(io.BytesIO(build_pptx(analyses["DAGC"])))
    assert len(prs.slides) >= 10
    xl = pd.read_excel(io.BytesIO(build_excel(a)), sheet_name=None)
    assert {"Synthèse", "SIG", "Ratios", "Valorisation"} <= set(xl)
    scr = screening_frame(list(analyses.values()))
    assert len(scr) == len(analyses)
    assert build_screening_excel(scr)[:2] == b"PK"


# --------------------------------------------------------------------------- flux en ligne (hors ligne)

CAPI_HTML = """
<table><thead><tr><th>Symbole</th><th>Nom</th><th>Nombre de titres</th><th>Cours du jour</th>
<th>Capitalisation flottante</th><th>Capitalisation globale</th><th>Capitalisation globale (%)</th></tr></thead>
<tbody>
<tr><td>SNTS</td><td>SONATEL SN</td><td>100 000 000</td><td>25 500</td><td>675 750 000 000</td>
<td>2 550 000 000 000</td><td>20,1</td></tr>
<tr><td>SGBC</td><td>SOCIETE GENERALE COTE D'IVOIRE</td><td>31 111 110</td><td>28 000</td>
<td>145 000 000 000</td><td>871 111 080 000</td><td>6,9</td></tr>
</tbody></table>"""


def test_parse_capitalisations():
    df = parse_capitalisations(CAPI_HTML)
    assert list(df.index) == ["SNTS", "SGBC"]
    assert df.loc["SNTS", "nb_titres"] == 100_000_000
    assert df.loc["SGBC", "cours"] == 28_000
    assert df.loc["SNTS", "cap_globale"] == 2.55e12


def test_parse_sika_payload():
    payload = json.loads("""{"lst": [
        {"Date": "02/01/2025", "Open": 100, "High": 104, "Low": 99, "Close": 103, "Volume": 1200},
        {"Date": "03/01/2025", "Open": 103, "High": 106, "Low": 101, "Close": 105, "Volume": 800},
        {"Date": "06/01/2025", "Open": 105, "High": 105, "Low": 98, "Close": 99, "Volume": 1500}]}""")
    df = parse_sika_payload(payload)
    assert len(df) == 3 and df["close"].iloc[-1] == 99
    assert df.index.is_monotonic_increasing
    assert parse_sika_payload({"lst": []}) is None


RSS = """<?xml version="1.0" encoding="UTF-8"?><rss version="2.0"><channel>
<item><title>Sonatel : le chiffre d'affaires progresse de 8% - Sika Finance</title><link>https://ex.org/1</link>
<pubDate>Mon, 05 Oct 2026 08:00:00 GMT</pubDate><source url="https://ex.org">Sika Finance</source></item>
<item><title>Sonatel propose un dividende record aux actionnaires - Agence Ecofin</title><link>https://ex.org/2</link>
<pubDate>Tue, 15 Sep 2026 08:00:00 GMT</pubDate><source url="https://ex.org">Agence Ecofin</source></item>
<item><title>Le marché régional des télécoms en Afrique de l'Ouest - Jeune Afrique</title><link>https://ex.org/3</link>
<pubDate>Tue, 15 Sep 2026 08:00:00 GMT</pubDate><source url="https://ex.org">Jeune Afrique</source></item>
</channel></rss>"""


def test_parse_rss():
    news = parse_rss(RSS.encode(), "SNTS", "Sonatel")
    titles = [n.title for n in news.items]
    assert len(titles) == 2 and all("Sonatel" in t for t in titles)
    assert not titles[0].endswith("Sika Finance")
    assert "Dividende / détachement" in news.events
    assert news.sentiment > 0 and news.score > 50
    assert parse_rss(b"pas du xml", "SNTS", "Sonatel").error


# --------------------------------------------------------------------------- titres à données partielles

SIKA_SOCIETE_HTML = """<html><body><div>Les chiffres sont en millions de FCFA</div>
<table><tr><td></td><td>2021</td><td>2022</td><td>2023</td><td>2024</td><td>2025</td></tr>
<tr><td>Chiffre d'affaires</td><td>80 000</td><td>88 000</td><td>95 000</td><td>104 000</td><td>112 000</td></tr>
<tr><td>Croissance CA</td><td></td><td>10,00 %</td><td>7,95 %</td><td>9,47 %</td><td>7,69 %</td></tr>
<tr><td>Résultat net</td><td>18 000</td><td>20 000</td><td>22 000</td><td>24 000</td><td>27 000</td></tr>
<tr><td>BNPA</td><td>720,00</td><td>800,00</td><td>880,00</td><td>960,00</td><td>1 080,00</td></tr>
<tr><td>PER</td><td>10,5</td><td>9,8</td><td>9,1</td><td>8,9</td><td>8,6</td></tr>
<tr><td>Dividende</td><td>400,00</td><td>450,00</td><td>500,00</td><td>550,00</td><td>600,00</td></tr></table>
<p>Nombre de titres : 25 000 000</p><p>Flottant : 22,5 %</p>
<p>Principaux actionnaires : GROUPE X 60 % ; PUBLIC (BRVM) 22,5 %</p></body></html>"""


def test_parse_sika_societe():
    from fiche_valeur.partial import parse_sika_societe
    kf = parse_sika_societe(SIKA_SOCIETE_HTML)
    assert kf.revenue[2025] == 112_000e6 and kf.net_income[2021] == 18_000e6
    assert kf.dps[2023] == 500 and kf.eps[2025] == 1080 and kf.per[2021] == 10.5
    assert kf.shares == 25_000_000 and kf.float_pct == pytest.approx(0.225)
    assert parse_sika_societe("<html><body>rien</body></html>") is None


def test_manual_figures_table():
    from fiche_valeur.partial import empty_manual_table, figures_from_table
    assert figures_from_table(empty_manual_table()) is None
    df = empty_manual_table(2025, 3)
    df.iloc[:, 1] = [100.0, 110.0, 120.0]       # chiffre d'affaires, millions
    df.iloc[:, 2] = [10.0, 12.0, 15.0]          # résultat net
    kf = figures_from_table(df)
    assert kf.revenue[2025] == 120e6 and kf.net_income[2023] == 10e6


@pytest.fixture(scope="module")
def partial_env(mb):
    config.register_ticker("DAGC", "Agro démo", "CI", "Consommation de base")
    config.register_ticker("DBQC", "Banque démo", "CI", "Services financiers")
    return mb


def test_level2_key_figures(partial_env, offline):
    from fiche_valeur.partial import parse_sika_societe
    kf = parse_sika_societe(SIKA_SOCIETE_HTML)
    a = run_analysis(None, "DAGC", offline, market_base=partial_env, figures=kf)
    assert a.company.level == "chiffres_cles"
    assert a.decision.signal in SIGNALS and a.decision.conviction in {"Moyenne", "Faible"}
    assert a.valuation.pe and a.valuation.fair_value
    assert a.coverage.level == "chiffres_cles" and 0 < a.coverage.score < 100
    assert any(i.name.startswith("Bilan") and i.status == "absent" for i in a.coverage.items)


def test_level3_market_only(partial_env, offline):
    a = run_analysis(None, "DBQC", offline, market_base=partial_env)
    assert a.company.level == "marche"
    d = a.decision
    assert d.signal in {"ATTENDRE", "CONSERVER", "ALLÉGER", "ACHAT"} and d.signal != "VENDRE"
    assert d.conviction == "Faible" and d.fundamental is None
    assert a.technical.available and a.valuation.fair_value


def test_level3_without_any_data(offline):
    config.register_ticker("QQXQ", "Titre sans données", "CI", "Non classé")
    a = run_analysis(None, "QQXQ", offline)
    # Juste valeur indéterminable faute d'informations : vente par prudence
    assert a.valuation.fair_value is None and a.decision.no_fair_value
    assert a.decision.signal == "VENDRE" and a.decision.conviction == "Faible"
    assert "faute d'informations suffisantes" in a.texts["valorisation"]
    assert a.coverage.score < 40


def test_partial_reports(partial_env, offline):
    from pptx import Presentation

    from fiche_valeur.export import build_excel
    from fiche_valeur.partial import parse_sika_societe
    from fiche_valeur.report_pdf import build_pdf
    from fiche_valeur.report_pptx import build_pptx
    cases = [run_analysis(None, "DAGC", offline, market_base=partial_env, figures=parse_sika_societe(SIKA_SOCIETE_HTML)),
             run_analysis(None, "DBQC", offline, market_base=partial_env),
             run_analysis(None, "QQXQ", offline)]
    for a in cases:
        assert build_pdf(a)[:4] == b"%PDF" and build_pdf(a, compact=True)[:4] == b"%PDF"
        assert len(Presentation(io.BytesIO(build_pptx(a))).slides) >= 9
        assert "Couverture" in pd.read_excel(io.BytesIO(build_excel(a)), sheet_name=None)


def test_guess_country():
    assert config.guess_country("BOABF") == "BF" and config.guess_country("BOAS") == "SN"
    assert config.guess_country("SGBC") == "CI" and config.guess_country("ETIT") == "TG"


def test_full_referential():
    assert len(config.TICKERS) >= 47
    assert all(v["pays"] in config.COUNTRIES and v["secteur"] in config.SECTOR_MULTIPLES
               for v in config.TICKERS.values())


# --------------------------------------------------------------------------- base SMF réelle (format) et publications

def _smf_like(path):
    """Classeur au format de la « Base de données - SMF » (colonne d'index, .BRVMCI, volumes en FCFA, blocs)."""
    import numpy as np
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = "Cours"
    ws.append([None, "Date", "AAAC", "BBBC", ".BRVMCI", "ANNEE"])
    days = pd.bdate_range("2024-01-02", periods=400)
    rng = np.random.default_rng(1)
    pa = 1000 * np.cumprod(1 + rng.normal(0.0005, 0.01, 400))
    pb = 5000 * np.cumprod(1 + rng.normal(0.0003, 0.012, 400))
    pi = 250 * np.cumprod(1 + rng.normal(0.0004, 0.007, 400))
    pa, pb = np.round(pa), np.round(pb)
    for i, d in enumerate(days):
        ws.append([i + 2, d.to_pydatetime(), float(pa[i]), float(pb[i]), float(pi[i]), d.year])
    wv = book.create_sheet("Volume moyen")
    wv.append([None, "Date", "AAAC", "BBBC"])
    wv.append([None, "Moyenne", 1, 2])
    for i, d in enumerate(days):
        wv.append([i, d.to_pydatetime(), float(pa[i] * (100 + i % 7)), float(pb[i] * (20 + i % 5))])
    tb = book.create_sheet("Tableau de bord")
    tb.append([None, 1000000, "AAAC", "BBBC"])
    tb.append([2, None, "CAPITAUX PROPRES"])
    for y, a_, b_ in ((2023, 8e9, 40e9), (2024, 9e9, 44e9), (2025, 10e9, 47e9)):
        tb.append([None, y, a_, b_])
    tb.append([None, None, "RESULTAT NET"])
    tb.append([None, None, "AAAC", "BBBC"])
    for y, a_, b_ in ((2023, 1.5e9, 6e9), (2024, 1.7e9, 0), (2025, 2.0e9, 7e9)):
        tb.append([None, y, a_, b_])
    tb.append([None, None, "CHIFFRE D'AFFAIRES"])
    tb.append([None, None, "AAAC", "BBBC"])
    for y, a_, b_ in ((2023, 20e9, 60e9), (2024, 22e9, 63e9), (2025, 25e9, 66e9)):
        tb.append([None, y, a_, b_])
    hd = book.create_sheet("Historique_dividende")
    hd.append([None, "Date", "AAAC", "BBBC"])
    for y, a_, b_ in ((2023, 40, 300), (2024, 45, 320), (2025, 50, 2000)):
        hd.append([None, y, a_, b_])
    nb = book.create_sheet("Nb_titres")
    nb.append([None, "Date", "AAAC", "BBBC"])
    nb.append([None, "Titres flottants", 4_000_000, 2_000_000])
    nb.append([None, "Nombre de titres", 20_000_000, 10_000_000])
    book.save(path)
    return path


def test_smf_format(tmp_path):
    mb = load_market_base(_smf_like(tmp_path / "smf.xlsx"))
    assert "BRVMC" in mb.closes.columns and "ANNEE" not in mb.closes.columns
    assert mb.volumes_in_value and 90 <= mb.volumes["AAAC"].dropna().iloc[5] <= 110
    assert mb.fundamentals["AAAC"]["capitaux_propres"][2025] == 10e9
    assert 2024 not in mb.fundamentals["BBBC"]["rn"]           # 0 = non renseigné
    assert [d.exercice for d in mb.dividends["AAAC"]] == [2023, 2024, 2025]   # ligne N = dividende de l'exercice N
    assert mb.shares_total["BBBC"] == 10_000_000 and mb.shares_float["AAAC"] == 4_000_000


def test_smf_key_figures_and_exceptional_dividend(tmp_path, offline):
    mb = load_market_base(_smf_like(tmp_path / "smf.xlsx"))
    config.register_ticker("AAAC", "Société A", "CI", "Industriels")
    config.register_ticker("BBBC", "Société B", "CI", "Industriels")
    a = run_analysis(None, "AAAC", offline, market_base=mb)
    assert a.company.level == "chiffres_cles" and "SMF" in a.company.data_source
    assert a.valuation.pb and a.valuation.pe and a.fundamentals.ratios["roe"][2025] > 0
    b = run_analysis(None, "BBBC", offline, market_base=mb)
    assert b.valuation.dps == pytest.approx(310)           # 2 000 jugé exceptionnel : médiane des précédents
    assert any("exceptionnel" in n for n in b.valuation.notes)


def test_smf_fills_workbook_gaps(wb, offline, tmp_path):
    import copy as _copy
    from fiche_valeur.partial import KeyFigures, fill_company_gaps
    c = _copy.deepcopy(wb.companies["DAGC"])
    kf = KeyFigures(source="Base de données SMF", revenue={2026: 1e12}, net_income={2025: 123.0})
    added = fill_company_gaps(c, kf)
    assert added == [2026] and c.fields["ca"][2026] == 1e12
    assert c.fields["rn"][2025] != 123.0                     # jamais d'écrasement


REPORT_TXT = """Montants en milliards de FCFA
Indicateurs S1 2026 S1 2025 Variation
Chiffre d'affaires 672,8 579,3 16,1% 93,4
EBITDAaL 239,3 200,8 19,2% 38,5
Résultat d'exploitation 159,6 131,8 21,1% 27,8
Résultat financier (12,8) (13,6) -5,9% 0,8
Résultat des activités ordinaires 146,8 118,2 24,2% 28,6
Impôts sur le résultat (56,6) (41,9) 35,0% (14,7)
Résultat net 90,3 76,3 18,3% 13,9"""

LISTING_HTML = """<div>
<a href="/common/actualite/details/08-10-2026-orange-ci-rapport-d-activites-1er-semestre-2026">ORANGE CI : Rapport d'activités - 1er semestre 2026</a>
<a href="/common/actualite/afficher-fichier/08-10-2026-orange-ci-rapport-d-activites-1er-semestre-2026">Télécharger</a>
<a href="/common/actualite/afficher-fichier/17-09-2026-africa-global-logistics-ci-etats-financiers-certifies-exercice-2025">AFRICA GLOBAL LOGISTICS CI : Etats Financiers certifiés - Exercice 2025</a>
<a href="/common/actualite/details/25-09-2026-boa-niger-rapport-dactivites-1er-semestre-2026">BOA NIGER : Rapport d'activités - 1er semestre 2026</a>
</div>"""


def test_publications_parsers():
    from fiche_valeur.publications import parse_listing, parse_report_text, ticker_of_company
    pubs = parse_listing(LISTING_HTML)
    assert [(ticker_of_company(p.company), p.kind, p.period) for p in pubs] == [
        ("ORAC", "interim", "S1 2026"), ("BOAN", "interim", "S1 2026"), ("SDSC", "annuel", "Exercice 2025")]
    assert pubs[0].pdf_url.endswith("afficher-fichier/08-10-2026-orange-ci-rapport-d-activites-1er-semestre-2026")
    rep = parse_report_text(REPORT_TXT, "ORANGE CI : Rapport d'activités - 1er semestre 2026")
    assert rep.period == "S1 2026" and rep.period_prev == "S1 2025" and rep.unit_label == "milliards FCFA"
    assert rep.get("ca").current == pytest.approx(672.8e9) and rep.get("rf").current == pytest.approx(-12.8e9)
    assert rep.get("rn").variation == pytest.approx(90.3 / 76.3 - 1)
    assert parse_report_text("rien d'exploitable", "x") is None


def test_report_pdf_roundtrip(tmp_path):
    """Un PDF texte est relu par pdfplumber puis analysé."""
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas

    from fiche_valeur.publications import parse_report_pdf
    path = tmp_path / "rapport.pdf"
    cv = canvas.Canvas(str(path), pagesize=A4)
    y = 800
    for line in REPORT_TXT.splitlines():
        cv.drawString(50, y, line)
        y -= 16
    cv.save()
    rep = parse_report_pdf(path.read_bytes(), "ORANGE CI : Rapport d'activités - 1er semestre 2026")
    assert rep is not None and rep.get("rn").current == pytest.approx(90.3e9)


def test_interim_in_reports(partial_env, offline):
    from fiche_valeur.publications import parse_report_text
    from fiche_valeur.report_pdf import build_pdf
    from fiche_valeur.report_pptx import build_pptx
    rep = parse_report_text(REPORT_TXT, "AGRO DEMO : Rapport d'activités - 1er semestre 2026")
    a = run_analysis(None, "DAGC", offline, market_base=partial_env, report=rep)
    assert a.interim is rep and any(p[0].startswith("Dynamique") for p in a.fundamentals.growth_parts)
    assert a.dynamics is not None and a.dynamics.label == "S1 2026"
    assert "S1" in a.texts["activite"] and "sur un an" in a.texts["activite"]
    assert any(i.name.startswith("Publication") and i.status == "ok" for i in a.coverage.items)
    assert build_pdf(a)[:4] == b"%PDF" and build_pptx(a)[:2] == b"PK"


def test_file_first_and_split_detection():
    from fiche_valeur.market import _extend_history
    idx = pd.bdate_range("2026-06-01", periods=60)
    f = pd.DataFrame({"open": None, "high": None, "low": None, "close": 40000.0, "volume": 100.0}, index=idx[:40])
    w = pd.DataFrame({"open": None, "high": None, "low": None, "close": 4000.0, "volume": 1000.0}, index=idx[35:])
    out, split = _extend_history(f, w)          # web ajusté : 10 pour 1
    assert split == 10 and out["close"].iloc[0] == 4000 and out.index.max() == idx[-1]
    w2 = pd.DataFrame({"open": None, "high": None, "low": None, "close": 41000.0, "volume": 5.0}, index=idx[35:])
    out2, split2 = _extend_history(f, w2)       # pas de fractionnement : le fichier prime sur les dates communes
    assert split2 == 1 and out2.loc[idx[36], "close"] == 40000 and out2.loc[idx[50], "close"] == 41000


def test_referential_sectors():
    assert config.TICKERS["SDSC"]["secteur"] == config.IND and config.TICKERS["LNBB"]["secteur"] == config.CDI
    assert "CROWN SIEM CI" in config.TICKERS["SEMC"]["autres_noms"]
    from fiche_valeur.publications import ticker_of_company
    assert ticker_of_company("BANK OF AFRICA NG") == "BOAN" and ticker_of_company("ECOBANK ETI") == "ETIT"


def test_auto_params(tmp_path):
    from fiche_valeur.autoparams import classify_announcements, suggest
    from fiche_valeur.publications import Publication
    mb = load_market_base(_smf_like(tmp_path / "smf.xlsx"))
    config.register_ticker("AAAC", "Société A", "CI", "Industriels")
    ap = suggest("AAAC", None, mb, online=False)
    assert ap.price == mb.closes["AAAC"].dropna().iloc[-1] and ap.shares == 20_000_000
    assert ap.float_pct == pytest.approx(0.2) and ap.dps == 50 and ap.dps_exercice == 2025
    assert ap.rf == config.TAUX_SOUVERAINS["CI"] and 12 <= ap.seuil_achat <= 30
    major, info = classify_announcements([
        Publication("SOCIETE A CI : Offre publique d'achat", date(2026, 10, 1), "u"),
        Publication("SOCIETE A CI : Paiement de dividendes - Exercice 2025", date(2026, 9, 1), "u"),
        Publication("SOCIETE A CI : Fractionnement de l'action", date(2026, 9, 2), "u")])
    assert len(major) == 1 and "Offre publique" in major[0] and len(info) == 2


def test_sheet_name_resolution(tmp_path):
    from fiche_valeur.parser import resolve_ticker
    assert resolve_ticker("Filtisac") == "FTSC" and resolve_ticker("FTSC CI") == "FTSC"
    assert resolve_ticker("BOA Niger") == "BOAN" and resolve_ticker("Total Sénégal") == "TTLS"
    # filiale d'un groupe coté dans un autre pays : pas rattachée au titre du groupe (CBIBJ n'est pas CBIBF)
    assert resolve_ticker("CBIBJ", ["Coris Bank International Bénin (CBIBJ) - États financiers (en millions FCFA)"]) == "CBIBJ"
    assert resolve_ticker("CBICI", ["Coris Bank International Côte d'Ivoire (CBICI) - États financiers"]) == "CBICI"
    assert resolve_ticker("Coris Bank", ["Coris Bank International Burkina Faso - États financiers"]) == "CBIBF"
    assert config.guess_country("CBIBJ") == "BJ" and config.TICKERS["CBIBJ"]["pays"] == "BJ"
    assert all(config.guess_country(t) == ref["pays"] for t, ref in config.TICKERS.items())
    # libellés en colonne B, feuille nommée par la raison sociale
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = "FILTISAC COTE D'IVOIRE"
    ws.append(["", "Filtisac - états financiers (en millions FCFA)"])
    ws.append(["Code", "Poste", 2023, 2024, 2025])
    ws.append(["XB", "Chiffre d'affaires", 38214, 30694, 32108])
    ws.append(["XI", "Résultat net", 3075, 18595, 465])
    ws.append(["", "Capitaux propres", 26903, 43454, 15703])
    ws.append(["", "Total actif", 60000, 70000, 50000])
    path = tmp_path / "ef.xlsx"
    book.save(path)
    wb_ = parse_workbook(path)
    assert "FTSC" in wb_.companies and wb_.companies["FTSC"].get("ca", 2025) == pytest.approx(32108e6)
    assert wb_.sheet_report[0][1] == "FTSC" and wb_.sheet_report[0][2].startswith("lue")



# ---------------------------------------------------------------------------
# Publications intermédiaires (T1, S1, T3) et dynamique de l'exercice en cours
# ---------------------------------------------------------------------------
def _interim_records():
    ent = lambda y, p, ca, ebe, rn: {"ticker": "FTSC", "year": y, "period": p, "statut": "Publié", "source": "test",
                                      "values": {"ca": ca, "ebe": ebe, "rn": rn}}
    return [ent(2026, "T1", 9000, 700, 300), ent(2025, "T1", 8000, 600, 250),
            ent(2026, "S1", 19000, 1500, 700), ent(2025, "S1", 16000, 1200, 500)]


def test_interim_file_roundtrip():
    from fiche_valeur.interim_file import build_template, parse_interim_file
    data = build_template(_interim_records())
    book = openpyxl.load_workbook(io.BytesIO(data))
    assert book.sheetnames == ["Lisez-moi", "Entreprises", "Banques", "Suivi", "Titres"]
    d = parse_interim_file(data)
    assert d.n_rows == 4 and not d.unknown and not d.notes
    assert d.latest("FTSC") == (2026, "S1")
    assert d.rows["FTSC"][(2026, "S1")].values["ca"] == pytest.approx(19000e6)       # millions -> FCFA
    assert parse_interim_file(build_template(None)).notes                              # modèle vierge signalé


def test_dynamics_ltm_and_trend():
    from fiche_valeur.dynamics import InterimData, PeriodRow, build_dynamics
    from fiche_valeur.interim_file import build_template, parse_interim_file
    from fiche_valeur.partial import KeyFigures, build_company
    kf = KeyFigures(revenue={2024: 30000e6, 2025: 34000e6}, net_income={2024: 1000e6, 2025: 1300e6},
                    equity={2025: 9000e6}, source="test")
    c = build_company("FTSC", kf)
    d = parse_interim_file(build_template(_interim_records()))
    dyn = build_dynamics("FTSC", c, d)
    assert dyn.label == "S1 2026" and [cp.label for cp in dyn.compares] == ["T1 2026", "S1 2026"]
    assert dyn.var("ca") == pytest.approx(19000 / 16000 - 1)
    # 12 mois glissants = exercice N-1 + cumul N - cumul N-1
    assert dyn.ltm["ca"] == pytest.approx((34000 + 19000 - 16000) * 1e6)
    assert dyn.ltm["rn"] == pytest.approx((1300 + 700 - 500) * 1e6)
    assert dyn.fy_est["ca"] == pytest.approx(34000e6 * 19000 / 16000)
    assert "accélération" in dyn.trend                       # croissance du résultat net : +20% (T1) puis +40% (S1)
    # exercice déjà clos dans les comptes annuels : pas de dynamique
    kf2 = KeyFigures(revenue={2025: 34000e6, 2026: 40000e6}, net_income={2025: 1300e6, 2026: 1500e6}, source="test")
    assert build_dynamics("FTSC", build_company("FTSC", kf2), d) is None


def test_interim_file_priority_over_online():
    from fiche_valeur.dynamics import InterimData, PeriodRow, merged_rows
    from fiche_valeur.publications import parse_report_text
    rep = parse_report_text(REPORT_TXT, "AGRO DEMO : Rapport d'activités - 1er semestre 2026")
    d = InterimData(rows={"DAGC": {(2026, "S1"): PeriodRow(values={"ca": 1.0}, statut="Publié")}})
    rows = merged_rows("DAGC", d, rep)
    assert rows[(2026, "S1")].values["ca"] == 1.0                      # le fichier prime
    assert "rn" in rows[(2026, "S1")].values and (2025, "S1") in rows  # la lecture en ligne comble le reste


def test_ltm_per_in_valuation(partial_env, offline):
    from fiche_valeur.dynamics import InterimData, PeriodRow
    cur, prev = {"ca": 700e9, "rn": 100e9}, {"ca": 600e9, "rn": 80e9}
    d = InterimData(rows={"DAGC": {(2026, "S1"): PeriodRow(values=cur), (2025, "S1"): PeriodRow(values=prev)}})
    a = run_analysis(None, "DAGC", offline, market_base=partial_env, interim_data=d)
    assert a.dynamics is not None and a.dynamics.label == "S1 2026"
    names = [m.name for m in a.valuation.methods]
    if "PER sectoriel" in names:                              # BPA glissant disponible : le PER est scindé en deux méthodes
        assert "PER sur 12 mois glissants" in names and a.valuation.pe_ltm
    assert any(p[0].startswith("Dynamique S1 2026") for p in a.fundamentals.growth_parts)
    from fiche_valeur.report_pdf import build_pdf
    from fiche_valeur.report_pptx import build_pptx
    assert build_pdf(a)[:4] == b"%PDF" and build_pptx(a)[:2] == b"PK"


# ---------------------------------------------------------------------------
# Conformité Charia
# ---------------------------------------------------------------------------
def _charia_book(rows):
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = "TEST SCREENING UMOA"
    for r, (sym, j, k, l, y) in enumerate(rows, start=6):
        ws.cell(r, 27, sym)
        for col, v in zip((10, 11, 12, 14, 15, 16, 18, 19, 20, 22, 23), (j, k, l, j, k, l, j, k, l, j, l)):
            ws.cell(r, col, v)
        ws.cell(r, 25, y)
    buf = io.BytesIO()
    book.save(buf)
    return buf.getvalue()


def test_charia_file_rules():
    from fiche_valeur.charia import parse_charia_file
    data = parse_charia_file(_charia_book([
        ("PALC", 0.004, 0.393, 0.048, 0), ("SMBC", 0.40, 0.61, 0.13, 0), ("NTLC", 0.05, 0.2, 0.05, 0.08),
        ("UNXC", 0, 0, 0, 0), ("SOGB", 0.0, 0.089, 0.058, 0), ("BICC", 0.0, 0.1, 0.1, 0), ("LNBB", 0.0, 0.1, 0.1, 0)]))
    r = data.results
    assert r["PALC"].statut == "compatible" and r["PALC"].n_pass == 3          # DJIM : créances > 33%
    assert r["SMBC"].statut == "non_compatible" and r["SMBC"].n_pass == 0
    assert r["NTLC"].statut == "non_compatible" and r["NTLC"].filtre_ok is False   # revenus d'intérêt > 5%
    assert r["UNXC"].statut == "non_evaluable"
    assert r["SOGC"].statut == "compatible"                                    # symbole SOGB du fichier
    assert r["BICC"].statut == "exclu" and r["LNBB"].statut == "exclu"
    bad = parse_charia_file(_charia_book([]))
    assert not bad.results


def test_charia_in_reports(partial_env, offline):
    from fiche_valeur.charia import parse_charia_file
    from fiche_valeur.export import build_excel
    from fiche_valeur.report_pdf import build_pdf
    from fiche_valeur.report_pptx import build_pptx
    data = parse_charia_file(_charia_book([("SNTS", 0.1, 0.1, 0.1, 0)]))
    a = run_analysis(None, "SNTS", offline, charia_data=data)
    assert a.charia.statut == "compatible"
    assert any("Charia" in x for x in a.texts["forces"])
    pdf = build_pdf(a)
    assert pdf[:4] == b"%PDF"
    assert build_pptx(a)[:2] == b"PK"
    xl = openpyxl.load_workbook(io.BytesIO(build_excel(a)))
    assert "Charia" in xl.sheetnames
    a2 = run_analysis(None, "SNTS", offline)
    assert a2.charia.statut == "non_evaluable"


def test_no_dividend_last_year_gives_zero_yield(wb, mb, offline):
    from datetime import date as _d
    from fiche_valeur.market import Dividend
    t = wb.tickers[0]
    a0 = run_analysis(wb, t, offline, market_base=mb)
    mb2 = load_market_base(SMF)
    mb2.dividends[t] = [Dividend(2023, 190.0, _d(2024, 7, 1), "test"), Dividend(2024, 190.0, _d(2025, 7, 1), "test"),
                        Dividend(2025, 0.0, _d(2026, 7, 1), "test")]
    a = run_analysis(wb, t, offline, market_base=mb2)
    assert a.valuation.dps == 0 and a.valuation.dps_exercice == 2025
    assert not a.valuation.div_yield
    assert not any(m.name == "Actualisation des dividendes" for m in a.valuation.methods)
    assert "rendement net" not in a.texts["valorisation"]


def test_stale_dividend_means_no_payment(wb, mb, offline):
    from datetime import date as _d
    from fiche_valeur.market import Dividend
    t = wb.tickers[0]
    ly = wb.companies[t].last_year()
    mb2 = load_market_base(SMF)
    mb2.dividends[t] = [Dividend(ly - 2, 190.0, _d(ly - 1, 7, 1), "test"), Dividend(ly - 1, 190.0, _d(ly, 7, 1), "test")]
    a = run_analysis(wb, t, offline, market_base=mb2)
    if _d.today() >= _d(ly + 1, 9, 30):
        assert a.valuation.dps == 0 and a.valuation.dps_exercice == ly
        assert not a.valuation.div_yield


def test_date_arrete_cuts_all_sources(wb, mb):
    from dataclasses import replace
    from datetime import date

    from fiche_valeur.cutoff import cut_interim, default_as_of, last_closed_exercise
    from fiche_valeur.dynamics import InterimData, PeriodRow

    assert last_closed_exercise(date(2026, 10, 31)) == 2025
    assert last_closed_exercise(date(2026, 12, 31)) == 2026
    # défaut : dernière date à jour des fichiers chargés
    assert default_as_of(mb) == mb.closes.index.max().date()
    idata = InterimData(rows={"DBQC": {(2025, "S1"): PeriodRow({"pnb": 1.0}), (2026, "T1"): PeriodRow({"pnb": 1.0}),
                                       (2026, "S1"): PeriodRow({"pnb": 1.0}, published=date(2026, 9, 25)),
                                       (2026, "T3"): PeriodRow({"pnb": 1.0})}})
    kept = cut_interim(idata, date(2026, 9, 1)).rows["DBQC"]
    assert set(kept) == {(2025, "S1"), (2026, "T1")}          # S1 2026 publié après, T3 2026 non clos
    assert set(cut_interim(idata, date(2026, 10, 31)).rows["DBQC"]) == set(idata.rows["DBQC"])

    st = replace(Settings(en_ligne=False), date_arrete=date(2025, 3, 31))
    a = run_analysis(wb, "DBQC", st, market_base=mb)
    assert max(a.company.years) == 2024                         # exercice 2025 non clos au 31/03/2025
    assert a.market.price_date <= date(2025, 3, 31)
    assert a.market.history.index.max() <= pd.Timestamp("2025-03-31")
    assert all(d.exercice <= 2023 for d in a.market.dividends)  # dividende 2024 payé en juillet 2025
    assert a.as_of == date(2025, 3, 31) and "31/03/2025" in a.date_note
    full = run_analysis(wb, "DBQC", Settings(en_ligne=False), market_base=mb)
    assert max(full.company.years) == 2025 and full.market.price != a.market.price


def _common_files(tmp_path):
    """Classeur d'états financiers (format 2021-2025) et base SMF minimale, pour le moteur commun."""
    import numpy as np
    import openpyxl
    ef = openpyxl.Workbook()
    ef.active.title = "SYNTHÈSE"
    ws = ef.create_sheet("DAGC")
    ws.append(["Société test (DAGC) — États financiers (en millions FCFA)"])
    ws.append(["Poste", "2021", "2022", "2023", "2024", "2025"])
    rows = [("CHIFFRE D'AFFAIRES", [100000, 108000, 115000, 121000, 130000]),
            ("Dotations amort./prov.", [-5000, -5200, -5400, -5600, -5800]),
            ("RÉSULTAT D'EXPLOITATION", [14000, 15000, 16500, 17000, 18500]),
            ("Frais financiers", [-800, -750, -700, -650, -600]),
            ("RÉSULTAT ACTIVITÉS ORDINAIRES", [13200, 14250, 15800, 16350, 17900]),
            ("Résultat HAO", [0, 0, 0, 0, 0]),
            ("Impôts sur le résultat", [-3300, -3560, -3950, -4090, -4475]),
            ("RÉSULTAT NET", [9900, 10690, 11850, 12260, 13425]),
            ("TOTAL ACTIF", [90000, 95000, 99000, 104000, 110000]),
            ("CAPITAUX PROPRES", [40000, 44000, 48000, 52000, 56000]),
            ("Dettes financières", [10000, 9500, 9000, 8500, 8000]),
            ("Trésorerie - Actif", [3000, 3200, 3500, 3800, 4000])]
    for lab, vals in rows:
        ws.append([lab] + vals)
    ef_path = tmp_path / "ef_commun.xlsx"
    ef.save(ef_path)
    dates = pd.bdate_range("2022-01-03", "2026-06-30")
    rng = np.random.default_rng(7)
    idx = 200 * np.cumprod(1 + rng.normal(0.0003, 0.008, len(dates)))
    ret = np.r_[0, np.diff(idx) / idx[:-1]]
    px = 9000 * np.cumprod(1 + 0.9 * ret + rng.normal(0, 0.006, len(dates)))
    mb = openpyxl.Workbook()
    c = mb.active
    c.title = "Cours"
    c.append(["Date", "DAGC", ".BRVMCI"])
    for d_, p_, i_ in zip(dates, px, idx):
        c.append([d_.to_pydatetime(), float(round(p_)), float(i_)])
    nb = mb.create_sheet("Nb_titres")
    nb.append([None, "Date", "DAGC"])
    nb.append([None, "Titres flottants", 3000000])
    nb.append([None, "Nombre de titres", 10000000])
    dv = mb.create_sheet("Historique_dividende")
    dv.append(["Date", "DAGC", "AAAA", "BBBB"])
    for y, v in ((2021, 450), (2022, 480), (2023, 520), (2024, 560), (2025, 600)):
        dv.append([y, v, 1, 1])
    mc = mb.create_sheet("Moyenne_cours")
    mc.append([None, "Date", "DAGC"])
    tb = mb.create_sheet("Tableau de bord")
    tb.append([None, 1000000, "DAGC"])
    mb_path = tmp_path / "base_commune.xlsx"
    mb.save(mb_path)
    return ef_path, mb_path


def test_moteur_commun_aligne_fiche_et_smf(tmp_path):
    """La juste valeur de la fiche est celle du moteur commun, y compris après l'aller-retour JSON de l'application SMF."""
    from datetime import date

    from fiche_valeur import valorisation_commune as vc
    ef_path, mb_path = _common_files(tmp_path)
    ef_c, base_c = vc.lire_etats_financiers(ef_path), vc.lire_base_smf(mb_path)
    assert ef_c["DAGC"].rn(2025) == 13425e6 and base_c.nb_titres["DAGC"] == 10000000
    ref = vc.valeur_fondamentale("DAGC", ef_c, base_c)
    assert ref.valeur and {m.nom for m in ref.methodes} >= {"PER", "Dividendes", "DCF"}
    assert ref.k - ref.g >= vc.PARAMS["ecart_min_k_g"] - 1e-12
    # chemin de l'application SMF : sérialisation GitHub puis relecture
    smf = vc.valeur_fondamentale("DAGC", vc.ef_depuis_json(vc.ef_vers_json(ef_c)),
                                 vc.base_depuis_json(vc.base_vers_json(base_c)))
    assert abs(smf.valeur - ref.valeur) < 1e-6
    # chemin de l'application des fiches
    config.register_ticker("DAGC", "Société test", "CI", "Consommation de base")
    st = Settings(en_ligne=False, date_arrete=base_c.derniere_date)
    a = run_analysis(None, "DAGC", st, market_base=load_market_base(mb_path), commun=(ef_c, base_c))
    assert abs(a.valuation.fair_value - ref.valeur) < 1e-6
    assert a.valuation.moteur_commun and "moteur commun" in a.valuation.notes[0]
    # date d'arrêté antérieure : exercice 2025 non clos, dividende 2025 non encore payé
    r24 = vc.valeur_fondamentale("DAGC", ef_c, base_c, date(2025, 10, 31))
    assert r24.annee_ref == 2024 and r24.dpa_exercice == 2024


def test_moteur_commun_regles_donnees(tmp_path):
    from datetime import date

    from fiche_valeur import valorisation_commune as vc
    # fractionnement détecté et ajusté ; erreur de saisie d'un jour ignorée
    d = pd.bdate_range("2024-01-01", periods=60)
    s = pd.Series([10000.0] * 30 + [1000.0] * 30, index=d)
    e = pd.Series([5000.0] * 20 + [2500.0] + [5000.0] * 39, index=d)
    adj, found = vc.ajuster_fractionnements(pd.DataFrame({"AAAA": s, "BBBB": e}))
    assert found == [("AAAA", d[30].date(), 10)] and adj["AAAA"].max() == 1000.0
    # cours entiers (colonne int64) : l'ajustement ne doit pas échouer sous pandas 3
    adj, found = vc.ajuster_fractionnements(pd.DataFrame({"AAAA": s.astype("int64")}))
    assert found == [("AAAA", d[30].date(), 10)] and adj["AAAA"].max() == 1000.0
    # dividende exceptionnel : supérieur à 2,5 fois les précédents ET au bénéfice par action
    base = vc.BaseMarche(cours=pd.DataFrame({"AAAA": s}), dividendes={"AAAA": {2021: 100, 2022: 110, 2023: 120, 2024: 900}})
    d0, y, note = vc.dividende_retenu(base, "AAAA", date(2025, 12, 31), {2024: 500})
    assert y == 2024 and d0 == 110 and "exceptionnel" in note
    d0, _, note = vc.dividende_retenu(base, "AAAA", date(2025, 12, 31), {2024: 1200})
    assert d0 == 900 and not note                      # distribution couverte par le bénéfice : ordinaire
    base.dividendes["AAAA"][2025] = 0.0
    assert vc.dividende_retenu(base, "AAAA", date(2026, 7, 2))[0] == 0.0


def test_moteur_commun_reglages_optionnels(tmp_path):
    """Pondérations, bêta et dynamique intermédiaire : valeurs modifiées et écart signalé ; standards = alignés."""
    from datetime import date
    from dataclasses import replace

    from fiche_valeur import valorisation_commune as vc
    ef_path, mb_path = _common_files(tmp_path)
    ef_c, base_c = vc.lire_etats_financiers(ef_path), vc.lire_base_smf(mb_path)
    std = vc.valeur_fondamentale("DAGC", ef_c, base_c)
    assert std.reglages_standards and not std.ecarts_reglages
    # pondérations : PER seul
    per = vc.valeur_fondamentale("DAGC", ef_c, base_c, params={"poids_entreprise": {"PER": 100, "P/B": 0,
                                                                                    "Dividendes": 0, "DCF": 0}})
    assert [m.nom for m in per.methodes] == ["PER"] and not per.reglages_standards
    assert abs(per.valeur - per.bpa * per.pe_cible) < 1e-6
    # mêmes proportions que les standards : toujours standard
    assert vc.valeur_fondamentale("DAGC", ef_c, base_c, params={"poids_entreprise": {
        "PER": 3, "P/B": 2, "Dividendes": 2, "DCF": 3}}).reglages_standards
    # bêta saisi et fenêtre de bêta
    b2 = vc.valeur_fondamentale("DAGC", ef_c, base_c, params={"beta_manuel": {"DAGC": 1.3}})
    assert b2.beta == 1.3 and b2.k > std.k and b2.valeur != std.valeur
    fen = vc.valeur_fondamentale("DAGC", ef_c, base_c, params={"beta_debut": date(2022, 1, 1),
                                                               "beta_fin": date(2024, 12, 31)})
    assert "2024" in fen.beta_source and "fenêtre" in " ".join(fen.ecarts_reglages)
    # dynamique : BPA 12 mois glissants à la moitié du poids du PER
    dyn = vc.valeur_fondamentale("DAGC", ef_c, base_c, dynamique={"rn_ltm": 16000e6, "label": "12 mois à S1 2026",
                                                                  "periode": "S1"})
    w = {m.nom: m.poids for m in dyn.methodes}
    assert w["PER"] == w["PER 12 mois glissants"] == 15 and dyn.valeur > std.valeur
    # dans la fiche : option décochée = standard, pondérations choisies transmises
    config.register_ticker("DAGC", "Société test", "CI", "Consommation de base")
    st = Settings(en_ligne=False, date_arrete=base_c.derniere_date)
    mb = load_market_base(mb_path)
    a = run_analysis(None, "DAGC", st, market_base=mb, commun=(ef_c, base_c))
    assert a.valuation.reglages_standards and abs(a.valuation.fair_value - std.valeur) < 1e-6
    st2 = replace(st, poids_methodes={"entreprise": {"PER": 100, "P/B": 0, "Dividendes": 0, "DCF": 0},
                                      "banque": vc.poids_standards(True)})
    a2 = run_analysis(None, "DAGC", st2, market_base=mb, commun=(ef_c, base_c))
    assert abs(a2.valuation.fair_value - per.valeur) < 1e-6 and not a2.valuation.reglages_standards
    assert "peut différer" in a2.valuation.notes[0]


def test_boc_parser_extrait_reel():
    """Extrait réel du BOC du 30/10/2026 (texte tel qu'extrait du PDF, lignes de titres sur plusieurs lignes)."""
    from datetime import date

    from fiche_valeur.market_deck import parse_boc_text
    b = parse_boc_text((ROOT / "tests" / "fixtures" / "boc_extrait.txt").read_text(encoding="utf-8"))
    assert b.date == date(2026, 10, 30) and b.composite == 534.71 and abs(b.composite_ytd - 0.5465) < 1e-9
    assert b.capitalisation == 20968742899471 and b.volume == 942081 and b.valeur == 2038955431
    assert (b.n_transiges, b.n_hausse, b.n_baisse, b.n_inchanges) == (46, 25, 16, 5)
    sect = {x[0]: x for x in b.secteurs}
    assert abs(sect["Services pub."][4] - 1.298) < 1e-9 and sect["Industrie"][5] == 150.32
    c = b.cotations
    assert len(c) == 10 and c["NSBC"].nom == "NSIA BANQUE COTE D'IVOIRE" and abs(c["NSBC"].ytd - 0.6295) < 1e-9
    assert c["NTLC"].cours == 13400 and c["NTLC"].volume == 647 and c["NTLC"].valeur == 8579880 and c["NTLC"].per == 16.05
    assert c["SIVC"].cours == 1695 and c["SIVC"].rendement is None and c["SIVC"].per == 82.57
    assert abs(c["STAC"].rendement - 0.0372) < 1e-9 and c["STAC"].per is None and c["SAFC"].per == 63.67


def test_presentation_contexte_marche(analyses, mb):
    from datetime import date
    from pptx import Presentation

    from fiche_valeur.market_deck import build_market_deck, parse_boc_text
    boc = parse_boc_text((ROOT / "tests" / "fixtures" / "boc_extrait.txt").read_text(encoding="utf-8"))
    data, info = build_market_deck(list(analyses.values()), date(2026, 10, 30), mb, online=False, boc=boc, actus=[])
    prs = Presentation(io.BytesIO(data))
    assert len(prs.slides) == 4 and info["boc"] and info["redaction"] == "règles"
    s1 = {sh.name: sh for sh in prs.slides[0].shapes}
    assert s1["Text 5"].text_frame.text == "+54,65%" and s1["Text 8"].text_frame.text == "20 969"
    assert "OCTOBRE 2026" in s1["Text 17"].text_frame.text
    tableaux = " ".join(c.text for n_, sh in s1.items() if n_.startswith("Table ") for c in sh.table.rows[0].cells)
    assert "+161,79%" not in tableaux and "-12,03%" not in tableaux       # aucune ligne du modèle ne subsiste
    txt = " ".join(sh.text_frame.text for sl in prs.slides for sh in sl.shapes if sh.has_text_frame)
    assert "—" not in txt and " %" not in txt.replace("Base = 100", "")


def test_presentation_sans_boc_composite_de_la_base(analyses, mb):
    """BOC indisponible : le BRVM Composite vient de la base SMF (code BRVMC), jamais « n.d. »."""
    from datetime import date

    from fiche_valeur.market import INDEX_TICKER
    from fiche_valeur.market_deck import instantane
    assert INDEX_TICKER in mb.closes.columns
    ins = instantane(mb.closes.index.max().date(), mb, None, None)
    assert ins.composite and ins.composite_ytd is not None
    assert all(not c.symbole.upper().startswith("BRVM") for c in ins.titres)


def test_boc_codes_secteur_par_groupe(mb):
    """Code secteur imprimé une seule fois par groupe, nom sur deux lignes, titre non échangé : toutes les lignes
    sont lues, avec le secteur du référentiel ; les titres absents du BOC sont complétés par la base SMF."""
    from fiche_valeur.market_deck import instantane, parse_boc_text
    b = parse_boc_text((ROOT / "tests" / "fixtures" / "boc_codes_groupes.txt").read_text(encoding="utf-8"))
    c = b.cotations
    assert set(c) == {"CBIBF", "ETIT", "BOAN", "SICC", "CIEC", "SDCC"}
    assert c["CIEC"].secteur == "Services pub." and abs(c["ETIT"].ytd - 1.7391) < 1e-9 and c["ETIT"].cours == 63
    assert c["SICC"].volume == 0 and abs(c["SICC"].ytd - 1.5455) < 1e-9
    top = [x.symbole for x in instantane(mb.closes.index.max().date(), mb, b, None).top(6)]
    assert top[:2] == ["CBIBF", "ETIT"]
