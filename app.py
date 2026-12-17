"""Application Streamlit : fiche de valeur BRVM et rapport PowerPoint.

Lancer en local :  streamlit run app.py
"""
from __future__ import annotations

import io
import threading
import zipfile
from dataclasses import replace
from datetime import date
from pathlib import Path

import pandas as pd
import streamlit as st

from fiche_valeur import charts, config
from fiche_valeur.config import Settings
from fiche_valeur.export import build_excel, build_screening_excel, screening_frame
from fiche_valeur.fundamentals import RATIO_META, sig_table
from fiche_valeur.market import load_market_base, load_price_file
from fiche_valeur.parser import parse_workbook
from fiche_valeur.partial import MANUAL_COLUMNS, empty_manual_table, figures_from_market_base, figures_from_table
from fiche_valeur.pipeline import run_analysis
from fiche_valeur.publications import category_of, year_summary
from fiche_valeur.charia import rows_for_table
from fiche_valeur.interim_file import build_template as build_interim_template, parse_interim_file
from fiche_valeur.report_pdf import build_pdf
from fiche_valeur.report_pptx import build_pptx
from fiche_valeur.utils import (clean_text, fmt_fcfa, fmt_num, fmt_pct, fmt_price, fmt_pts, fmt_x, is_num)

ROOT = Path(__file__).resolve().parent
DEMO_EF = ROOT / "sample_data" / "demo_etats_financiers.xlsx"
DEMO_MKT = ROOT / "sample_data" / "demo_base_marche.xlsx"

st.set_page_config(page_title="Fiche de valeur BRVM", page_icon="📈", layout="wide",
                   initial_sidebar_state="expanded")

st.markdown(f"""
<style>
.block-container {{padding-top: 1.6rem; padding-bottom: 2rem;}}
h1, h2, h3 {{color: {config.NAVY}; font-family: Cambria, Caladea, Georgia, serif;}}
.fv-head {{background:{config.NAVY}; color:white; padding:14px 20px; border-radius:6px;
           border-bottom:4px solid {config.GOLD}; margin-bottom:12px;}}
.fv-head .t {{font-family: Cambria, Caladea, Georgia, serif; font-size:1.7rem; font-weight:700;}}
.fv-head .s {{opacity:.85; font-size:.95rem;}}
.fv-badge {{display:inline-block; color:white; padding:10px 18px; border-radius:6px; font-weight:700;
            font-size:1.5rem; letter-spacing:.5px;}}
.fv-small {{color:{config.MUTED}; font-size:.85rem;}}
</style>
""", unsafe_allow_html=True)


# ---------------------------------------------------------------------------
# Chargements mis en cache
# ---------------------------------------------------------------------------
def _code_version() -> str:
    """Empreinte du code de l'application : un changement de version invalide les données en cache
    (un classeur lu avec une ancienne version n'a pas les mêmes champs)."""
    import hashlib
    from pathlib import Path
    h = hashlib.md5()
    for f in sorted(Path(__file__).parent.joinpath("fiche_valeur").glob("*.py")):
        h.update(f.read_bytes())
    return h.hexdigest()[:10]


VER = _code_version()


def _digest(data: bytes | None) -> str:
    """Empreinte d'un fichier chargé : remplacer un classeur par un autre de même taille relance bien l'analyse."""
    import hashlib
    return hashlib.md5(data).hexdigest()[:12] if data else ""


@st.cache_data(show_spinner=False)
def _parse(data: bytes, name: str, ver: str = ""):
    return parse_workbook(data, filename=name)


@st.cache_data(show_spinner=False)
def _interim(data: bytes, ver: str = ""):
    return parse_interim_file(data)


@st.cache_data(show_spinner=False)
def _charia(data: bytes, ver: str = ""):
    from fiche_valeur.charia import parse_charia_file
    return parse_charia_file(data)


@st.cache_data(show_spinner=False)
def _interim_template(ver: str = ""):
    import json
    from pathlib import Path
    f = Path(__file__).parent / "data" / "publications_collectees.json"
    return build_interim_template(json.loads(f.read_text(encoding="utf-8")) if f.exists() else None)


@st.cache_data(show_spinner=False)
def _market(data: bytes, ver: str = ""):
    return load_market_base(io.BytesIO(data))


PERSO_LABELS = {"rf": "taux sans risque", "erp": "prime de risque", "g": "croissance perpétuelle",
                "beta": "bêta par défaut", "dyn_val": "dynamique intermédiaire dans la juste valeur",
                "s_buy": "seuil d'achat", "s_sell": "seuil de vente", "use_def": "multiples de référence",
                "pm": "poids de la méthode {m}", "w": "poids du pilier {m}"}


def settings_for(ap_t, base: Settings) -> Settings:
    """Paramètres d'un titre : valeurs automatiques du titre, remplacées par les hypothèses personnalisées."""
    from fiche_valeur import valorisation_commune as vc_
    pr = st.session_state.get("perso", {})
    d0 = Settings()
    auto_w = dict(ap_t.poids) if ap_t is not None and ap_t.poids else dict(d0.poids)
    w_t = {k: float(pr.get(f"w|{k}", auto_w.get(k, d0.poids[k]))) for k in config.PILLAR_LABELS}
    pm = {f: {m: float(pr.get(f"pm|{f}|{m}", v)) for m, v in vc_.poids_standards(f == "banque").items()}
          for f in ("entreprise", "banque")}
    pm_std = all(pm[f][m] == v for f in pm for m, v in vc_.poids_standards(f == "banque").items())
    return replace(
        base,
        taux_sans_risque=float(pr.get("rf", ap_t.rf if ap_t is not None else 6.5)),
        prime_risque_marche=float(pr.get("erp", 5.5)), croissance_long_terme=float(pr.get("g", 3.0)),
        beta_defaut=float(pr.get("beta", ap_t.beta if ap_t is not None else 1.0)),
        seuil_potentiel_achat=float(pr.get("s_buy", ap_t.seuil_achat if ap_t is not None else 15.0)),
        seuil_potentiel_vente=float(pr.get("s_sell", ap_t.seuil_vente if ap_t is not None else -15.0)),
        multiples_defaut=bool(pr.get("use_def", True)), dynamique_valorisation=bool(pr.get("dyn_val", False)),
        poids=w_t, poids_methodes=None if pm_std else pm, taux_sans_risque_saisi="rf" in pr)


@st.cache_data(show_spinner="Lecture des fichiers par le moteur commun de valorisation...")
def _commun(ef: bytes | None, mkt: bytes | None, ver: str = ""):
    """États financiers et base SMF lus par le moteur commun (identique à l'application SMF)."""
    from fiche_valeur import valorisation_commune as vc
    errs: list[str] = []
    try:
        ef_c = vc.lire_etats_financiers(ef) if ef else None
    except Exception as exc:
        ef_c = None
        errs.append(f"classeur des états financiers illisible ({type(exc).__name__} : {exc})")
    try:
        base_c = vc.lire_base_smf(mkt) if mkt else None
    except Exception as exc:
        base_c = None
        errs.append(f"base SMF illisible ({type(exc).__name__} : {exc})")
    return ef_c, base_c, errs


@st.cache_data(show_spinner=False)
def _prices(data: bytes, name: str, ver: str = ""):
    return load_price_file(io.BytesIO(data), name)


@st.cache_data(show_spinner="Préparation des paramètres du titre...", ttl=3600)
def _auto_params(ticker: str, ef_bytes, ef_name: str, mkt_bytes, online: bool, ver: str = ""):
    from fiche_valeur.autoparams import suggest
    wb_ = _parse(ef_bytes, ef_name, VER) if ef_bytes else None
    mb_ = _market(mkt_bytes, VER) if mkt_bytes else None
    try:
        return suggest(ticker, wb_, mb_, online)
    except Exception:
        return None


@st.cache_data(show_spinner=False)
def _report_from_pdf(data: bytes, title: str):
    from fiche_valeur.publications import parse_report_pdf
    return parse_report_pdf(data, title, "Document chargé par l'utilisateur")


@st.cache_data(show_spinner=False, ttl=3600)
def _report_from_url(url: str):
    from fiche_valeur.publications import fetch_url_report
    return fetch_url_report(url)


def _secret(key: str) -> str:
    try:
        return st.secrets.get(key, "")
    except Exception:
        return ""


# ---------------------------------------------------------------------------
# Titres ajoutés par l'utilisateur (conservés pendant la session)
# ---------------------------------------------------------------------------
for _t, _v in st.session_state.get("custom_tickers", {}).items():
    config.register_ticker(_t, _v["nom"], _v["pays"], _v["secteur"])

LEVEL_TAG = {"complet": "états financiers", "chiffres_cles": "chiffres clés", "marche": "marché seul"}


def _universe(wb, demo: bool) -> list[str]:
    """Tous les titres de la cote (référentiel) et ceux du classeur ; en démonstration, ceux du classeur."""
    in_wb = set(wb.companies) if wb is not None else set()
    for t_, c_ in (wb.companies if wb is not None else {}).items():
        if t_ not in config.TICKERS and not demo:
            config.register_ticker(t_, c_.name, c_.country, c_.sector)
    if demo:
        return sorted(in_wb)
    return sorted(set(config.TICKERS) | in_wb)


# ---------------------------------------------------------------------------
# Barre latérale
# ---------------------------------------------------------------------------
with st.sidebar:
    with st.expander("Guide : quelles données fournir ?", expanded=False):
        st.markdown(
            "L'application analyse **tous les titres de la BRVM**, même sans état financier détaillé. "
            "Plus vous fournissez de données, plus l'analyse est complète et la conviction élevée.\n\n"
            "**Niveau 1 - Analyse complète.** Classeur des états financiers (une feuille par ticker, au moins "
            "trois exercices). Donne : soldes intermédiaires de gestion, ratios, solidité, croissance, comparaison "
            "aux pairs, valorisation par PER, P/B, Gordon, dividendes et VE/EBE.\n\n"
            "**Niveau 2 - Chiffres clés.** Chiffre d'affaires, résultat net, capitaux propres, résultat "
            "d'exploitation (feuille Tableau de bord de la base SMF), sinon BNPA et dividendes lus sur sikafinance, "
            "ou saisis dans l'onglet d'analyse. "
            "Donne : croissance, PER, rendement, valorisation. Pas de solidité financière ; conviction plafonnée.\n\n"
            "**Niveau 3 - Marché seul.** Cours, volumes, dividendes. Donne : analyse technique, valorisation par "
            "les dividendes, macro et actualités. Signal indicatif prudent, conviction faible, pas de VENDRE "
            "et achat seulement avec un fort potentiel.\n\n"
            "**Exercice en cours.** À tous les niveaux, la dernière publication (rapport d'activités trimestriel ou "
            "semestriel, états financiers annuels) est lue sur richbourse.com ou dans le PDF que vous chargez : ses "
            "soldes N / N-1 alimentent la fiche et le pilier croissance.\n\n"
            "Chaque fiche indique le niveau atteint, le taux de couverture des données et ce qu'il faut "
            "ajouter pour monter d'un niveau.")

    st.markdown("### 1. Données")
    ef_file = st.file_uploader(
        "États financiers (classeur Excel)", type=["xlsx", "xlsm"],
        help="Ex. Etats_Financiers_2021_2025.xlsx. Une feuille par société, nommée par son ticker (SNTS, SGBC...). "
             "Chaque feuille contient une ligne d'en-tête « Poste | 2021 | 2022 | ... », l'unité (millions FCFA...) "
             "dans le titre, puis les lignes du compte de résultat et du bilan. Les titres absents du classeur "
             "restent analysables aux niveaux 2 et 3.")
    st.caption("Facultatif mais recommandé. Alimente le niveau 1 et les comparaisons entre sociétés.")
    mkt_file = st.file_uploader(
        "Base de données SMF (classeur Excel)", type=["xlsx", "xlsm"],
        help="Classeur « Base de données - SMF ». Feuilles reconnues par leur nom : Cours (Date puis une colonne "
             "par ticker, .BRVMCI pour le BRVM Composite), Volume moyen (montants échangés, convertis en titres), "
             "Tableau de bord (capitaux propres, résultat net, chiffre d'affaires, résultat d'exploitation, flux "
             "de trésorerie par année), Historique_dividende (dividende net par action, exercice en lignes), "
             "Moyenne_cours, Nb_titres (titres flottants, nombre de titres).")
    st.caption("À charger après le classeur des états financiers. Apporte cours, volumes, dividendes, nombre de "
               "titres et chiffres clés de toute la cote : les titres hors classeur passent au niveau 2 avec "
               "capitaux propres (ROE, P/B), et les exercices manquants du classeur sont complétés.")
    int_file = st.file_uploader(
        "Publications intermédiaires T1, S1, T3 (classeur Excel)", type=["xlsx", "xlsm"],
        help="Fichier de suivi tenu par CGF Gestion : une ligne par titre, exercice et période (feuilles Entreprises et "
             "Banques), indicateurs cumulés depuis le 1er janvier en millions de FCFA. Il apporte la dynamique de "
             "l'exercice en cours (croissance face à la même période de l'an dernier, tendance, 12 mois glissants), qui "
             "s'ajoute aux états financiers du dernier exercice clos. Il prime sur la lecture en ligne de richbourse.com.")
    st.caption("Facultatif, à charger après la base SMF. La dernière publication est aussi lue en ligne si les données "
               "en ligne sont activées.")
    with st.expander("Modèle du fichier des publications intermédiaires"):
        st.caption("Classeur à tenir à jour (feuilles Entreprises, Banques, Suivi, Lisez-moi), livré avec les publications "
                   "déjà collectées et leurs sources.")
        st.download_button("Télécharger le modèle (Excel)", _interim_template(VER),
                           file_name="Publications_Intermediaires_CGF.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    ch_file = st.file_uploader(
        "Screening Charia (classeur Excel)", type=["xlsx", "xlsm"],
        help="Fichier « CHARIA SCREENING MODEL » (feuille TEST SCREENING UMOA, symbole en colonne AA). Quatre standards "
             "(FTSE, DJIM, S&P, Malaysia) et filtre préalable sur les revenus portant intérêt : un titre est compatible "
             "s'il valide au moins 3 standards sur 4. Banques, tabac, jeux et alcool sont exclus d'office.")
    st.caption("Facultatif. Sans ce fichier, la conformité est recalculée à partir des états financiers du classeur "
               "lorsqu'ils sont disponibles.")
    px_file = st.file_uploader(
        "Historique du titre analysé (CSV ou Excel)", type=["csv", "xlsx", "txt"],
        help="Colonnes Date, Ouverture, Plus haut, Plus bas, Clôture, Volume (français ou anglais). Remplace "
             "l'historique de la base de marché et des sources en ligne pour le titre sélectionné uniquement.")
    st.caption("Facultatif. Export d'un historique de cours pour un seul titre.")
    demo = False
    if ef_file is None:
        demo = st.toggle("Utiliser les classeurs de démonstration", value=False,
                         help="Six sociétés fictives avec leurs cours : permet de tester l'application sans "
                              "aucune donnée réelle.")

    if ef_file is not None:
        ef_bytes, ef_name = ef_file.getvalue(), ef_file.name
    elif demo and DEMO_EF.exists():
        ef_bytes, ef_name = DEMO_EF.read_bytes(), DEMO_EF.name
    else:
        ef_bytes, ef_name = None, ""
    if mkt_file is not None:
        mkt_bytes = mkt_file.getvalue()
    elif demo and ef_file is None and DEMO_MKT.exists():
        mkt_bytes = DEMO_MKT.read_bytes()
    else:
        mkt_bytes = None

    wb = _parse(ef_bytes, ef_name, VER) if ef_bytes else None
    mb = _market(mkt_bytes, VER) if mkt_bytes else None
    int_bytes = int_file.getvalue() if int_file is not None else None
    idata = _interim(int_bytes, VER) if int_bytes else None
    ch_bytes = ch_file.getvalue() if ch_file is not None else None
    chdata = _charia(ch_bytes, VER) if ch_bytes else None
    if chdata is not None:
        nc_ = sum(1 for r_ in chdata.results.values() if r_.statut == "compatible")
        if chdata.results:
            st.success(f"Screening Charia : {len(chdata.results)} titres lus, {nc_} compatibles.")
        for n_ in chdata.notes:
            st.warning(n_)
    in_wb = set(wb.companies) if wb is not None else set()
    if idata is not None:
        if idata.rows:
            st.success(f"Publications intermédiaires : {len(idata.tickers)} titres, {idata.n_rows} lignes renseignées.")
        for n_ in idata.notes:
            st.warning(n_)
        if idata.unknown:
            st.warning("Tickers non reconnus dans le fichier des publications : " + ", ".join(idata.unknown[:10]))
    # Date d'arrêté -----------------------------------------------------------------------------
    from fiche_valeur.cutoff import default_as_of, last_closed_exercise
    px_default = _prices(px_file.getvalue(), px_file.name, VER) if px_file is not None else None
    asof_default = default_as_of(mb, idata, px_default)
    st.markdown("### Date d'arrêté")
    as_of = st.date_input(
        "Fiches arrêtées au", value=asof_default, max_value=date.today(), format="DD/MM/YYYY",
        key=f"asof_{asof_default:%Y%m%d}",
        help="Les fiches sont produites avec les seules données connues à cette date : exercices clos jusqu'au "
             "31/12 de l'année précédente (l'exercice de l'année est inclus au 31/12), publications intermédiaires "
             "parues jusqu'à cette date (à défaut de date de publication : fin de période au 31/03, 30/06, 30/09), "
             "dividendes payés et cours jusqu'à cette date. Par défaut : dernière date à jour dans les fichiers chargés.")
    st.caption(f"Par défaut : {asof_default:%d/%m/%Y} (dernière date à jour des fichiers chargés). Exercices retenus "
               f"jusqu'au 31/12/{last_closed_exercise(as_of)}.")
    from fiche_valeur import valorisation_commune as _vc
    st.caption(f"Valeur fondamentale : moteur commun v{_vc.VERSION} (empreinte {_vc.empreinte_moteur()}), identique "
               "à celui de l'application SMF. Les deux applications affichent la même valeur lorsqu'elles chargent les "
               "mêmes fichiers (états financiers et base SMF) à la même date d'arrêté.")
    if wb is not None and getattr(wb, "sheet_report", None):
        read_ok = [r for r in wb.sheet_report if r[2].startswith("lue")]
        with st.expander(f"Lecture du classeur : {len(read_ok)} feuille(s) rattachée(s) à un titre"):
            st.caption("Chaque feuille est rattachée à un titre par son nom (ticker, raison sociale ou autre nom "
                       "usuel). Une feuille ignorée ou mal rattachée laisse le titre aux niveaux 2 ou 3 : "
                       "renommez-la avec le ticker (ex. FTSC).")
            st.dataframe(pd.DataFrame([(sh, t or "", stt) for sh, t, stt in wb.sheet_report],
                                      columns=["Feuille", "Titre", "Statut"]), hide_index=True, width="stretch")
    if mb is not None and mb.closes is not None and not mb.closes.empty:
        st.success(f"Base SMF : {len([t_ for t_ in mb.tickers if t_ in config.TICKERS])} titres cotés, cours "
                   f"jusqu'au {mb.closes.index.max():%d/%m/%Y}, chiffres clés pour {len(mb.fundamentals)} titres.")

    st.markdown("### 2. Valeur analysée")
    all_tickers = _universe(wb, demo)

    def _fmt_ticker(t_: str) -> str:
        tag = "états financiers" if t_ in in_wb else "hors classeur"
        return f"{t_} - {config.TICKERS.get(t_, {}).get('nom', t_)} ({tag})"

    ticker = st.selectbox("Société", all_tickers, format_func=_fmt_ticker,
                          index=0 if all_tickers else None,
                          help=f"{len(all_tickers)} titres. « états financiers » : présent dans le classeur "
                               f"(niveau 1). « hors classeur » : analysé sur chiffres clés (niveau 2) ou sur "
                               f"données de marché (niveau 3).")
    if not demo:
        with st.expander("Ajouter ou mettre à jour un titre"):
            st.caption("Pour une introduction récente ou un titre absent de la liste. Le pays sert à "
                       "l'environnement macroéconomique, le secteur aux multiples de référence.")
            n_t = st.text_input("Ticker BRVM", placeholder="Ex. ABCD", max_chars=8).strip().upper()
            n_n = st.text_input("Raison sociale", placeholder="Ex. Société Anonyme Exemple")
            n_c = st.selectbox("Pays", list(config.COUNTRIES), format_func=lambda k_: config.COUNTRIES[k_]["nom"])
            n_s = st.selectbox("Secteur", config.SECTORS + ["Non classé"])
            if st.button("Enregistrer le titre", disabled=not n_t):
                st.session_state.setdefault("custom_tickers", {})[n_t] = {"nom": n_n or n_t, "pays": n_c, "secteur": n_s}
                st.rerun()
            st.markdown("---")
            st.caption("Recherche des titres cotés sur brvm.org qui ne figurent pas dans la liste.")
            if st.button("Rechercher les nouveaux titres"):
                from fiche_valeur.market import fetch_brvm_capitalisations
                errs: list[str] = []
                capi = fetch_brvm_capitalisations(errs)
                if capi is None:
                    st.warning("brvm.org n'a pas répondu : " + (errs[0] if errs else "source indisponible."))
                else:
                    new = [t_ for t_ in capi.index if t_ not in config.TICKERS]
                    if not new:
                        st.success("Aucun titre nouveau : la liste est à jour.")
                    else:
                        for t_ in new:
                            nm = str(capi.loc[t_, "nom"]).strip() or t_
                            st.session_state.setdefault("custom_tickers", {})[t_] = {
                                "nom": nm, "pays": config.guess_country(t_), "secteur": "Non classé"}
                        st.rerun()

    st.markdown("### 3. Paramètres")
    online = st.toggle("Compléter avec les données en ligne", value=not demo,
                       help="Active la consultation de sikafinance (cours, volumes, chiffres clés, dividendes), "
                            "brvm.org (nombre de titres, capitalisation, dividendes), richbourse (publications et "
                            "annonces), FMI (croissance, inflation) et Google Actualités. Désactivez pour travailler "
                            "uniquement sur vos fichiers.")
    auto = st.toggle("Paramètres automatiques selon le titre", value=True,
                     help="Préremplit chaque champ ci-dessous pour le titre choisi, avec sa source : données de "
                          "marché utilisées, taux souverain du pays, bêta médian du secteur, seuils proportionnés à "
                          "la volatilité, pondération adaptée à la liquidité, annonces officielles récentes. "
                          "Modifiez seulement ce que vous voulez corriger.")
    ap = _auto_params(ticker, ef_bytes, ef_name, mkt_bytes, online, VER) if (auto and ticker) else None
    sfx = f"{ticker}_{int(auto)}_{int(online)}_{_digest(mkt_bytes)}"

    # Hypothèses personnalisées : un champ modifié est verrouillé (il ne revient pas à sa valeur automatique quand
    # on change de titre) jusqu'au retour explicite aux paramètres automatisés ; il s'applique aussi au tableau de
    # bord multi-valeurs. Les champs non modifiés restent automatiques, propres à chaque titre.
    perso = st.session_state.setdefault("perso", {})
    gen = st.session_state.get("perso_gen", 0)
    if perso:
        st.info("Hypothèses personnalisées, conservées pour tous les titres et le tableau multi-valeurs : "
                + ", ".join(PERSO_LABELS.get(k_.split("|")[0], k_).replace("{m}", k_.split("|")[-1]) for k_ in perso)
                + ".")
        if st.button("Revenir aux paramètres automatisés", width="stretch"):
            st.session_state["perso"] = {}
            st.session_state["perso_gen"] = gen + 1
            st.rerun()

    def _lock(field, widget, label, auto_value, **kw):
        """Champ verrouillable : valeur personnalisée si elle existe, sinon valeur automatique du titre."""
        locked = field in perso
        key = f"{field}_perso_g{gen}" if locked else f"{field}_{sfx}_g{gen}"
        if key in st.session_state:
            val = widget(label + (" 🔒" if locked else ""), key=key, **kw)
        else:
            val = widget(label + (" 🔒" if locked else ""), value=perso.get(field, auto_value), key=key, **kw)
        if locked or val != auto_value:
            if not locked:
                perso[field] = val
                st.session_state[f"{field}_perso_g{gen}"] = val
                st.rerun()
            perso[field] = val
        return val

    def _src(txt):
        if ap is not None and txt:
            st.caption(f"Auto : {txt}")

    defaults = Settings()
    with st.expander("Données de marché et événements" + (" (préremplis)" if ap else ""), expanded=False):
        st.caption("Valeurs utilisées pour l'analyse. Une valeur modifiée remplace toutes les sources automatiques "
                   "pour ce titre." if ap else
                   "Chaque valeur saisie remplace toutes les sources automatiques. Laissez à 0 pour utiliser les "
                   "données du classeur, de la base de marché ou en ligne.")
        p_price = float(ap.price) if ap and is_num(ap.price) else 0.0
        p_shares = float(ap.shares) if ap and is_num(ap.shares) else 0.0
        p_float = round(float(ap.float_pct) * 100, 2) if ap and is_num(ap.float_pct) else 0.0
        p_dps = float(ap.dps) if ap and is_num(ap.dps) else 0.0
        p_dps_y = int(ap.dps_exercice) if ap and ap.dps_exercice else last_closed_exercise(as_of)
        m_price = st.number_input("Cours (FCFA)", min_value=0.0, value=p_price, step=5.0, key=f"px_{sfx}", format="%.0f",
                                  help="Dernier cours de clôture du titre. Sert au potentiel, au PER, au rendement.")
        _src(ap.price_src if ap else "")
        m_shares = st.number_input("Nombre de titres", min_value=0.0, value=p_shares, step=1000.0, key=f"nb_{sfx}", format="%.0f",
                                   help="Nombre total d'actions du capital (ex. 100 000 000). Source : brvm.org, "
                                        "rubrique Capitalisations, ou rapport annuel. Nécessaire au BPA, PER, P/B.")
        _src(ap.shares_src if ap else "")
        m_float = st.number_input("Flottant (%)", min_value=0.0, max_value=100.0, value=min(100.0, p_float), step=1.0,
                                  key=f"fl_{sfx}", help="Part du capital librement négociable, en %. Sert à mesurer "
                                                        "la liquidité (rotation du flottant).")
        _src(ap.float_src if ap else "")
        m_dps = st.number_input("Dividende net par action (FCFA)", min_value=0.0, value=p_dps, step=5.0,
                                key=f"dps_{sfx}", help="Dividende net d'impôt versé par action au titre du dernier "
                                                       "exercice. Remplace les dividendes de la base ou en ligne.")
        m_dps_y = st.number_input("Exercice du dividende", min_value=2015, max_value=2035, value=p_dps_y,
                                  key=f"dpsy_{sfx}", help="Exercice auquel se rapporte le dividende saisi.")
        _src(ap.dps_src if ap else "")
        major = st.checkbox("Événement majeur en cours (OPA, augmentation de capital, litige...)",
                            value=bool(ap.major_event) if ap else False, key=f"maj_{sfx}",
                            help="Place le titre en position d'attente jusqu'à clarification, sauf s'il est déjà à "
                                 "vendre. Coché automatiquement si une annonce récente le justifie.")
        _src(ap.major_src if ap else "")
        notes = st.text_area("Informations communiquées par la société", value=ap.notes if ap else "",
                             key=f"notes_{sfx}",
                             placeholder="Faits marquants, guidance, communiqué de résultats, projet de dividende...",
                             help="Texte libre (communiqué, résultats, assemblée générale). Il figure dans la fiche et sa "
                                  "tonalité est intégrée à la note actualités.")
        _src(ap.notes_src if ap else "")
    with st.expander("Hypothèses de valorisation" + (" (préremplies)" if ap else "")):
        st.caption("Ces paramètres fixent le coût des fonds propres k = taux sans risque + bêta x prime de risque.")
        rf = _lock("rf", st.number_input, "Taux sans risque (%)", float(ap.rf) if ap else 6.50, step=0.05,
                   help="Rendement des titres souverains UMOA de maturité longue (5 à 10 ans).")
        _src(ap.rf_src if ap else "")
        erp = _lock("erp", st.number_input, "Prime de risque actions (%)", 5.50, step=0.25,
                              help="Rendement supplémentaire exigé pour détenir des actions plutôt que le "
                                   "sans-risque. Usuel : 5 à 7% sur la BRVM.")
        g = _lock("g", st.number_input, "Croissance perpétuelle (%)", 3.00, step=0.25,
                            help="Croissance des dividendes à très long terme. Ne doit pas dépasser la "
                                 "croissance nominale de l'économie (3 à 4%).")
        beta = _lock("beta", st.number_input, "Bêta par défaut", float(ap.beta) if ap else 1.00, step=0.05,
                               help="Utilisé si la régression du titre sur le BRVM Composite n'est pas significative.")
        _src(ap.beta_src if ap else "")
        dyn_val = _lock(
            "dyn_val", st.checkbox, "Intégrer la dynamique des publications intermédiaires dans la juste valeur", False,
            help="Le PER est appliqué pour moitié au BPA des 12 mois glissants (30% après un seul trimestre publié) "
                 "et pour moitié au BPA du dernier exercice clos. Décoché (réglage standard), la dynamique n'agit que "
                 "sur le pilier croissance et la juste valeur reste identique à celle de l'application SMF.")
        s_buy = _lock("s_buy", st.number_input, "Potentiel minimal pour ACHAT (%)",
                      float(ap.seuil_achat) if ap else 15.0, step=1.0,
                                help="Potentiel de hausse vers la juste valeur à partir duquel un titre est "
                                     "considéré en décote.")
        s_sell = _lock("s_sell", st.number_input, "Potentiel maximal pour VENDRE (%)",
                       float(ap.seuil_vente) if ap else -15.0, step=1.0,
                                 help="Potentiel en dessous duquel un titre est considéré en surcote.")
        _src(ap.seuil_src if ap else "")
        use_def = _lock("use_def", st.toggle, "Multiples de référence si pairs insuffisants", True,
                            help="Quand le classeur compte moins de deux comparables, utilise des multiples "
                                 "sectoriels de référence (config.SECTOR_MULTIPLES), signalés dans la fiche.")
    with st.expander("Pondération des méthodes de valorisation"):
        from fiche_valeur import valorisation_commune as _vcp
        st.caption("Poids de chaque méthode dans la juste valeur (renormalisés sur les méthodes applicables ; 0 écarte "
                   "la méthode). Les valeurs proposées sont les réglages standards, identiques dans l'application SMF : "
                   "tout autre choix peut écarter les deux valorisations. Pour un titre absent du classeur commun, "
                   "« DCF » s'applique à la méthode VE/EBE de la fiche.")
        poids_m = {}
        for fam, lib in (("entreprise", "Entreprises"), ("banque", "Banques")):
            st.markdown(f"**{lib}**")
            std = _vcp.poids_standards(fam == "banque")
            cols_m = st.columns(len(std))
            poids_m[fam] = {}
            for i, (m, v) in enumerate(std.items()):
                with cols_m[i]:
                    poids_m[fam][m] = _lock(f"pm|{fam}|{m}", st.number_input, m, float(v), min_value=0.0,
                                            max_value=100.0, step=5.0)
        poids_std = all(abs(poids_m[f][m] - v) < 1e-9 for f in poids_m
                        for m, v in _vcp.poids_standards(f == "banque").items())
        if not poids_std:
            st.warning("Pondérations différentes des réglages standards : la juste valeur peut différer de la valeur "
                       "fondamentale de l'application SMF.")
    with st.expander("Pondération des piliers" + (" (adaptée au titre)" if ap else "")):
        st.caption("Poids relatifs des six piliers dans la note globale (renormalisés automatiquement). "
                   "Un pilier non évalué faute de données est ignoré.")
        _src(ap.poids_src if ap else "")
        w = {}
        base_w = ap.poids if ap else defaults.poids
        helps = {"valorisation": "Potentiel vers la juste valeur, PER relatif, rendement.",
                 "qualite": "ROE, marges, structure financière, solidité (niveau 1 uniquement).",
                 "croissance": "Croissance du chiffre d'affaires et du résultat.",
                 "technique": "Tendance, momentum, force relative, volatilité.",
                 "macro": "Croissance, inflation, politique monétaire, sensibilité du secteur.",
                 "sentiment": "Tonalité des actualités récentes."}
        for k, lab in config.PILLAR_LABELS.items():
            w[k] = _lock(f"w|{k}", st.slider, lab, int(base_w.get(k, defaults.poids[k])), min_value=0, max_value=50,
                         step=5, help=helps.get(k))
    with st.expander("Politique monétaire BCEAO"):
        st.caption("Dernière décision du Comité de Politique Monétaire. À vérifier avant diffusion.")
        b = dict(config.BCEAO)
        b["taux_directeur"] = st.number_input("Taux directeur (%)", value=float(b["taux_directeur"]), step=0.25)
        b["guichet_pret_marginal"] = st.number_input("Guichet de prêt marginal (%)", value=float(b["guichet_pret_marginal"]), step=0.25)
        b["inflation_uemoa_prevue"] = st.number_input("Inflation UEMOA attendue (%)", value=float(b["inflation_uemoa_prevue"]), step=0.1)
        b["croissance_uemoa_prevue"] = st.number_input("Croissance UEMOA attendue (%)", value=float(b["croissance_uemoa_prevue"]), step=0.1)
        b["date_reference"] = st.text_input("Réunion du CPM de référence", value=b["date_reference"])
    with st.expander("Rédaction assistée par Claude (facultatif)"):
        key_secret = _secret("ANTHROPIC_API_KEY")
        use_ai = st.toggle("Reformuler la thèse avec Claude", value=False,
                           help="Seules les données calculées sont transmises ; le signal n'est jamais modifié.")
        api_key = key_secret or st.text_input("Clé API Anthropic", type="password",
                                              help="Clé personnelle (console.anthropic.com). Non enregistrée. "
                                                   "En déploiement, préférez le secret ANTHROPIC_API_KEY.")
        model = st.text_input("Modèle", value="claude-sonnet-5-5")
    with st.expander("Identité du document"):
        house = st.text_input("Société de gestion", value=config.DEFAULT_HOUSE,
                              help="Affichée en en-tête et pied de page des fiches et rapports.")
        analyst = st.text_input("Analyste", value="", help="Nom affiché sur la couverture du rapport PowerPoint.")

settings = Settings(taux_sans_risque=rf, prime_risque_marche=erp, croissance_long_terme=g, beta_defaut=beta,
                    poids=w, seuil_potentiel_achat=s_buy, seuil_potentiel_vente=s_sell, en_ligne=online,
                    multiples_defaut=use_def, claude_api_key=api_key or "", claude_model=model,
                    maison=house or config.DEFAULT_HOUSE, analyste=analyst, date_arrete=as_of,
                    taux_sans_risque_saisi="rf" in perso,
                    dynamique_valorisation=dyn_val, poids_methodes=None if poids_std else poids_m)
commun = None
if ef_bytes and mkt_bytes:
    _ef_c, _base_c, _commun_errs = _commun(ef_bytes, mkt_bytes, VER)
    commun = (_ef_c, _base_c)
    for _e in _commun_errs:
        # sans ce message, toutes les fiches perdaient l'alignement sur l'application SMF sans explication
        st.sidebar.error(f"Moteur commun de valorisation : {_e}. Les justes valeurs sont celles propres à la fiche, "
                         "sans équivalent dans l'application SMF.")
overrides = {}


def _changed(val, auto_val) -> bool:
    """Une saisie n'est une surcharge que si elle diffère de la valeur proposée automatiquement."""
    if val <= 0:
        return False
    return not (is_num(auto_val) and abs(val - float(auto_val)) <= 1e-6 * max(1.0, abs(float(auto_val))))


if _changed(m_price, ap.price if ap else None):
    overrides["price"] = m_price
if _changed(m_shares, ap.shares if ap else None):
    overrides["shares"] = m_shares
if _changed(m_float, round(ap.float_pct * 100, 2) if ap and is_num(ap.float_pct) else None):
    overrides["float_pct"] = m_float / 100
if _changed(m_dps, ap.dps if ap else None) or (ap and m_dps > 0 and ap.dps_exercice and int(m_dps_y) != ap.dps_exercice):
    overrides["dps"] = m_dps
    overrides["dps_exercice"] = int(m_dps_y)

# ---------------------------------------------------------------------------
# En-tête
# ---------------------------------------------------------------------------
st.markdown("# Fiche de valeur BRVM")
st.markdown('<span class="fv-small">Analyse fondamentale (SIG, ratios, solidité, pairs), valorisation '
            'multicritère, analyse technique, environnement macroéconomique et actualités, avec un signal '
            'ACHAT / CONSERVER / ATTENDRE / ALLÉGER / VENDRE. Fiche imprimable en PDF et rapport PowerPoint. '
            f'{len(all_tickers)} titres analysables.</span>', unsafe_allow_html=True)
if demo and ef_file is None:
    st.warning("Mode démonstration : sociétés et chiffres fictifs. Décochez-le dans la barre latérale pour analyser "
               "les valeurs réelles de la BRVM.")
if wb is None and not demo:
    st.info("Aucun classeur d'états financiers chargé : les titres sont analysés sur chiffres clés (niveau 2 : "
            "base SMF, saisie ou lecture en ligne) ou sur données de marché (niveau 3). Chargez votre classeur "
            "dans la barre latérale pour passer les titres qu'il contient au niveau 1.")
if wb is not None and wb.notes:
    for n in wb.notes:
        st.error(n)
if not ticker:
    st.stop()

tab_one, tab_batch = st.tabs(["Analyse d'une valeur", "Tableau de bord multi-valeurs"])

# ---------------------------------------------------------------------------
# Tableau de bord multi-valeurs
# Rendu avant l'onglet d'analyse, qui s'interrompt (st.stop) tant qu'aucune analyse n'est lancée.
# ---------------------------------------------------------------------------
with tab_batch:
    st.write("Analyse en série de tous les titres de la cote : tableau des signaux, export Excel et archive des "
             "fiches PDF. Les titres hors classeur sont analysés aux niveaux 2 ou 3 (chiffres clés en ligne, "
             "sinon données de marché).")
    mkt_tickers = set(mb.tickers) if mb is not None else set()
    cover = pd.DataFrame([{
        "Ticker": t_, "Société": config.TICKERS.get(t_, {}).get("nom", t_),
        "Secteur": config.TICKERS.get(t_, {}).get("secteur", "n.d."),
        "Pays": config.COUNTRIES.get(config.TICKERS.get(t_, {}).get("pays", ""), {}).get("nom", "n.d."),
        "États financiers": "Oui" if t_ in in_wb else "Non",
        "Base de marché": "Oui" if t_ in mkt_tickers else "Non",
        "Chiffres clés SMF": "Oui" if figures_from_market_base(mb, t_) is not None else "Non",
        "Publications intermédiaires": ("%s %d" % (idata.latest(t_)[1], idata.latest(t_)[0])
                                        if idata is not None and idata.latest(t_) else "Non"),
        "Charia": (chdata.results[t_].label if chdata is not None and t_ in chdata.results else "n.d."),
        "Niveau attendu": ("Niveau 1" if t_ in in_wb else
                           ("Niveau 2" if figures_from_market_base(mb, t_) is not None else
                            ("Niveau 2 ou 3" if online else "Niveau 3"))),
    } for t_ in all_tickers])
    n1 = int((cover["États financiers"] == "Oui").sum())
    st.caption(f"{len(cover)} titres : {n1} avec états financiers (niveau 1), {len(cover) - n1} hors classeur.")
    with st.expander("Liste des titres et données disponibles"):
        st.dataframe(cover, hide_index=True, width="stretch")
    chosen = st.multiselect("Valeurs à analyser", all_tickers, default=all_tickers,
                            format_func=lambda t_: f"{t_} - {config.TICKERS.get(t_, {}).get('nom', t_)}")
    with_pdf = st.checkbox("Inclure les fiches PDF dans l'archive", value=True)
    _pr = st.session_state.get("perso", {})
    st.caption(("Hypothèses personnalisées appliquées à tous les titres : "
                + ", ".join(PERSO_LABELS.get(k_.split("|")[0], k_).replace("{m}", k_.split("|")[-1]) for k_ in _pr)
                + ". Les autres paramètres sont " + ("automatiques, propres à chaque titre." if auto else "les valeurs par défaut."))
               if _pr else ("Paramètres automatiques propres à chaque titre (taux souverain du pays, bêta du secteur, "
                            "seuils, pondérations)." if auto else "Paramètres par défaut pour tous les titres."))
    if st.button("Analyser la sélection", type="primary", disabled=not chosen):
        results, errors = [], []
        bar = st.progress(0.0, text="Démarrage...")
        batch_settings = replace(settings, claude_api_key="")
        for i, t_ in enumerate(chosen):
            bar.progress(i / max(1, len(chosen)), text=f"{t_} ({i + 1}/{len(chosen)})")
            try:
                ap_t = _auto_params(t_, ef_bytes, ef_name, mkt_bytes, online, VER) if auto else None
                results.append(run_analysis(wb, t_, settings_for(ap_t, batch_settings), market_base=mb, bceao=b,
                                            interim_data=idata,
                                        charia_data=chdata, commun=commun))
            except Exception as exc:  # une valeur en erreur n'arrête pas le lot
                errors.append(f"{t_} : {type(exc).__name__} {exc}")
        # Archive construite avant tout enregistrement : un lot interrompu ne laisse pas d'état incomplet
        zbuf = io.BytesIO()
        with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("Tableau_des_signaux.xlsx", build_screening_excel(screening_frame(results)))
            if with_pdf:
                for i, r_ in enumerate(results):
                    bar.progress(i / max(1, len(results)), text=f"Fiche PDF {r_.company.ticker} ({i + 1}/{len(results)})")
                    try:
                        z.writestr(f"Fiche_{r_.company.ticker}.pdf", build_pdf(r_))
                    except Exception as exc:
                        errors.append(f"{r_.company.ticker} (fiche PDF) : {type(exc).__name__} {exc}")
        bar.progress(1.0, text="Terminé")
        st.session_state["batch"] = results
        st.session_state["batch_errors"] = errors
        st.session_state["batch_zip"] = zbuf.getvalue()
    results = st.session_state.get("batch")
    if results:
        df = screening_frame(results)
        show = df.copy()
        for col in ("Potentiel", "Rendement", "ROE", "Couverture"):
            show[col] = show[col].map(lambda x: fmt_pct(x, 0 if col == "Couverture" else 1) if is_num(x) else "n.d.")
        for col in ("Note globale", "Vue fondamentale", "Technique", "Cours", "Juste valeur"):
            show[col] = show[col].map(lambda x: fmt_num(x) if is_num(x) else "n.d.")
        for col in ("PER", "P/B"):
            show[col] = show[col].map(lambda x: fmt_x(x, 1) if is_num(x) else "n.d.")
        st.dataframe(show, hide_index=True, width="stretch")
        counts = df["Signal"].value_counts()
        st.caption(" | ".join(f"{k_} : {v_}" for k_, v_ in counts.items())
                   + " | N1 : états financiers, N2 : chiffres clés, N3 : marché seul (conviction plafonnée).")
        zip_bytes = st.session_state.get("batch_zip")
        if zip_bytes:
            st.download_button("Télécharger l'archive (tableau Excel + fiches)", zip_bytes,
                               f"Fiches_BRVM_{as_of:%Y%m%d}.zip", "application/zip", type="primary",
                               on_click="ignore")
        else:
            st.download_button("Télécharger le tableau des signaux (Excel)", build_screening_excel(df),
                               f"Tableau_des_signaux_{as_of:%Y%m%d}.xlsx",
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               type="primary", on_click="ignore")
            st.caption("Archive des fiches indisponible (lot interrompu) : relancez l'analyse de la sélection.")
        for e_ in st.session_state.get("batch_errors", []):
            st.error(e_)

        # Présentation PowerPoint « Contexte de marché actions » -----------------------------------------------
        st.markdown("#### Présentation du contexte de marché")
        st.caption(f"Quatre diapositives au {as_of:%d/%m/%Y} : la première sur le modèle CGF « Le marché des actions de la "
                   "BRVM » (chiffres du Bulletin Officiel de la Cote du jour d'arrêté, sinon de la séance précédente, "
                   "complétés par la base SMF ; actualités du marché en ligne), puis les signaux de la cote, la "
                   "performance et la valorisation par secteur, les convictions et points de vigilance issus des fiches. "
                   + ("Textes rédigés par Claude (clé API renseignée)." if settings.claude_api_key else
                      "Textes rédigés automatiquement à partir des chiffres ; renseignez une clé API Claude (barre "
                      "latérale) pour une rédaction assistée."))
        tpl_file = st.file_uploader("Autre modèle PowerPoint (facultatif, même structure que le modèle CGF)",
                                    type=["pptx"], key="deck_tpl")
        if st.button("Préparer la présentation PowerPoint", key="deck_btn"):
            from fiche_valeur.market_deck import build_market_deck
            errs_d: list[str] = []
            with st.status("Préparation de la présentation...", expanded=False) as status_d:
                try:
                    deck, info_d = build_market_deck(
                        results, as_of, mb, online=online, template=tpl_file.getvalue() if tpl_file else None,
                        api_key=settings.claude_api_key, model=settings.claude_model, errors=errs_d,
                        progress=lambda m_: status_d.update(label=m_))
                    st.session_state["deck"] = (deck, info_d, errs_d)
                    status_d.update(label="Présentation prête", state="complete")
                except Exception as exc:
                    status_d.update(label="Échec de la préparation", state="error")
                    st.error(f"Présentation : {type(exc).__name__} {exc}")
        if st.session_state.get("deck"):
            deck, info_d, errs_d = st.session_state["deck"]
            st.download_button("Télécharger la présentation (PowerPoint)", deck,
                               f"Contexte_marche_actions_BRVM_{info_d['date']:%Y%m%d}.pptx",
                               "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                               type="primary", on_click="ignore")
            st.caption(("Chiffres du BOC du " + f"{info_d['date']:%d/%m/%Y}" if info_d["boc"] else
                        "BOC indisponible : chiffres de la base SMF") + f" ; {info_d['actualites']} actualité(s) du marché ; "
                       f"rédaction : {info_d['redaction']}.")
            for e_ in errs_d:
                st.warning(e_)


# ---------------------------------------------------------------------------
# Analyse d'une valeur
# ---------------------------------------------------------------------------
with tab_one:
    figures = None
    if ticker not in in_wb:
        with st.expander("Chiffres clés du titre (hors classeur) : à saisir pour une analyse plus complète",
                         expanded=False):
            st.markdown(
                "Ce titre n'a pas d'états financiers dans le classeur. Si vous activez les données en ligne, ses "
                "chiffres clés sont lus automatiquement sur sikafinance. Vous pouvez aussi les saisir ou les "
                "corriger ici ; **la saisie prime sur la lecture en ligne** et est prise en compte au clic sur "
                "« Lancer l'analyse ».")
            st.caption("Montants en millions de FCFA ; BNPA et dividende en FCFA par action. Laissez vide ce que "
                       "vous ne connaissez pas. Sources : rapport annuel, états financiers publiés sur brvm.org, "
                       "fiche société sikafinance. Les capitaux propres et le total du bilan ajoutent le ROE, le "
                       "P/B et le P/B justifié.")
            tkey = f"fig_{ticker}"
            if tkey not in st.session_state:
                st.session_state[tkey] = empty_manual_table()
            cfg = {col: st.column_config.NumberColumn(col, min_value=0.0 if "dividende" in col.lower() else None,
                                                      format="%.0f" if "millions" in col else "%.2f")
                   for col in MANUAL_COLUMNS.values()}
            cfg["Exercice"] = st.column_config.NumberColumn("Exercice", format="%d", step=1)
            edited = st.data_editor(st.session_state[tkey], hide_index=True, width="stretch", num_rows="dynamic",
                                    column_config=cfg, key=f"editor_{ticker}")
            st.session_state[tkey] = edited
            figures = figures_from_table(edited)
            st.caption("Aucune saisie : lecture en ligne (si activée), sinon analyse sur données de marché seules."
                       if figures is None else "Saisie détectée : elle sera utilisée à la prochaine analyse.")
    report = None
    with st.expander("Dernière publication de la société (soldes de l'exercice en cours)", expanded=False):
        st.markdown(
            "Les rapports d'activités trimestriels et semestriels et les états financiers annuels donnent les soldes "
            "de l'exercice en cours (chiffre d'affaires ou PNB, EBE, résultat d'exploitation, RAO, coût du risque, "
            "résultat net) face à la même période de l'an passé. **Données en ligne activées** : la publication la "
            "plus récente est recherchée automatiquement sur richbourse.com (relais des avis BRVM). Vous pouvez "
            "aussi charger le PDF ou coller son adresse ; votre document est alors prioritaire.")
        rep_file = st.file_uploader("PDF du rapport d'activités ou des états financiers", type=["pdf"],
                                    key=f"rep_{ticker}",
                                    help="Document publié par la société (brvm.org, richbourse.com, site de la "
                                         "société). Le PDF doit contenir du texte : un document scanné n'est pas lu.")
        rep_url = st.text_input("Ou adresse du document (lien « afficher-fichier » richbourse ou PDF)",
                                key=f"repurl_{ticker}", placeholder="https://www.richbourse.com/common/actualite/afficher-fichier/...")
        rep_title = st.text_input("Période couverte (facultatif)", key=f"reptitle_{ticker}",
                                  placeholder="Ex. Rapport d'activités - 1er semestre 2026",
                                  help="Sert à nommer la période si le document ne l'indique pas clairement.")
        if rep_file is not None:
            report = _report_from_pdf(rep_file.getvalue(), rep_title or rep_file.name.rsplit(".", 1)[0])
            if report is None:
                st.error("Aucun tableau d'indicateurs reconnu dans ce PDF (document scanné ou mise en page atypique).")
        elif rep_url.strip():
            report = _report_from_url(rep_url.strip())
            if report is None:
                st.error("Document inaccessible ou illisible à cette adresse.")
        if report is not None:
            st.caption(f"Document lu : {report.period or 'période non identifiée'}, {len(report.lines)} indicateurs, "
                       f"montants en {report.unit_label}.")
            st.dataframe(pd.DataFrame([(ln.label, fmt_num(ln.current / 1e9, 1), fmt_num(ln.previous / 1e9, 1),
                                        fmt_pct(ln.variation, sign=True) if is_num(ln.variation) else "n.s.")
                                       for ln in report.lines],
                                      columns=["Indicateur (Mds FCFA)", report.period or "N", report.period_prev or "N-1",
                                               "Variation"]), hide_index=True, width="stretch")
    run_key = (ticker, ef_name, _digest(ef_bytes), online, tuple(sorted(overrides.items())), rf, erp, g, beta,
               tuple(sorted(w.items())), s_buy, s_sell, major, notes, use_ai, tuple(sorted(b.items())), house, analyst,
               px_file.name if px_file else None, use_def, _digest(mkt_bytes), _digest(int_bytes), _digest(ch_bytes),
               (report.title, report.period, len(report.lines)) if report is not None else None, as_of, dyn_val,
               tuple((f, tuple(sorted(v.items()))) for f, v in sorted(poids_m.items())))
    c1, c2 = st.columns([1, 3])
    go = c1.button("Lancer l'analyse", type="primary", width="stretch")
    if go or (st.session_state.get("run_key") != run_key and st.session_state.get("auto", False)):
        if go:
            st.session_state["figs_used"] = (ticker, figures)
        used = st.session_state.get("figs_used")
        figs_used = used[1] if used and used[0] == ticker else None
        price_df = _prices(px_file.getvalue(), px_file.name, VER) if px_file is not None else None
        with st.status("Analyse en cours...", expanded=False) as status:
            a = run_analysis(wb, ticker, settings, market_base=mb, price_file=price_df, overrides=overrides,
                             user_notes=notes, major_event=major, bceao=b, use_claude=use_ai,
                             progress=lambda msg: status.update(label=msg), figures=figs_used, report=report, interim_data=idata,
                             charia_data=chdata, commun=commun)
            status.update(label="Analyse terminée", state="complete")
        st.session_state["analysis"] = a
        st.session_state["run_key"] = run_key
        st.session_state["auto"] = True
        st.session_state.pop("docs", None)
    a = st.session_state.get("analysis")
    if a is None or a.company.ticker != ticker:
        c2.info("Cliquez sur « Lancer l'analyse » pour produire la fiche de cette valeur.")
        st.stop()
    if st.session_state.get("run_key") != run_key:
        c2.warning("Paramètres modifiés : relancez l'analyse pour les prendre en compte.")

    c, v, fd, t, m, d, tx = a.company, a.valuation, a.fundamentals, a.technical, a.macro, a.decision, a.texts
    country = config.COUNTRIES.get(c.country, {}).get("nom", c.country)
    color = config.SIGNAL_COLORS.get(d.signal, config.NAVY)
    h1, h2 = st.columns([3, 1])
    basis = (f"comptes {c.kind.upper()} en {c.unit_label}" if c.level in ("complet", "partiel")
             else config.LEVELS[c.level][0])
    h1.markdown(f'<div class="fv-head"><div class="t">{clean_text(c.name)}</div>'
                f'<div class="s">{c.ticker} | {c.sector} | {country} | {basis}</div></div>', unsafe_allow_html=True)
    h2.markdown(f'<div style="text-align:center"><span class="fv-badge" style="background:{color}">{d.signal}'
                f'</span><div class="fv-small">Conviction {d.conviction.lower()} | note '
                f'{(fmt_num(d.composite) + "/100") if is_num(d.composite) else "n.d."}</div></div>', unsafe_allow_html=True)
    if getattr(a, "date_note", ""):
        st.caption(a.date_note)

    if wb is not None and c.level in ("chiffres_cles", "marche"):
        ign = [sh for sh, t, stt in getattr(wb, "sheet_report", []) if not stt.startswith("lue")]
        st.error(f"Aucune feuille du classeur « {ef_name} » n'est rattachée à {c.ticker} : l'analyse se fait sans "
                 f"ses états financiers détaillés. Vérifiez le nom de la feuille (ticker {c.ticker} conseillé)"
                 + (f" ; feuilles non lues : {', '.join(ign[:6])}." if ign else ".")
                 + " Détail dans « Lecture du classeur » (barre latérale).")
    if wb is None and c.level in ("chiffres_cles", "marche"):
        st.info("Aucun classeur d'états financiers n'est chargé dans cette session (les fichiers ne sont pas "
                "conservés après un redémarrage de l'application). Chargez-le dans la barre latérale puis relancez "
                "l'analyse : les états financiers détaillés de ce titre seront alors utilisés.")
    elif a.coverage is not None and c.level != "complet":
        miss = ", ".join(i.name.lower() for i in a.coverage.missing[:4])
        st.warning(f"**{config.LEVELS[c.level][0]}** | couverture des données {fmt_num(a.coverage.score, 0)}%. "
                   f"{config.LEVELS[c.level][1]} Conviction plafonnée."
                   + (f" À compléter : {miss}. Détail dans l'onglet « Données et méthode »." if miss else ""))
    elif a.coverage is not None:
        st.caption(f"Niveau 1, analyse complète | couverture des données {fmt_num(a.coverage.score, 0)}%")
    k = st.columns(6)
    k[0].metric("Cours (FCFA)", fmt_num(v.price), help=a.market.sources.get("cours"))
    k[1].metric("Juste valeur (FCFA)", fmt_num(d.target))
    k[2].metric("Potentiel", fmt_pct(d.upside, sign=True))
    k[3].metric("Rendement net", fmt_pct(v.div_yield))
    k[4].metric("PER", fmt_x(v.pe))
    k[5].metric("P/B", fmt_x(v.pb, 2))
    st.caption(f"Capitalisation {fmt_fcfa(a.market.market_cap)} | {fmt_num(a.market.shares)} titres | "
               f"flottant {fmt_pct(a.market.float_pct, 0)} | cours au "
               f"{a.market.price_date.strftime('%d/%m/%Y') if a.market.price_date else 'n.d.'} "
               f"({a.market.sources.get('cours', 'source n.d.')})")

    # Téléchargements ----------------------------------------------------------
    dl = st.columns(4)
    # Documents produits à la demande (au clic) puis gardés pour l'analyse affichée : l'affichage de la fiche
    # n'attend plus la fabrication des deux PDF, du PowerPoint et du classeur (environ 3 s par titre).
    docs = st.session_state.get("docs")
    if docs is None or docs.get("_analysis") is not a:
        docs = {"_analysis": a, "_lock": threading.Lock()}
        st.session_state["docs"] = docs
    builders = {"pdf": lambda: build_pdf(a), "pdf1": lambda: build_pdf(a, compact=True),
                "pptx": lambda: build_pptx(a), "xlsx": lambda: build_excel(a)}

    def _doc(kind: str, _docs=docs, _builders=builders):
        def make() -> bytes:
            with _docs["_lock"]:             # matplotlib (pyplot) n'est pas sûr entre fils d'exécution
                if kind not in _docs:
                    _docs[kind] = _builders[kind]()
                return _docs[kind]
        return make
    stamp = (a.as_of or date.today()).strftime("%Y%m%d")      # documents datés de l'arrêté, comme leur contenu
    dl[0].download_button("Fiche PDF complète", _doc("pdf"), f"Fiche_{c.ticker}_{stamp}.pdf",
                          "application/pdf", width="stretch", on_click="ignore", type="primary")
    dl[1].download_button("Fiche PDF 1 page", _doc("pdf1"), f"Fiche_{c.ticker}_{stamp}_synthese.pdf",
                          "application/pdf", width="stretch", on_click="ignore")
    dl[2].download_button("Rapport PowerPoint", _doc("pptx"), f"Rapport_{c.ticker}_{stamp}.pptx",
                          "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                          width="stretch", on_click="ignore")
    dl[3].download_button("Données (Excel)", _doc("xlsx"), f"Analyse_{c.ticker}_{stamp}.xlsx",
                          "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                          width="stretch", on_click="ignore")

    t1, t2, t3, t4, t5, t6 = st.tabs(["Synthèse", "Fondamentaux", "Valorisation", "Technique",
                                      "Macro et actualités", "Données et méthode"])
    with t1:
        l, r = st.columns([3, 2])
        with l:
            st.subheader("Thèse d'investissement" + (" (rédaction assistée)" if a.ai_used else ""))
            for p in tx.get("these", []):
                st.write(p)
            img = charts.price_chart(t, months=18, size=(7.4, 3.0))
            if img:
                st.image(img, width="stretch")
        with r:
            st.subheader("Notation par pilier")
            st.image(charts.pillars_chart(d.pillars, size=(4.2, 2.5)), width="stretch")
            st.subheader("Fondement du signal")
            for j in tx.get("justification", []):
                st.markdown(f"- {j}")
            for wn in d.warnings:
                st.markdown(f"- :orange[{wn}]")
        f1, f2 = st.columns(2)
        f1.subheader("Points forts")
        for s_ in tx.get("forces") or ["Aucun point saillant détecté."]:
            f1.markdown(f"- {s_}")
        f2.subheader("Points de vigilance")
        for s_ in tx.get("vigilances") or ["Aucun point saillant détecté."]:
            f2.markdown(f"- {s_}")
        ch_ = getattr(a, "charia", None)
        if ch_ is not None:
            st.subheader("Conformité Charia")
            st.write(tx.get("charia", ch_.label))
            if ch_.standards:
                st.dataframe(pd.DataFrame(rows_for_table(ch_), columns=["Standard", "Ratio", "Valeur", "Seuil", "Respecté"]),
                             hide_index=True, width="stretch")
                st.caption(f"Filtre préalable : revenus portant intérêt / CA <= 5%. Source : {ch_.source}.")
            for n_ in ch_.notes:
                st.caption(n_)

    with t2:
        dyn_ = a.dynamics
        if dyn_ is not None:
            from fiche_valeur.dynamics import keys_for
            lab_d = {k_: l_ for k_, l_, _ in keys_for(dyn_.is_bank)}
            st.subheader(f"Dynamique de l'exercice {dyn_.year} : {dyn_.label} face à l'an dernier")
            rows_d = []
            for key_, name_ in lab_d.items():
                r_ = {"Indicateur (Mds FCFA)": name_}
                for cp_ in dyn_.compares:
                    m_ = cp_.metrics.get(key_)
                    if m_:
                        r_[cp_.label] = fmt_num(m_[0] / 1e9, 1) if is_num(m_[0]) else "n.d."
                        r_[f"{cp_.period} {cp_.year - 1}"] = fmt_num(m_[1] / 1e9, 1) if is_num(m_[1]) else "n.d."
                        r_[f"Var. {cp_.period}"] = fmt_pct(m_[2], sign=True) if is_num(m_[2]) else "n.s."
                if len(r_) > 1:
                    rows_d.append(r_)
            if rows_d:
                st.dataframe(pd.DataFrame(rows_d), hide_index=True, width="stretch")
            if dyn_.ltm:
                ltm_rows = [{"12 mois glissants (Mds FCFA)": lab_d[k_], f"Exercice {dyn_.year - 1}": fmt_num(dyn_.ltm_base[k_] / 1e9, 1),
                             f"12 mois à {dyn_.label}": fmt_num(v_ / 1e9, 1),
                             "Écart": fmt_pct(v_ / dyn_.ltm_base[k_] - 1, sign=True) if dyn_.ltm_base[k_] > 0 and v_ > 0 else "n.s."}
                            for k_, v_ in dyn_.ltm.items() if k_ in lab_d]
                st.dataframe(pd.DataFrame(ltm_rows), hide_index=True, width="stretch")
            if dyn_.trend:
                st.caption(dyn_.trend)
            st.caption(f"Source : {dyn_.source}. Montants cumulés depuis le 1er janvier ; 12 mois glissants = exercice "
                       f"{dyn_.year - 1} + cumul {dyn_.year} - cumul {dyn_.year - 1}.")
        if c.level in ("chiffres_cles", "marche"):
            if c.level == "chiffres_cles":
                st.subheader("Chiffres clés")
                yrs = c.years[-5:]
                rows = {}
                for lab_, key_, div_ in ((("PNB" if c.is_bank else "Chiffre d'affaires") + " (Mds FCFA)", c.revenue_field, 1e9),
                                         ("Résultat net (Mds FCFA)", c.net_income_field, 1e9),
                                         ("Capitaux propres (Mds FCFA)", c.equity_field, 1e9),
                                         ("Total du bilan (Mds FCFA)", "total_actif", 1e9),
                                         ("BNPA (FCFA)", "bpa_pub", 1.0), ("Dividende net (FCFA)", "dps", 1.0)):
                    ser_ = c.fields.get(key_, {})
                    if any(is_num(ser_.get(y_)) for y_ in yrs):
                        rows[lab_] = [fmt_num(ser_[y_] / div_, 1) if is_num(ser_.get(y_)) else "n.d." for y_ in yrs]
                for key_, s_ in fd.ratios.items():
                    if key_ in ("marge_nette", "croissance_pnb", "croissance_ca", "croissance_rn", "roe") and key_ in RATIO_META:
                        rows[RATIO_META[key_][0]] = [fmt_pct(s_.get(y_)) if is_num(s_.get(y_)) else "n.d." for y_ in yrs]
                st.dataframe(pd.DataFrame(rows, index=[str(y_) for y_ in yrs]).T, width="stretch")
                st.caption(f"Source : {c.data_source}.")
            st.info("Soldes intermédiaires de gestion, ratios de structure et solidité financière non disponibles "
                    "à ce niveau. Chargez le classeur des états financiers pour les obtenir.")
            st.write(tx.get("activite", ""))
        else:
            st.subheader("Soldes intermédiaires de gestion (Mds FCFA)")
            sig = sig_table(c) / 1e9
            st.dataframe(sig.style.format(lambda x: fmt_num(x, 1) if is_num(x) else "n.d."), width="stretch")
            st.write(tx.get("activite", ""))
            img = charts.financials_chart(c, fd.ratios, size=(8, 2.6))
            if img:
                st.image(img, width="stretch")
            st.subheader("Ratios")
            years = c.years[-5:]
            rows = {}
            for key_, s_ in fd.ratios.items():
                if key_ in RATIO_META:
                    kind = RATIO_META[key_][1]
                    rows[RATIO_META[key_][0]] = [
                        (fmt_pct(s_.get(y_)) if kind == "pct" else fmt_num(s_.get(y_), 1)) for y_ in years]
            st.dataframe(pd.DataFrame(rows, index=[str(y_) for y_ in years]).T, width="stretch")
            a1_, a2_ = st.columns(2)
            sol = fd.solidity
            a1_.subheader(f"Score de solidité : {sol.score}/{sol.maximum}")
            a1_.dataframe(pd.DataFrame([(lab, "Validé" if ok else ("Non validé" if ok is False else "n.d."))
                                        for lab, ok in sol.tests], columns=["Test", "Résultat"]),
                          hide_index=True, width="stretch")
            if sol.altman is not None:
                a1_.caption(f"Z'' d'Altman : {fmt_num(sol.altman, 2)} (zone de {sol.altman_zone})")
            a2_.subheader("Pairs : " + fd.peer_label)
            img = charts.peers_chart(fd, c, v, size=(6, 2.6))
            if img:
                a2_.image(img, width="stretch")


    with t3:
        if getattr(v, "moteur_commun", False):
            (st.success if v.reglages_standards else st.info)(
                "Juste valeur alignée sur l'application SMF (moteur commun, réglages standards)." if v.reglages_standards
                else "Réglages non standards : la juste valeur peut différer de la valeur fondamentale de l'application SMF.")
        st.write(tx.get("valorisation", ""))
        if v.methods:
            tw = sum(m_.weight for m_ in v.methods)
            st.dataframe(pd.DataFrame([(m_.name, fmt_num(m_.value), fmt_pct(m_.weight / tw, 0), m_.detail)
                                       for m_ in v.methods], columns=["Méthode", "FCFA / action", "Poids", "Hypothèse"]),
                         hide_index=True, width="stretch")
        img = charts.valuation_chart(v, t, size=(8, 2.6))
        if img:
            st.image(img, width="stretch")
        for i_, n_ in enumerate(v.notes):
            (st.caption if (i_ == 0 and getattr(v, "moteur_commun", False)) else st.warning)(n_)
        st.caption(f"Coût des fonds propres {fmt_pct(v.cost_of_equity)} ; bêta {fmt_num(v.beta, 2)} "
                   f"({v.beta_source}) ; croissance perpétuelle {fmt_pct(v.g)}.")

    with t4:
        if t.available:
            st.write(tx.get("technique", ""))
            st.image(charts.price_chart(t, months=12, size=(8, 3.8), with_rsi=True), width="stretch")
            st.image(charts.macd_chart(t, size=(8, 1.8)), width="stretch")
            for s_, kind in t.signals:
                icon = {"pos": ":green[▲]", "neg": ":red[▼]"}.get(kind, ":gray[■]")
                st.markdown(f"{icon} {s_}")
        else:
            st.info("Historique de cours indisponible : chargez une base de marché, un historique, ou activez les "
                    "données en ligne.")

    with t5:
        st.subheader(f"{m.country_name}")
        st.write(tx.get("macro", ""))
        y0 = m.year
        md_rows = {lab: [fmt_num(m.data.get(key_, {}).get(y_), 1) for y_ in (y0 - 1, y0, y0 + 1)]
                   for key_, lab in (("croissance", "Croissance du PIB réel (%)"), ("inflation", "Inflation (%)"),
                                     ("dette_publique", "Dette publique / PIB (%)"),
                                     ("solde_budgetaire", "Solde budgétaire / PIB (%)"),
                                     ("solde_courant", "Solde courant / PIB (%)")) if m.data.get(key_)}
        if md_rows:
            st.dataframe(pd.DataFrame(md_rows, index=[str(y0 - 1), f"{y0}p", f"{y0 + 1}p"]).T, width="stretch")
        st.caption(m.source)
        for n_ in m.notes:
            st.caption(n_)
        st.subheader("Publications officielles de la société")
        if a.interim is not None and a.interim.lines:
            rp = a.interim
            st.markdown(f"**{rp.title or rp.period}**" + (f" (publiée le {rp.published:%d/%m/%Y})" if rp.published else "")
                        + (f" | [document]({rp.url})" if rp.url else ""))
            st.dataframe(pd.DataFrame([(ln.label, fmt_num(ln.current / 1e9, 1), fmt_num(ln.previous / 1e9, 1),
                                        fmt_pct(ln.variation, sign=True) if is_num(ln.variation) else "n.s.")
                                       for ln in rp.lines],
                                      columns=["Indicateur (Mds FCFA)", rp.period or "N", rp.period_prev or "N-1",
                                               "Variation"]), hide_index=True, width="stretch")
        else:
            pub_errs = [e_ for e_ in a.errors if e_.startswith(("richbourse.com", "Publication ", "sikafinance.com (communiqués", "sikafinance.com (document"))]
            if settings.en_ligne and pub_errs:
                st.caption("Aucune publication exploitée : " + " ; ".join(pub_errs[:3])
                           + ". Vous pouvez charger le PDF du dernier rapport d'activités dans l'onglet d'analyse.")
            elif settings.en_ligne:
                st.caption("Aucune publication exploitable trouvée sur richbourse.com pour ce titre sur les 18 derniers "
                           "mois. Vous pouvez charger le PDF du dernier rapport d'activités dans l'onglet d'analyse.")
            else:
                st.caption("Aucune publication exploitée : activez les données en ligne ou chargez le PDF du dernier "
                           "rapport d'activités dans l'onglet d'analyse.")
        if a.publications:
            yr_ = (a.as_of or date.today()).year
            rows_ = year_summary(a.publications, yr_)
            if rows_:
                kinds_ = pd.Series([r_[1] for r_ in rows_]).value_counts()
                st.markdown(f"**Publications officielles {yr_}** ({len(rows_)}) : "
                            + ", ".join(f"{k_.lower()} ({v_})" for k_, v_ in kinds_.items()) + ".")
            else:
                st.markdown(f"**Aucune publication officielle recensée en {yr_}** ; dernières publications :")
                rows_ = [(p_.published.strftime("%d/%m/%Y") if p_.published else "", category_of(p_.title),
                          p_.title, p_.pdf_url) for p_ in a.publications[:8]]
            st.dataframe(pd.DataFrame(rows_, columns=["Date", "Nature", "Publication", "Document"]),
                         hide_index=True, width="stretch",
                         column_config={"Document": st.column_config.LinkColumn("Document", display_text="Ouvrir")})
        st.subheader("Actualités")
        if a.news.source_note:
            st.caption(f"Source : {a.news.source_note}.")
        if a.news.items:
            st.dataframe(pd.DataFrame([(n_.published.strftime("%d/%m/%Y") if n_.published else "", n_.source,
                                        n_.title, n_.link) for n_ in a.news.items],
                                      columns=["Date", "Source", "Titre", "Lien"]),
                         hide_index=True, width="stretch",
                         column_config={"Lien": st.column_config.LinkColumn("Lien", display_text="Ouvrir")})
        st.write(tx.get("actualites", ""))

    with t6:
        st.subheader("Provenance des données")
        src = dict(a.market.sources)
        if c.level in ("complet", "partiel"):
            src["états financiers"] = (f"{ef_name}, feuille {c.sheet} ({c.unit_label})" if c.sheet
                                   else f"{c.data_source} ({c.unit_label})")
        else:
            src["chiffres clés"] = c.data_source
        st.table(pd.DataFrame(list(src.items()), columns=["Donnée", "Source"]))
        if a.coverage is not None:
            st.subheader(f"Couverture des données : {fmt_num(a.coverage.score, 0)}% ({a.coverage.label})")
            lab_ = {"ok": "Disponible", "partiel": "Partiel", "absent": "Absent"}
            st.dataframe(pd.DataFrame([(i.name, lab_[i.status], i.detail, i.impact, i.action if i.status != "ok" else "")
                                       for i in a.coverage.items],
                                      columns=["Donnée", "Statut", "Détail", "Effet sur l'analyse", "Pour compléter"]),
                         hide_index=True, width="stretch")
        if c.notes:
            st.subheader("Contrôles et remarques sur les données")
            for n_ in c.notes:
                st.markdown(f"- {n_}")
        if a.errors:
            st.subheader("Accès aux sources")
            for e_ in a.errors:
                st.markdown(f"- {e_}")
        if c.field_labels:
            with st.expander("Libellés reconnus dans la feuille"):
                st.table(pd.DataFrame([(k_, v_) for k_, v_ in c.field_labels.items()],
                                      columns=["Champ", "Libellé source"]))
        st.caption(config.DISCLAIMER)

