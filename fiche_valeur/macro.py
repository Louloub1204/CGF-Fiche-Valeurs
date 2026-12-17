"""Environnement macroéconomique et monétaire du pays de l'émetteur.

* Indicateurs pays : API publique DataMapper du FMI (World Economic Outlook),
  sans clé ; repli sur les valeurs embarquées dans ``config.MACRO_FALLBACK``.
* Politique monétaire : décisions du Comité de Politique Monétaire de la
  BCEAO (paramètres modifiables dans l'interface).
"""
from __future__ import annotations

from dataclasses import dataclass, field
import time
from datetime import date

import requests

from . import config
from .utils import clamp, describe_error, is_num, scale

IMF_API = "https://www.imf.org/external/datamapper/api/v1/{ind}/{iso3}"
IMF_HEADERS = {"User-Agent": "FicheValeurBRVM/1.1 (+https://cgf-fiche-valeurs.streamlit.app)",
               "Accept": "application/json"}
IMF_TIMEOUT = 12
IMF_RETRY_DELAY = 600      # secondes : après un échec, pas de nouvel appel avant ce délai
FALLBACK_DATE = "18/10/2026"

# Mémoire du processus : séries déjà lues (par pays) et dernier échec, pour ne pas refaire
# des appels voués à l'échec pour chaque valeur d'un traitement par lot.
_IMF_CACHE: dict[str, dict[str, dict[int, float]]] = {}
_IMF_LAST_FAILURE: dict[str, tuple[float, str]] = {}

LABELS = {"croissance": "croissance", "inflation": "inflation", "dette_publique": "dette publique",
          "solde_budgetaire": "solde budgétaire", "solde_courant": "solde courant"}

SECTOR_SENSITIVITY = {
    config.FIN: "Banques : sensibles à la croissance du crédit, au coût du risque et à la liquidité "
                "régionale ; un taux directeur stable à bas niveau soutient les volumes mais comprime "
                "les marges d'intermédiation. Exposition aux titres souverains UMOA à surveiller.",
    config.TEL: "Télécommunications : activité défensive, portée par la data et le mobile money ; "
                "risques réglementaires et fiscaux (taxes sectorielles, prix plafonds).",
    config.CDB: "Consommation de base et agro-industrie : demande résiliente ; marges exposées aux cours "
                "des matières premières (caoutchouc, huile de palme, sucre, cacao) et aux intrants.",
    config.CDI: "Consommation discrétionnaire : sensible au pouvoir d'achat, au crédit et au climat des "
                "affaires.",
    config.ENE: "Énergie (distribution de produits pétroliers) : marges encadrées par les structures de "
                "prix administrées ; sensibilité aux cours du pétrole et aux arriérés de compensation "
                "publique.",
    config.SPU: "Services publics : revenus régulés et récurrents, profil obligataire ; dépendance aux "
                "décisions tarifaires et aux créances sur l'État.",
    config.IND: "Industriels et transport : activité liée à l'investissement public, au commerce "
                "extérieur et à l'activité portuaire.",
}


@dataclass
class Macro:
    country: str
    country_name: str
    iso3: str
    data: dict[str, dict[int, float]] = field(default_factory=dict)
    source: str = ""
    year: int | None = None
    bceao: dict = field(default_factory=dict)
    score: float | None = None
    parts: list = field(default_factory=list)
    sector_note: str = ""
    notes: list[str] = field(default_factory=list)

    def value(self, key: str, year: int | None = None):
        s = self.data.get(key, {})
        if not s:
            return None, None
        if year is not None and year in s:
            return s[year], year
        ys = [y for y in s if y <= (year or date.today().year)]
        y = max(ys) if ys else max(s)
        return s[y], y


def _fetch_indicator(session: requests.Session, ind: str, iso3: str) -> dict[int, float]:
    """Une série FMI ; une seconde tentative après une courte pause si le serveur répond en erreur."""
    last: Exception | None = None
    for attempt in range(2):
        try:
            r = session.get(IMF_API.format(ind=ind, iso3=iso3), timeout=IMF_TIMEOUT, headers=IMF_HEADERS)
            r.raise_for_status()
            vals = r.json().get("values", {}).get(ind, {}).get(iso3, {})
            return {int(y): float(v) for y, v in vals.items() if is_num(v) and 2015 <= int(y) <= 2031}
        except (requests.ConnectionError, requests.Timeout):
            raise                          # réseau indisponible : inutile d'insister
        except Exception as exc:           # HTTPError, réponse non JSON...
            last = exc
            if attempt == 0:
                time.sleep(1.0)
    raise last  # type: ignore[misc]


def fetch_imf(iso3: str, errors: list[str] | None = None) -> dict[str, dict[int, float]]:
    """Indicateurs WEO du pays. Renvoie ce qui a pu être lu et signale les échecs dans ``errors``."""
    if iso3 in _IMF_CACHE:
        return {k: dict(v) for k, v in _IMF_CACHE[iso3].items()}
    fail = _IMF_LAST_FAILURE.get("*")
    if fail and time.monotonic() - fail[0] < IMF_RETRY_DELAY:
        if errors is not None:
            errors.append(f"FMI : {fail[1]} (échec récent, nouvel essai dans quelques minutes) - "
                          f"valeurs embarquées utilisées (consultées le {FALLBACK_DATE}).")
        return {}
    out: dict[str, dict[int, float]] = {}
    failed: list[str] = []
    with requests.Session() as session:
        for ind, key in config.IMF_INDICATORS.items():
            try:
                series = _fetch_indicator(session, ind, iso3)
                if series:
                    out[key] = series
            except Exception as exc:
                failed.append(f"{ind} : {describe_error(exc)}")
                if not out:          # le premier appel échoue : API inaccessible, on s'arrête là
                    break
    if failed and errors is not None:
        errors.append(f"FMI {' ; '.join(failed)} - valeurs embarquées utilisées pour les indicateurs "
                      f"manquants (consultées le {FALLBACK_DATE}).")
    if out:
        _IMF_CACHE[iso3] = out
        _IMF_LAST_FAILURE.pop("*", None)
    elif failed:
        _IMF_LAST_FAILURE["*"] = (time.monotonic(), failed[0].split(" : ", 1)[-1])
    return {k: dict(v) for k, v in out.items()}


def analyse_macro(country: str, sector: str, online: bool = True, bceao: dict | None = None,
                  errors: list[str] | None = None, as_of: date | None = None) -> Macro:
    """``as_of`` : date d'arrêté de la fiche ; l'année de référence des indicateurs est celle de l'arrêté."""
    info = config.COUNTRIES.get(country, config.COUNTRIES["CI"])
    m = Macro(country=country, country_name=info["nom"], iso3=info["iso3"],
              bceao=dict(bceao or config.BCEAO), sector_note=SECTOR_SENSITIVITY.get(sector, ""))
    data = fetch_imf(m.iso3, errors) if online else {}
    fb = config.MACRO_FALLBACK.get(m.iso3, {})
    filled = [k for k, v in fb.items() if k not in data and v]
    m.data = dict(data)
    for k in filled:
        m.data[k] = dict(fb[k])
    if data and not filled:
        m.source = "FMI, World Economic Outlook (API DataMapper)"
    elif data:
        m.source = (f"FMI, World Economic Outlook (API DataMapper ; "
                    f"{', '.join(LABELS.get(k, k) for k in filled)} : valeurs embarquées, "
                    f"consultées le {FALLBACK_DATE})")
    else:
        m.source = f"FMI, World Economic Outlook (valeurs embarquées, consultées le {FALLBACK_DATE})"
        if online:
            m.notes.append(f"API du FMI inaccessible : croissance et inflation reprises des projections "
                           f"WEO embarquées (consultées le {FALLBACK_DATE}) ; dette et soldes publics non "
                           f"disponibles, score macro calculé sur les autres critères.")
    year = (as_of or date.today()).year
    m.year = year
    if data:
        # Années absentes de la réponse FMI (projections non publiées pour le pays) : complétées par les
        # valeurs embarquées quand elles existent, sinon signalées.
        gap_filled = []
        for k, ser in fb.items():
            if k in data:
                for y_, v_ in ser.items():
                    if y_ not in m.data[k]:
                        m.data[k][y_] = v_
                        gap_filled.append(y_)
        missing = [y_ for y_ in (year, year + 1) if y_ not in data.get("croissance", {})]
        if missing:
            yrs = " et ".join(str(y_) for y_ in missing)
            done = sorted(set(gap_filled) & set(missing))
            m.notes.append(
                f"Le FMI ne publie pas de projection {yrs} pour {m.country_name} dans la base WEO actuelle"
                + (f" ; valeurs embarquées utilisées pour {', '.join(map(str, done))}" if done else
                   " ; dernière donnée publiée retenue pour le score macro") + ".")
    g, gy = m.value("croissance", year)
    inf, iy = m.value("inflation", year)
    debt, dy = m.value("dette_publique", year)
    fb_, fy = m.value("solde_budgetaire", year)
    ca_, cy = m.value("solde_courant", year)
    if gy is not None and gy < year:
        m.notes.append(f"Dernière donnée de croissance disponible pour {m.country_name} : {gy}.")
    rate = m.bceao.get("taux_directeur")
    inf_s = clamp(100 - abs(inf - 2.0) * 20) if is_num(inf) else None
    m.parts = [
        ("Croissance du PIB réel", scale(g, 2.0, 8.0), 30),
        ("Inflation (proximité de la cible 1-3%)", inf_s, 15),
        ("Dette publique / PIB", scale(debt, 40.0, 90.0, reverse=True), 20),
        ("Solde budgétaire / PIB", scale(fb_, -7.0, 0.0), 10),
        ("Solde courant / PIB", scale(ca_, -10.0, 0.0), 10),
        ("Orientation monétaire (taux directeur)", scale(rate, 5.0, 2.0), 15),
    ]
    num = sum(s * w for _, s, w in m.parts if is_num(s))
    den = sum(w for _, s, w in m.parts if is_num(s))
    m.score = clamp(num / den) if den else None
    return m
