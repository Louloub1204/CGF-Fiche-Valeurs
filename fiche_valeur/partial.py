"""Titres à données incomplètes : chiffres clés, saisie manuelle et mesure de la couverture.

Trois niveaux d'analyse sont gérés :

* niveau 1 : états financiers détaillés du classeur ;
* niveau 2 : chiffres clés (chiffre d'affaires, résultat net, BNPA, dividendes, éventuellement
  capitaux propres et total du bilan), lus sur sikafinance ou saisis dans l'application ;
* niveau 3 : données de marché seules (cours, volumes, dividendes).

Chaque niveau fait tourner les mêmes moteurs d'analyse ; ce qui manque est neutralisé et signalé,
et la conviction du signal est plafonnée en conséquence.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

import pandas as pd

from . import config
from .parser import CompanyData, normalise_sector
from .utils import describe_error, is_num, norm_label, to_float

SIKA_SOCIETE = "https://www.sikafinance.com/marches/societe/{sym}"


# ---------------------------------------------------------------------------
# Chiffres clés
# ---------------------------------------------------------------------------
@dataclass
class KeyFigures:
    """Chiffres clés annuels, en FCFA (montants) et FCFA par action (BNPA, dividende)."""
    revenue: dict[int, float] = field(default_factory=dict)
    net_income: dict[int, float] = field(default_factory=dict)
    equity: dict[int, float] = field(default_factory=dict)
    total_assets: dict[int, float] = field(default_factory=dict)
    eps: dict[int, float] = field(default_factory=dict)
    dps: dict[int, float] = field(default_factory=dict)
    per: dict[int, float] = field(default_factory=dict)
    operating_income: dict[int, float] = field(default_factory=dict)
    cash_flow: dict[int, float] = field(default_factory=dict)
    shares: float | None = None
    float_pct: float | None = None
    shareholders: list[tuple[str, float]] = field(default_factory=list)
    source: str = ""

    @property
    def years(self) -> list[int]:
        ys = set(self.revenue) | set(self.net_income) | set(self.equity) | set(self.total_assets)
        return sorted(ys)

    def has_data(self) -> bool:
        return bool(self.revenue or self.net_income)


MANUAL_COLUMNS = {
    "ca": "Chiffre d'affaires ou PNB (millions FCFA)",
    "rn": "Résultat net part du groupe (millions FCFA)",
    "cp": "Capitaux propres (millions FCFA)",
    "ta": "Total du bilan (millions FCFA)",
    "bpa": "BNPA (FCFA par action)",
    "dps": "Dividende net par action (FCFA)",
}


def empty_manual_table(last_year: int | None = None, n: int = 5) -> pd.DataFrame:
    last = last_year or (pd.Timestamp.today().year - 1)
    df = pd.DataFrame({"Exercice": list(range(last - n + 1, last + 1))})
    for col in MANUAL_COLUMNS.values():
        df[col] = pd.Series([None] * n, dtype="float64")
    return df


def figures_from_table(df: pd.DataFrame | None) -> KeyFigures | None:
    """Tableau saisi dans l'application (montants en millions de FCFA) -> KeyFigures."""
    if df is None or df.empty:
        return None
    kf = KeyFigures(source="Saisie manuelle")
    cols = {k: v for k, v in MANUAL_COLUMNS.items() if v in df.columns}
    for _, row in df.iterrows():
        y = row.get("Exercice")
        if not is_num(y):
            continue
        y = int(y)
        for key, col in cols.items():
            v = row.get(col)
            if not is_num(v):
                continue
            v = float(v)
            if key in ("ca", "rn", "cp", "ta"):
                v *= 1e6
            target = {"ca": kf.revenue, "rn": kf.net_income, "cp": kf.equity, "ta": kf.total_assets,
                      "bpa": kf.eps, "dps": kf.dps}[key]
            target[y] = v
    return kf if (kf.has_data() or kf.dps) else None


# ---------------------------------------------------------------------------
# Lecture de la fiche société de sikafinance
# ---------------------------------------------------------------------------
_ROWS = {
    "revenue": ("chiffre d affaires", "produit net bancaire", "pnb", "produits d exploitation bancaire"),
    "net_income": ("resultat net",),
    "eps": ("bnpa", "bpa", "benefice net par action"),
    "per": ("per",),
    "dps": ("dividende",),
}


def _row_key(label: str) -> str | None:
    n = norm_label(label)
    if n.startswith("croissance"):
        return None
    for key, starts in _ROWS.items():
        if any(n == s.upper() or n.startswith(s.upper() + " ") for s in starts):
            return key
    return None


def parse_sika_societe(html: str) -> KeyFigures | None:
    """Fiche société sikafinance -> chiffres clés (tableau années en colonnes, nombre de titres, flottant)."""
    from bs4 import BeautifulSoup
    soup = BeautifulSoup(html, "html.parser")
    text = soup.get_text(" ", strip=True)
    n_text = norm_label(text[:4000]) if text else ""
    mult = 1e9 if "MILLIARDS DE FCFA" in n_text else 1e6
    kf = KeyFigures(source="sikafinance.com (fiche société)")
    for tb in soup.find_all("table"):
        rows = [[c.get_text(" ", strip=True) for c in tr.find_all(["td", "th"])] for tr in tb.find_all("tr")]
        rows = [r for r in rows if r]
        head = next((r for r in rows if sum(1 for c in r if re.fullmatch(r"20\d\d", c.strip())) >= 2), None)
        if head is None:
            continue
        idx = {i: int(c) for i, c in enumerate(head) if re.fullmatch(r"20\d\d", c.strip())}
        for r in rows:
            if r is head or not r:
                continue
            key = _row_key(r[0])
            if key is None:
                continue
            for i, y in idx.items():
                if i >= len(r):
                    continue
                v = to_float(r[i])
                if not is_num(v):
                    continue
                if key == "revenue":
                    kf.revenue[y] = v * mult
                elif key == "net_income":
                    kf.net_income[y] = v * mult
                elif key == "eps":
                    kf.eps[y] = v
                elif key == "per":
                    kf.per[y] = v
                elif key == "dps":
                    kf.dps[y] = v
    m = re.search(r"Nombre de titres\s*:?\s*([\d\s  .,]+)", text, re.I)
    if m:
        v = to_float(m.group(1).strip())
        if is_num(v) and v > 1000:
            kf.shares = float(v)
    m = re.search(r"Flottant\s*:?\s*([\d.,]+)\s*%", text, re.I)
    if m:
        v = to_float(m.group(1))
        if is_num(v) and 0 < v <= 100:
            kf.float_pct = v / 100.0
    for tb in soup.find_all("table"):
        tb.decompose()
    free_text = soup.get_text(" ; ", strip=True)
    for name, pct in re.findall(r"([A-ZÉÈÀ][A-ZÉÈÀ0-9 '&.()\-]{2,40}?)\s*:?\s*(\d{1,3}(?:[.,]\d+)?)\s*%", free_text):
        v = to_float(pct)
        if is_num(v) and 0 < v <= 100 and norm_label(name) not in {"FLOTTANT", "CROISSANCE", "PER"}:
            kf.shareholders.append((name.strip(), v / 100.0))
    kf.shareholders = kf.shareholders[:6]
    return kf if (kf.has_data() or kf.dps) else None


def fetch_sika_societe(ticker: str, country: str | None = None, errors: list[str] | None = None) -> KeyFigures | None:
    from .market import TIMEOUT, _cached, _session, sika_symbol

    def run():
        try:
            r = _session().get(SIKA_SOCIETE.format(sym=sika_symbol(ticker, country)), timeout=TIMEOUT)
            r.raise_for_status()
        except Exception as exc:
            if errors is not None:
                errors.append(f"sikafinance fiche société {ticker} : {describe_error(exc)}"[:200])
            return None
        kf = parse_sika_societe(r.text)
        if kf is None and errors is not None:
            errors.append(f"sikafinance fiche société {ticker} : aucun chiffre clé reconnu.")
        return kf
    return _cached(f"sikasoc:{ticker}", run)


def figures_from_market_base(mb, ticker: str) -> KeyFigures | None:
    """Chiffres clés de la feuille « Tableau de bord » de la base SMF (montants en FCFA)."""
    if mb is None or ticker not in getattr(mb, "fundamentals", {}):
        return None
    f = mb.fundamentals[ticker]
    kf = KeyFigures(source="Base de données SMF (Tableau de bord)")
    kf.revenue = dict(f.get("pnb") or f.get("ca") or {})
    kf.net_income = dict(f.get("rn", {}))
    kf.equity = dict(f.get("capitaux_propres", {}))
    kf.total_assets = dict(f.get("total_actif", {}))
    kf.operating_income = dict(f.get("re", {}))
    kf.cash_flow = dict(f.get("flux_tresorerie", {}))
    if ticker in mb.shares_total:
        kf.shares = mb.shares_total[ticker]
        if ticker in mb.shares_float and kf.shares:
            kf.float_pct = mb.shares_float[ticker] / kf.shares
    return kf if kf.has_data() else None


def merge_figures(primary: KeyFigures | None, secondary: KeyFigures | None) -> KeyFigures | None:
    """Complète ``primary`` (prioritaire) par les années ou postes absents de ``secondary``."""
    if primary is None:
        return secondary
    if secondary is None:
        return primary
    for attr in ("revenue", "net_income", "equity", "total_assets", "eps", "dps", "per", "operating_income",
                 "cash_flow"):
        a, b = getattr(primary, attr), getattr(secondary, attr)
        for y, v in b.items():
            a.setdefault(y, v)
    primary.shares = primary.shares or secondary.shares
    primary.float_pct = primary.float_pct or secondary.float_pct
    if secondary.source and secondary.source not in primary.source:
        primary.source = f"{primary.source}, complété par {secondary.source}"
    return primary


def fill_company_gaps(c: CompanyData, kf: KeyFigures | None) -> list[int]:
    """Comble les exercices manquants des postes clés d'une société du classeur (jamais d'écrasement)."""
    if kf is None:
        return []
    mapping = [(c.revenue_field, kf.revenue), (c.net_income_field, kf.net_income),
               (c.equity_field, kf.equity), ("total_actif", kf.total_assets)]
    if not c.is_bank:
        mapping.append(("re", kf.operating_income))
    added: set[int] = set()
    for fname, series in mapping:
        if not series:
            continue
        target = c.fields.setdefault(fname, {})
        for y, v in series.items():
            in_range = not c.years or y > max(c.years) or min(c.years) <= y <= max(c.years)
            if not is_num(target.get(y)) and is_num(v) and in_range:
                target[y] = float(v)
                c.estimated.add((fname, y))
                added.add(y)
    if added:
        c.years = sorted(set(c.years) | added)
        c.notes.append("Postes clés complétés par " + kf.source + " pour l'exercice "
                       + ", ".join(str(y) for y in sorted(added)) + " (absent du classeur).")
    return sorted(added)


# ---------------------------------------------------------------------------
# Construction d'une société à partir de chiffres clés
# ---------------------------------------------------------------------------
def kind_for(ticker: str, sector: str) -> str:
    if sector == config.FIN and ticker not in config.IFRS_TICKERS:
        return "banque"
    return "ifrs" if ticker in config.IFRS_TICKERS else "syscohada"


def build_company(ticker: str, kf: KeyFigures | None, level: str | None = None) -> CompanyData:
    ref = config.TICKERS.get(ticker, {})
    sector = normalise_sector(None, ticker)
    kind = kind_for(ticker, sector)
    fields: dict[str, dict[int, float]] = {}
    notes: list[str] = []
    years: list[int] = []
    if kf is not None:
        rev_key = "pnb" if kind == "banque" else "ca"
        if kf.revenue:
            fields[rev_key] = dict(kf.revenue)
        if kf.net_income:
            fields["rn"] = dict(kf.net_income)
        if kf.equity:
            fields["capitaux_propres"] = dict(kf.equity)
        if kf.total_assets:
            fields["total_actif"] = dict(kf.total_assets)
        if kf.operating_income and kind != "banque":
            fields["re"] = dict(kf.operating_income)
        if kf.cash_flow:
            fields["flux_tresorerie"] = dict(kf.cash_flow)
        if kf.eps:
            fields["bpa_pub"] = dict(kf.eps)
        if kf.dps:
            fields["dps"] = dict(kf.dps)
        if kf.shares and kf.years:
            fields["nb_actions"] = {max(kf.years): kf.shares}
        elif kf.shares:
            fields["nb_actions"] = {pd.Timestamp.today().year - 1: kf.shares}
        years = kf.years
    if level is None:
        level = "chiffres_cles" if years else "marche"
    if level == "chiffres_cles":
        notes.append("Analyse sur chiffres clés : pas d'états financiers détaillés (bilan, soldes intermédiaires "
                     "de gestion). Les ratios de structure et la solidité financière ne sont pas évalués.")
        if kf is not None and not kf.equity:
            notes.append("Capitaux propres non renseignés : ROE et P/B non calculés.")
    else:
        notes.append("Analyse sur données de marché seules : aucun état financier disponible. Signal indicatif, "
                     "conviction plafonnée.")
    return CompanyData(
        ticker=ticker, name=ref.get("nom", ticker), sheet="", kind=kind, consolidated=False, sector=sector,
        country=ref.get("pays", "CI"), currency="XOF", unit_label="millions FCFA", multiplier=1e6,
        years=years, lines=[], fields=fields, field_labels={}, notes=notes, level=level,
        data_source=(kf.source if kf is not None and kf.source else "Données de marché"),
    )


# ---------------------------------------------------------------------------
# Couverture des données
# ---------------------------------------------------------------------------
@dataclass
class CoverageItem:
    name: str
    status: str            # "ok" | "partiel" | "absent"
    detail: str
    impact: str            # effet de l'absence sur l'analyse
    action: str            # comment compléter


@dataclass
class Coverage:
    level: str
    items: list[CoverageItem]
    score: float           # 0-100

    @property
    def label(self) -> str:
        return config.LEVELS[self.level][0]

    @property
    def missing(self) -> list[CoverageItem]:
        return [i for i in self.items if i.status != "ok"]


def _n_years(c: CompanyData, name: str) -> int:
    return sum(1 for v in c.fields.get(name, {}).values() if is_num(v))


def assess(c: CompanyData, md, fd, interim=None, dyn=None) -> Coverage:
    """Mesure la couverture des données et fixe le niveau d'analyse."""
    rev = c.revenue_field
    n_rev, n_rn = _n_years(c, rev), _n_years(c, c.net_income_field)
    n_cp, n_ta = _n_years(c, c.equity_field), _n_years(c, "total_actif")
    items: list[CoverageItem] = []

    def add(name, status, detail, impact, action):
        items.append(CoverageItem(name, status, detail, impact, action))

    if c.level in ("complet", "partiel"):
        full = min(n_rev, n_rn, n_cp, n_ta) >= 3
        add("États financiers", "ok" if full else "partiel",
            f"{len(c.years)} exercices ({n_rev} de revenus, {n_rn} de résultat, {n_cp} de fonds propres, "
            f"{n_ta} de total bilan)",
            "Ratios, solidité et croissance calculés sur moins d'exercices.",
            "Compléter la feuille du titre dans le classeur (au moins trois exercices, bilan inclus).")
        if not full:
            c.level = "partiel"
        sig_n = sum(1 for k in ("va", "ebe", "re", "rao", "marge_interets", "rbe") if c.fields.get(k))
        add("Soldes intermédiaires de gestion", "ok" if sig_n >= 3 else ("partiel" if sig_n else "absent"),
            f"{sig_n} soldes reconnus", "Tableau des SIG incomplet.",
            "Ajouter les lignes valeur ajoutée, EBE, résultat d'exploitation (ou marge d'intérêts, RBE).")
    elif c.level == "chiffres_cles":
        add("Chiffres clés (CA, résultat net)", "ok" if min(n_rev, n_rn) >= 3 else "partiel",
            f"{n_rev} exercices de revenus, {n_rn} de résultat net ({c.data_source})",
            "Croissance et PER sur une période plus courte.",
            "Charger l'onglet du titre dans le classeur ou compléter le tableau de saisie.")
        if n_cp >= 2:
            add("Total du bilan", "ok" if n_ta >= 2 else "absent", f"{n_cp} exercices de fonds propres, {n_ta} de total bilan",
                "Autonomie financière, ROA et score de solidité non évalués.",
                "Saisir le total du bilan ou charger la feuille du titre dans le classeur des états financiers.")
        else:
            add("Bilan (capitaux propres, total actif)", "absent", f"{n_cp} exercices de fonds propres, {n_ta} de total bilan",
                "ROE, P/B, P/B justifié, autonomie financière et solidité non évalués.",
                "Saisir capitaux propres et total du bilan (états financiers publiés sur brvm.org).")
        n_re = _n_years(c, "re")
        add("Soldes intermédiaires de gestion", "partiel" if n_re else "absent",
            "chiffre d'affaires, résultat d'exploitation et résultat net seulement" if n_re else "Non disponibles",
            "Pas de valeur ajoutée, d'EBE ni de détail des charges.",
            "Charger la feuille du titre dans le classeur des états financiers.")
    else:
        add("États financiers", "absent", "Aucun chiffre financier disponible",
            "Qualité et croissance non évaluées ; vue fondamentale neutre par construction.",
            "Saisir les chiffres clés dans le panneau latéral ou charger le classeur.")

    # Marché -----------------------------------------------------------------
    h = md.history
    n_h = 0 if h is None else len(h)
    add("Historique de cours", "ok" if n_h >= 250 else ("partiel" if n_h >= 60 else "absent"),
        f"{n_h} séances" + (f", du {h.index.min():%d/%m/%Y} au {h.index.max():%d/%m/%Y}" if n_h else ""),
        "Analyse technique, bêta et liquidité neutralisés ou moins fiables." if n_h < 250 else "",
        "Activer les données en ligne, charger la base de marché ou un fichier d'historique.")
    add("Cours actuel", "ok" if is_num(md.price) else "absent",
        f"{md.sources.get('cours', 'n.d.')}", "Aucune valorisation ni potentiel sans cours.",
        "Saisir le cours dans le panneau latéral.")
    add("Nombre de titres", "ok" if is_num(md.shares) else "absent", md.sources.get("nombre de titres", "n.d."),
        "Capitalisation, BPA, PER et P/B non calculables.", "Saisir le nombre de titres (brvm.org, fiche société).")
    nd = len([d for d in md.dividends if is_num(d.montant_net) and d.montant_net > 0])
    add("Dividendes", "ok" if nd >= 3 else ("partiel" if nd else "absent"), f"{nd} exercice(s)",
        "Rendement et actualisation des dividendes moins fiables." if nd < 3 else "",
        "Charger l'onglet Dividendes de la base de marché ou saisir le dernier dividende net.")
    n_peers = (fd.medians or {}).get("n", 0) if fd is not None else 0
    add("Sociétés comparables", "ok" if n_peers >= 3 else ("partiel" if n_peers >= 2 else "absent"),
        f"{n_peers} comparable(s) dans le classeur",
        "Multiples sectoriels remplacés par des valeurs de référence par défaut." if n_peers < 2 else "",
        "Charger le classeur complet des états financiers pour disposer de pairs.")
    ok_idx = md.index_history is not None and len(md.index_history) >= 100
    add("Indice BRVM Composite", "ok" if ok_idx else "absent",
        md.sources.get("indice", "n.d."), "Bêta par défaut, force relative non calculée." if not ok_idx else "",
        "Activer les données en ligne ou ajouter la colonne BRVMC dans la feuille Cours.")
    if dyn is not None:
        has_cmp = any(is_num(m[2]) for cp in dyn.compares for m in cp.metrics.values())
        add("Publication de l'exercice en cours", "ok" if has_cmp else "partiel",
            f"{', '.join(cp.label for cp in dyn.compares)} ; 12 mois glissants "
            f"{'calculés' if dyn.ltm else 'non calculés (exercice précédent absent des comptes annuels)'}",
            "" if has_cmp else "Comparatif de l'an dernier absent : pas de croissance calculée.",
            "Renseigner la même période de l'exercice précédent dans le fichier des publications intermédiaires.")
    elif interim is not None and interim.lines:
        add("Publication de l'exercice en cours", "ok", f"{interim.period} ({len(interim.lines)} indicateurs)", "", "")
    else:
        add("Publication de l'exercice en cours", "absent", "Aucune publication intermédiaire exploitée",
            "Pas de lecture de la dynamique de l'exercice en cours.",
            "Charger le fichier des publications intermédiaires (T1, S1, T3), activer les données en ligne ou "
            "charger le PDF du dernier rapport d'activités.")
    weights = {"ok": 1.0, "partiel": 0.5, "absent": 0.0}
    core = {"États financiers": 3, "Chiffres clés (CA, résultat net)": 2, "Bilan (capitaux propres, total actif)": 1,
            "Soldes intermédiaires de gestion": 1, "Historique de cours": 2, "Cours actuel": 2,
            "Nombre de titres": 1.5, "Dividendes": 1, "Sociétés comparables": 1, "Indice BRVM Composite": 0.5,
            "Total du bilan": 0.5,
            "Publication de l'exercice en cours": 0.5}
    num = sum(weights[i.status] * core.get(i.name, 1) for i in items)
    den = sum(core.get(i.name, 1) for i in items)
    return Coverage(level=c.level, items=items, score=100 * num / den if den else 0.0)


def smf_peer_rows(mb, wb, prices: dict | None, shares: dict | None) -> list:
    """Comparables issus du Tableau de bord de la base SMF (titres absents du classeur)."""
    from .fundamentals import PeerRow
    if mb is None or not getattr(mb, "fundamentals", None):
        return []
    prices, shares = prices or {}, shares or {}
    in_wb = set(wb.companies) if wb is not None else set()
    rows = []
    for t, f in mb.fundamentals.items():
        if t in in_wb or t not in config.TICKERS:
            continue
        sector = normalise_sector(None, t)
        kind = kind_for(t, sector)
        rev = f.get("pnb") or f.get("ca") or {}
        rn, cp = f.get("rn", {}), f.get("capitaux_propres", {})
        ys = [y for y in rn if is_num(rn[y])]
        if not ys:
            continue
        y = max(ys)
        eq_avg = [cp[k] for k in (y, y - 1) if is_num(cp.get(k))]
        eq_avg = sum(eq_avg) / len(eq_avg) if eq_avg else None
        divs = [d for d in mb.dividends.get(t, []) if is_num(d.montant_net)]
        last_div = sorted(divs, key=lambda d: d.exercice or 0)[-1].montant_net if divs else None
        rows.append(PeerRow(
            ticker=t, name=config.TICKERS[t]["nom"], sector=sector, kind=kind, year=y,
            revenue=rev.get(y), net_income=rn.get(y), equity=cp.get(y),
            roe=(rn[y] / eq_avg) if eq_avg and eq_avg > 0 else None,
            net_margin=(rn[y] / rev[y]) if is_num(rev.get(y)) and rev[y] else None,
            growth_rev=(rev[y] / rev[y - 1] - 1) if is_num(rev.get(y)) and is_num(rev.get(y - 1)) and rev[y - 1] else None,
            ebitda=None, net_debt=None, price=prices.get(t), shares=shares.get(t) or mb.shares_total.get(t),
            dps=last_div))
    return rows
