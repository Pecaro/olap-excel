"""Analyse OLAP d'un fichier Excel dans le navigateur, par glisser-déposer.

Installation : pip install .        (ou : pip install flask polars numpy python-calamine xlsxwriter)
Lancement    : olap-excel           (ou : python app_olap.py)
"""
import argparse
import io
import re
import threading
import uuid
import webbrowser
from collections import OrderedDict
from datetime import date, datetime, time, timedelta
from itertools import compress

import numpy as np
import polars as pl
import xlsxwriter
from flask import Flask, Response, jsonify, request, send_file
from python_calamine import CalamineWorkbook

VIDE = "(vide)"
TOTAL = "Total"
MAX_COLONNES = 200
MAX_LIGNES = 1000   # lignes affichées dans la grille (l'export contient tout)
MAX_CELLULES = 20_000_000
MAX_DETAIL = 500
MAX_VALEURS = 500   # valeurs listées dans un filtre (la recherche porte sur toutes)

AGREGATIONS = {
    "Somme": lambda c: pl.when(c.count() > 0).then(c.sum()),  # vide, et non 0, sans valeur
    "Moyenne": lambda c: c.mean(),
    "Médiane": lambda c: c.median(),
    "Minimum": lambda c: c.min(),
    "Maximum": lambda c: c.max(),
    "Nombre de valeurs": lambda c: c.count(),
    "Nombre distinct": lambda c: c.drop_nulls().n_unique(),
}
# Textes et erreurs Excel considérés comme une absence de valeur
ABSENTS = {"", "#N/A", "#N/A N/A", "#NA", "-1.#IND", "-1.#QNAN", "-NaN", "-nan", "1.#IND",
           "1.#QNAN", "<NA>", "N/A", "NA", "NULL", "NaN", "None", "n/a", "nan", "null",
           "#DIV/0!", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"}
COMPTAGES = ["Nombre distinct", "Nombre de valeurs"]
ADDITIVES = {"Somme", "Nombre de valeurs"}  # les % ont un sens
AFFICHAGES = ["Valeurs", "% du total général", "% de la ligne", "% de la colonne"]


class Erreur(ValueError):
    """Erreur à montrer telle quelle à l'utilisateur."""


# ---------------------------------------------------------------- moteur OLAP

def libelle(v) -> str:
    """Texte affiché pour une valeur dans les dimensions."""
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d" if v.time() == time.min else "%Y-%m-%d %H:%M:%S")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip() or VIDE


def normaliser(v):
    """Ramène une cellule à : None, bool, float, datetime ou str."""
    if isinstance(v, str):
        return None if v in ABSENTS else v
    if v is None or isinstance(v, (bool, datetime)):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, date):
        return datetime.combine(v, time.min)
    return str(v)  # heure ou durée seule


def lire_classeur(contenu: bytes, feuille, entete: int):
    """Lit une feuille cellule par cellule ; renvoie (feuilles, feuille lue, noms, colonnes).

    pl.read_excel n'est pas utilisé : il impose un seul type par colonne, donc il
    confondrait par exemple VRAI et 1.
    """
    with CalamineWorkbook.from_filelike(io.BytesIO(contenu)) as classeur:
        feuilles = classeur.sheet_names
        feuille = feuille or feuilles[0]
        lignes = classeur.get_sheet_by_name(feuille).to_python(skip_empty_area=False)
    lignes = lignes[entete - 1:]
    if not lignes:
        return feuilles, feuille, [], []
    noms = [normaliser(v) for v in lignes[0]]
    noms = [f"Colonne {i}" if v is None else libelle(v) for i, v in enumerate(noms, 1)]
    return feuilles, feuille, noms, [list(map(normaliser, c)) for c in zip(*lignes[1:])]


def nettoyer(noms, colonnes):
    """Retire lignes et colonnes entièrement vides ; rend les noms uniques."""
    garder = [any(v is not None for v in ligne) for ligne in zip(*colonnes)]
    sortie = {}
    for nom, colonne in zip(noms, colonnes):
        if all(v is None for v in colonne):
            continue
        base = nom = nom.strip()
        i = 2
        while nom in sortie:
            nom, i = f"{base} ({i})", i + 1
        sortie[nom] = colonne if all(garder) else list(compress(colonne, garder))
    return sortie


class Champ:
    """Un champ utilisable dans les zones : colonne du fichier ou niveau de date.

    codes : position de chaque ligne dans `categories` (libellés ordonnés).
    ids   : une valeur par contenu distinct, null si la cellule est vide.
    """

    def __init__(self, nom, valeurs: list, calcule=False):
        genres = {type(v) for v in valeurs} - {type(None)}
        self.nom, self.calcule = nom, calcule
        self.date = genres == {datetime} and not calcule
        self.numerique = genres == {float}
        self.melange = valeurs if len(genres) > 1 else None
        if len(genres) == 1:
            type_pl = {float: pl.Float64, str: pl.String, bool: pl.Boolean,
                       datetime: pl.Datetime("us")}[genres.pop()]
            self.ids = pl.Series(valeurs, dtype=type_pl)
            uniques = self.ids.drop_nulls().unique().sort()
            valeurs_uniques = uniques.to_list()
        else:
            # Types mélangés : en Python True == 1, donc le type fait partie de la clé
            numeros = {}
            self.ids = pl.Series([None if v is None else numeros.setdefault((type(v), v), len(numeros))
                                  for v in valeurs], dtype=pl.UInt32)
            valeurs_uniques = [v for _, v in numeros]
            uniques = pl.Series(range(len(numeros)), dtype=pl.UInt32)

        libelles = [libelle(v) for v in valeurs_uniques]
        ordre = libelles if uniques.dtype != pl.UInt32 else sorted(libelles)
        self.categories = [t for t in dict.fromkeys(ordre) if t != VIDE]
        position = {t: i for i, t in enumerate(self.categories)}
        code_vide = position[VIDE] = len(self.categories)
        correspondance = pl.DataFrame({
            "id": uniques, "code": pl.Series([position[t] for t in libelles], dtype=pl.UInt32)})
        self.codes = (pl.DataFrame({"id": self.ids}).with_row_index("n")
                      .join(correspondance, on="id", how="left").sort("n")["code"]
                      .fill_null(code_vide))
        if (self.codes == code_vide).any():
            self.categories.append(VIDE)
        self.entier = self.numerique and bool((self.ids.drop_nulls() % 1 == 0).all())
        self.mesure = self.numerique and not RESSEMBLE_A_UN_CODE.search(nom)

    def extraire(self, lignes: list) -> list:
        """Contenu d'origine des lignes demandées."""
        if self.melange is not None:
            return [self.melange[i] for i in lignes]
        return self.ids.gather(lignes).to_list()

    @property
    def aggs(self):
        return list(AGREGATIONS) if self.numerique else COMPTAGES


RESSEMBLE_A_UN_CODE = re.compile(
    r"(?i)(^|[\W_])(id|code|num|n°|année|annee|year|mois|month)($|[\W_])")
NIVEAUX = {
    "année": lambda d: f"{d.year:04}",
    "trimestre": lambda d: f"{d.year:04}-T{(d.month + 2) // 3}",
    "mois": lambda d: f"{d.year:04}-{d.month:02}",
}


class Jeu:
    """Un tableau chargé en mémoire, prêt à être analysé."""

    def __init__(self, noms, colonnes):
        colonnes = nettoyer(noms, colonnes)
        if not colonnes:
            raise Erreur("Cette feuille ne contient aucune donnée.")
        self.champs = {}
        for nom, valeurs in colonnes.items():
            champ = Champ(nom, valeurs)
            if champ.date:
                for niveau, f in NIVEAUX.items():
                    calcul = [None if v is None else f(v) for v in valeurs]
                    self.ajouter(Champ(f"{nom} · {niveau}", calcul, calcule=True))
            self.ajouter(champ)
        self.nb = len(valeurs)
        # Pour chaque champ : « c: » son code de dimension, « v: » sa valeur
        self.table = pl.DataFrame({
            **{f"c:{n}": c.codes for n, c in self.champs.items()},
            **{f"v:{n}": c.ids for n, c in self.champs.items()}})
        self.sources = [c for c in self.champs.values() if not c.calcule]

    def ajouter(self, champ):
        nom, i = champ.nom, 2
        while champ.nom in self.champs:
            champ.nom, i = f"{nom} ({i})", i + 1
        self.champs[champ.nom] = champ

    def plan_initial(self):
        champs = self.champs.values()
        libres = [c for c in champs if not (c.mesure or c.date or c.calcule)]
        lignes = next(([c.nom] for c in libres if 2 <= len(c.categories) <= 50),
                      [c.nom for c in libres[:1]])
        mesure = next((c.nom for c in champs if c.mesure), None)
        valeur = ({"champ": mesure, "agg": "Somme"} if mesure
                  else {"champ": self.sources[0].nom, "agg": "Nombre de valeurs"})
        return {"lignes": lignes, "colonnes": [], "valeurs": [valeur], "filtres": []}

    def masque(self, filtres) -> pl.Series:
        """Vrai pour chaque ligne source retenue par les filtres."""
        garder = np.ones(self.nb, dtype=bool)
        for f in filtres:
            champ = self.champs.get(f["champ"])
            if champ is None:
                continue
            choix = set(f.get("valeurs", []))
            admis = np.array([(t in choix) != bool(f.get("sauf")) for t in champ.categories])
            garder &= admis[champ.codes.to_numpy()]
            if champ.date:
                jours = champ.ids.dt.date()
                try:
                    if f.get("de"):
                        garder &= (jours >= date.fromisoformat(f["de"])).fill_null(False).to_numpy()
                    if f.get("a"):
                        garder &= (jours <= date.fromisoformat(f["a"])).fill_null(False).to_numpy()
                except ValueError as e:
                    raise Erreur("Date de filtre invalide.") from e
        return pl.Series(garder)


def valider(jeu, plan):
    """Ne garde que des champs et agrégations connus, sans doublon."""
    lignes = [c for c in dict.fromkeys(plan.get("lignes", [])) if c in jeu.champs]
    colonnes = [c for c in dict.fromkeys(plan.get("colonnes", []))
                if c in jeu.champs and c not in lignes]
    valeurs = []
    for v in plan.get("valeurs", []):
        v = {"champ": v["champ"], "agg": v["agg"]}
        if (v["champ"] in jeu.champs and v["agg"] in jeu.champs[v["champ"]].aggs
                and v not in valeurs):
            valeurs.append(v)
    return lignes, colonnes, valeurs


def assembler(jeu, table, lignes, colonnes, valeurs, affichage):
    """Tableau croisé : (chemins des lignes, chemins des colonnes, nombres, ligne de total).

    Les totaux sont toujours recalculés depuis les lignes sources, jamais depuis des
    sous-totaux : c'est indispensable pour la moyenne, la médiane et le nombre distinct.
    """
    axes_l, axes_c = [f"c:{c}" for c in lignes], [f"c:{c}" for c in colonnes]
    mesures = [AGREGATIONS[v["agg"]](pl.col(f"v:{v['champ']}")).cast(pl.Float64).alias(f"m{i}")
               for i, v in enumerate(valeurs)]
    noms = [f"m{i}" for i in range(len(valeurs))]

    def grouper(axes):
        if not axes:
            return table.lazy().select(mesures)
        return table.lazy().group_by(axes).agg(mesures).sort(axes)

    par_ligne, par_colonne, general, cases = pl.collect_all(
        [grouper(axes_l), grouper(axes_c), grouper([]), grouper(axes_l + axes_c)])
    nl, nc, nv = len(par_ligne), len(par_colonne) if colonnes else 0, len(valeurs)
    if nl * (nc + 1) * nv > MAX_CELLULES:
        raise Erreur("Croisement trop volumineux : ajoutez un filtre ou retirez un champ.")

    m = np.full((nl, nc + 1, nv), np.nan)
    m[:, nc] = total_l = par_ligne.select(noms).to_numpy()
    general = general.to_numpy()[0]
    bas = np.full((nc + 1, nv), np.nan)
    bas[nc] = general
    if colonnes:
        bas[:nc] = par_colonne.select(noms).to_numpy()
        rang_l = np.zeros(len(cases), dtype=int)
        if lignes:
            # Les cases sont triées par ligne : une nouvelle ligne commence à chaque changement
            rang_l = cases.select(pl.struct(axes_l).rle_id())[:, 0].to_numpy()
        rang_c = (cases.select(axes_c).with_row_index("n")
                  .join(par_colonne.select(axes_c).with_row_index("r"), on=axes_c)
                  .sort("n")["r"].to_numpy())
        m[rang_l, rang_c] = cases.select(noms).to_numpy()

    with np.errstate(divide="ignore", invalid="ignore"):
        if affichage == "% du total général":
            m, bas = m / general * 100, bas / general * 100
        elif affichage == "% de la ligne":
            m, bas = m / total_l[:, None] * 100, bas / general * 100
        elif affichage == "% de la colonne":
            m, bas = m / bas * 100, bas / bas * 100
    # Division par un total nul : cellule vide plutôt que l'infini
    m[~np.isfinite(m)] = np.nan
    bas[~np.isfinite(bas)] = np.nan

    def chemins(groupes, champs):
        textes = [[jeu.champs[c].categories[i] for i in groupes[f"c:{c}"]] for c in champs]
        return list(zip(*textes))
    return (chemins(par_ligne, lignes) if lignes else [(TOTAL,)], chemins(par_colonne, colonnes),
            m.reshape(nl, -1), bas.reshape(-1))


def donnees_exemple():
    """Ventes fictives : (noms, colonnes)."""
    rng = np.random.default_rng(42)
    n = 3000
    pays = {"France": ["Paris", "Lyon", "Nice"], "Allemagne": ["Berlin", "Munich"],
            "Espagne": ["Madrid", "Séville"]}
    familles = {"Boissons": ["Café", "Thé", "Jus"], "Repas": ["Salade", "Plat chaud"],
                "Desserts": ["Fruit", "Gâteau"]}
    p = rng.choice(list(pays), n, p=[.5, .3, .2]).tolist()
    f = rng.choice(list(familles), n).tolist()
    quantite = rng.integers(1, 50, n)
    ca = np.round(quantite * rng.uniform(2, 12, n), 2)
    colonnes = {
        "Date": [datetime(2025, 1, 1) + timedelta(days=j) for j in rng.integers(0, 730, n).tolist()],
        "Pays": p, "Ville": [str(rng.choice(pays[x])) for x in p],
        "Famille": f, "Produit": [str(rng.choice(familles[x])) for x in f],
        "Quantité": quantite.astype(float).tolist(), "Chiffre d'affaires": ca.tolist(),
        "Coût": np.round(ca * rng.uniform(.5, 1.1, n), 2).tolist()}
    return list(colonnes), list(colonnes.values())


def grille(jeu, demande, limite=MAX_LIGNES):
    """Construit la grille imbriquée : en-têtes fusionnés, sous-totaux, replis, tri."""
    lignes, colonnes, valeurs = valider(jeu, demande["plan"])
    if not valeurs:
        raise Erreur("Glissez au moins un champ dans la zone Valeurs.")
    # Seules les colonnes utiles à l'analyse sont filtrées puis agrégées
    utiles = {f"c:{c}": None for c in lignes + colonnes} | {f"v:{v['champ']}": None for v in valeurs}
    table = jeu.table.select(list(utiles)).filter(jeu.masque(demande["plan"].get("filtres", [])))
    if table.is_empty():
        raise Erreur("Aucune ligne ne correspond aux filtres.")
    pct_possible = all(v["agg"] in ADDITIVES for v in valeurs)
    affichage = demande.get("affichage")
    if affichage not in AFFICHAGES or not pct_possible:
        affichage = "Valeurs"

    n, m, nv = len(lignes), len(colonnes), len(valeurs)
    noms = [f"{v['agg']} · {v['champ']}" for v in valeurs]
    if colonnes:
        nb = table.select(pl.struct([f"c:{c}" for c in colonnes]).n_unique()).item()
        if nb > MAX_COLONNES:
            raise Erreur(f"{nb} colonnes à afficher (maximum {MAX_COLONNES}). "
                         "Filtrez ou placez cette dimension en lignes.")
    index, groupes, corps, bas = assembler(jeu, table, lignes, colonnes, valeurs, affichage)

    # --- Colonnes : une « feuille » par colonne de nombres
    groupes = [("v",) + g for g in groupes]
    groupes.append(("t", TOTAL) if m else ("t",))
    feuilles = []
    for g in groupes:
        for v, nom in zip(valeurs, noms):
            entier = v["agg"] in COMPTAGES or (
                v["agg"] == "Somme" and jeu.champs[v["champ"]].entier)
            feuilles.append({
                "cle": list(g) + [nom], "chemin": list(g[1:]) if g[0] == "v" else [],
                "total": bool(m) and g[0] == "t", "mesure": nom,
                "decimales": 1 if affichage != "Valeurs" else 0 if entier else 2})

    niveaux = []
    for j in range(m):
        niveau, i = [], 0
        while i < len(groupes):
            g, k = groupes[i], i + 1
            if g[0] == "t":
                if j == 0:
                    niveau.append({"t": TOTAL, "larg": nv, "haut": m, "chemin": [], "total": True,
                                   "feuille": i * nv if nv == 1 else None})
            else:
                while k < len(groupes) and groupes[k][:j + 2] == g[:j + 2]:
                    k += 1
                niveau.append({"t": g[j + 1], "larg": (k - i) * nv, "haut": 1,
                               "chemin": list(g[1:j + 2]), "total": False,
                               "feuille": i * nv if nv == 1 and j == m - 1 else None})
            i = k
        niveaux.append(niveau)
    if nv > 1 or not m:
        niveaux.append([{"t": f["mesure"], "larg": 1, "haut": 1, "chemin": f["chemin"],
                         "total": f["total"], "feuille": i} for i, f in enumerate(feuilles)])

    # --- Lignes : tri au sein de chaque groupe, puis sous-totaux et replis
    tri = demande.get("tri") or {}
    col_tri = next((i for i, f in enumerate(feuilles) if f["cle"] == tri.get("cle")), None)
    replis = {tuple(r) for r in demande.get("replis", []) if 0 < len(r) < n}
    sous_totaux = bool(demande.get("sousTotaux")) and n > 1
    niveaux_l = {}  # préfixe -> valeurs, recalculées depuis les lignes sources
    if n > 1 and (sous_totaux or replis or col_tri is not None):
        for k in range(1, n):
            idx, _, c, _ = assembler(jeu, table, lignes[:k], colonnes, valeurs, affichage)
            niveaux_l.update(zip(idx, c))
    ordre = list(range(len(index)))
    if col_tri is not None and n:
        rang = {}
        for i, p in enumerate(index):
            for k in range(1, n + 1):
                rang.setdefault(p[:k], i)
        signe = -1 if tri.get("desc", True) else 1

        def cle_tri(i):
            cle = []
            for k in range(1, n + 1):
                x = (corps[i] if k == n else niveaux_l[index[i][:k]])[col_tri]
                vide = bool(np.isnan(x))
                # 12 chiffres significatifs : les erreurs d'arrondi ne départagent pas des ex æquo
                cle.append((vide, 0 if vide else signe * float(f"{x:.12g}"), rang[index[i][:k]]))
            return cle
        ordre.sort(key=cle_tri)

    sorties, vus = [], set()
    for pos, i in enumerate(ordre):
        p = index[i]
        repli = next((p[:k] for k in range(1, n) if p[:k] in replis), None)
        if repli:
            if repli not in vus:
                vus.add(repli)
                sorties.append(("repli", repli, niveaux_l[repli]))
        else:
            sorties.append(("ligne", p, corps[i]))
        if sous_totaux:
            suivant = index[ordre[pos + 1]] if pos + 1 < len(ordre) else ()
            for k in range(n - 1, 0, -1):
                if suivant[:k] != p[:k] and not (repli and k >= len(repli)):
                    sorties.append(("sous", p[:k], niveaux_l[p[:k]]))
    nb = len(sorties)
    if limite:
        sorties = sorties[:limite]

    rangees, precedent = [], ()
    for r, (genre, p, vals) in enumerate(sorties):
        cellules = []
        for j in range(len(p)):
            if p[:j + 1] == precedent[:j + 1]:
                continue  # libellé déjà affiché plus haut
            haut = 1
            while r + haut < len(sorties) and sorties[r + haut][1][:j + 1] == p[:j + 1]:
                haut += 1
            replie = genre == "repli" and j == len(p) - 1
            cellules.append({"t": p[j], "haut": haut, "larg": n - j if replie else 1,
                             "col": j, "chemin": list(p[:j + 1]) if n else [],
                             "groupe": j < n - 1, "replie": replie})
        if genre == "sous":
            cellules.append({"t": f"{TOTAL} {p[-1]}", "haut": 1, "larg": n - len(p),
                             "col": len(p), "chemin": list(p), "groupe": False, "replie": False})
        rangees.append({"genre": genre, "chemin": list(p) if n else [], "cellules": cellules,
                        "v": [None if np.isnan(x) else float(x) for x in vals]})
        precedent = p
    return {
        "lignes": lignes, "colonnes": colonnes, "valeurs": noms, "niveaux": niveaux,
        "feuilles": feuilles, "rangees": rangees,
        "total": [None if np.isnan(x) else float(x) for x in bas] if n else None,
        "affichage": affichage, "pctPossible": pct_possible, "nbRangees": nb,
        "nbSources": len(table), "nbTotal": jeu.nb,
        "temporel": n == 1 and lignes[0].endswith(("· année", "· trimestre", "· mois"))}


def detail(jeu, demande):
    """Numéros des lignes sources derrière une cellule ou un en-tête."""
    lignes, colonnes, _ = valider(jeu, demande["plan"])
    masque = jeu.masque(demande["plan"].get("filtres", []))
    for champ, val in [*zip(lignes, demande.get("cheminL", [])),
                       *zip(colonnes, demande.get("cheminC", []))]:
        champ = jeu.champs[champ]
        if val not in champ.categories:
            return []
        masque &= champ.codes == champ.categories.index(val)
    return masque.arg_true().to_list()


def exporter(jeu, demande):
    """Classeur Excel : grille imbriquée (cellules fusionnées), sources et contexte."""
    g = grille(jeu, demande, limite=None)
    retenues = detail(jeu, {"plan": demande["plan"]})
    sortie = io.BytesIO()
    with xlsxwriter.Workbook(sortie, {"strings_to_formulas": False, "strings_to_urls": False}) as cl:
        f = cl.add_worksheet("Tableau croisé")
        entete = cl.add_format({"bold": True, "border": 1, "bg_color": "#E8EEF7",
                                "align": "center", "valign": "vcenter"})
        libelle = cl.add_format({"border": 1, "valign": "top"})
        formats = {}

        def nombre(decimales, gras):
            if (decimales, gras) not in formats:
                motif = "#,##0" + ("." + "0" * decimales if decimales else "")
                if g["affichage"] != "Valeurs":
                    motif += '" %"'
                formats[decimales, gras] = cl.add_format(
                    {"num_format": motif, "bold": gras, "border": 1})
            return formats[decimales, gras]

        def ecrire(r, c, haut, larg, texte, fmt):
            if haut > 1 or larg > 1:
                f.merge_range(r, c, r + haut - 1, c + larg - 1, "", fmt)
            f.write_string(r, c, texte, fmt)

        n, h = max(len(g["lignes"]), 1), len(g["niveaux"])
        for j, nom in enumerate(g["lignes"] or [""]):
            ecrire(0, j, h, 1, nom, entete)
        occupe = set()
        for r, niveau in enumerate(g["niveaux"]):
            c = n
            for x in niveau:
                while (r, c) in occupe:
                    c += 1
                ecrire(r, c, x["haut"], x["larg"], x["t"], entete)
                occupe |= {(r + a, c + b) for a in range(x["haut"]) for b in range(x["larg"])}
                c += x["larg"]
        rangees = g["rangees"] + ([{"genre": "total", "v": g["total"], "cellules": [
            {"t": TOTAL, "col": 0, "haut": 1, "larg": n}]}] if g["total"] else [])
        for r, rangee in enumerate(rangees, h):
            for x in rangee["cellules"]:
                ecrire(r, x["col"], x["haut"], x["larg"], x["t"], libelle)
            gras = rangee["genre"] in ("sous", "total")
            for c, (v, fe) in enumerate(zip(rangee["v"], g["feuilles"]), n):
                fmt = nombre(fe["decimales"], gras)
                f.write_blank(r, c, None, fmt) if v is None else f.write_number(r, c, v, fmt)
        f.set_column(0, n + len(g["feuilles"]) - 1, 18)
        f.freeze_panes(h, n)

        gras = cl.add_format({"bold": True})
        jour = cl.add_format({"num_format": "dd/mm/yyyy"})
        instant = cl.add_format({"num_format": "dd/mm/yyyy hh:mm:ss"})
        f = cl.add_worksheet("Lignes sources")
        for c, champ in enumerate(jeu.sources):
            f.write_string(0, c, champ.nom, gras)
            for r, v in enumerate(champ.extraire(retenues), 1):
                if isinstance(v, datetime):
                    f.write_datetime(r, c, v, jour if v.time() == time.min else instant)
                elif v is not None:
                    f.write(r, c, v)
        f.set_column(0, len(jeu.sources) - 1, 16)
        f.freeze_panes(1, 0)

        contexte = [("Valeurs", ", ".join(g["valeurs"])), ("Affichage", g["affichage"])]
        for x in demande["plan"].get("filtres", []):
            texte = ("tout sauf : " if x.get("sauf") else "") + ", ".join(x.get("valeurs", []))
            if x.get("sauf") and not x.get("valeurs"):
                texte = "toutes les valeurs"
            if x.get("de") or x.get("a"):
                texte += f" ; du {x.get('de') or '…'} au {x.get('a') or '…'}"
            contexte.append((f"Filtre : {x['champ']}", texte[:32000]))
        f = cl.add_worksheet("Contexte")
        for r, (element, valeur) in enumerate([("Élément", "Valeur"), *contexte]):
            f.write_string(r, 0, element, None if r else gras)
            f.write_string(r, 1, valeur, None if r else gras)
        f.set_column(0, 0, 28)
        f.set_column(1, 1, 60)
    sortie.seek(0)
    return sortie


# ---------------------------------------------------------------- serveur web

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024
fichiers, jeux = OrderedDict(), OrderedDict()
verrou = threading.Lock()


def garder(cache, cle, valeur, maximum=4):
    with verrou:
        cache[cle] = valeur
        while len(cache) > maximum:
            cache.popitem(last=False)


@app.before_request
def local_seulement():
    """Refuse les requêtes venant d'un autre site ouvert dans le navigateur."""
    hote = request.host.rsplit(":", 1)[0]
    origine = request.headers.get("Origin")
    if hote not in ("127.0.0.1", "localhost") or (origine and origine != f"http://{request.host}"):
        return jsonify(erreur="Accès refusé."), 403


@app.errorhandler(Erreur)
def erreur_utilisateur(e):
    return jsonify(erreur=str(e)), 400


@app.errorhandler(413)
def trop_gros(_):
    return jsonify(erreur="Fichier trop volumineux (200 Mo maximum)."), 413


def jeu_demande(demande):
    jeu = jeux.get(demande.get("jeu"))
    if jeu is None:
        raise Erreur("Ces données ne sont plus en mémoire : rechargez le fichier.")
    return jeu


@app.get("/")
def accueil():
    return Response(PAGE, mimetype="text/html")


@app.post("/api/charger")
def api_charger():
    cle = request.form.get("fichier") or None
    if "contenu" in request.files:
        cle = uuid.uuid4().hex
        garder(fichiers, cle, request.files["contenu"].read())
    if cle is None:
        feuilles, feuille, noms, colonnes = [], None, *donnees_exemple()
    else:
        if cle not in fichiers:
            raise Erreur("Ce fichier n'est plus en mémoire : rechargez-le.")
        try:
            entete = max(int(request.form.get("entete") or 1), 1)
            feuilles, feuille, noms, colonnes = lire_classeur(
                fichiers[cle], request.form.get("feuille"), entete)
        except Exception as e:
            raise Erreur(f"Lecture impossible : {e}") from e
    jeu, ident = Jeu(noms, colonnes), uuid.uuid4().hex
    garder(jeux, ident, jeu)
    champs = [{"nom": c.nom, "mesure": c.mesure, "date": c.date, "aggs": c.aggs}
              for c in jeu.champs.values()]
    return jsonify(jeu=ident, fichier=cle, feuilles=feuilles, feuille=feuille,
                   champs=champs, plan=jeu.plan_initial())


@app.post("/api/grille")
def api_grille():
    demande = request.get_json()
    return jsonify(grille(jeu_demande(demande), demande))


@app.post("/api/valeurs")
def api_valeurs():
    demande = request.get_json()
    jeu = jeu_demande(demande)
    if demande["champ"] not in jeu.champs:
        raise Erreur("Champ inconnu.")
    toutes = jeu.champs[demande["champ"]].categories
    q = demande.get("q", "").lower()
    trouvees = [v for v in toutes if q in v.lower()]
    return jsonify(valeurs=trouvees[:MAX_VALEURS], nb=len(trouvees))


@app.post("/api/detail")
def api_detail():
    demande = request.get_json()
    jeu = jeu_demande(demande)
    retenues = detail(jeu, demande)

    def texte(v):
        if isinstance(v, datetime) and v.time() == time.min:
            return v.strftime("%d/%m/%Y")
        return "" if v is None else v if isinstance(v, str) else libelle(v)
    colonnes = [map(texte, c.extraire(retenues[:MAX_DETAIL])) for c in jeu.sources]
    return jsonify(colonnes=[c.nom for c in jeu.sources], lignes=list(zip(*colonnes)),
                   nb=len(retenues))


@app.post("/api/export")
def api_export():
    demande = request.get_json()
    return send_file(exporter(jeu_demande(demande), demande), as_attachment=True,
                     download_name="analyse_olap.xlsx")


PAGE = r"""<!DOCTYPE html>
<html lang="fr"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Analyse OLAP</title><link rel="icon" href="data:,">
<style>
:root{color-scheme:light dark;--fond:#fff;--fond2:#f4f6f9;--texte:#1d2430;--doux:#5b6574;
 --trait:#d5dae2;--dim:#257de0;--dimf:#e3effc;--mes:#008a17;--mesf:#def1e1;--survol:#eef3fa;
 --s0:#257de0;--s1:#f47230;--s2:#00b894;--s3:#f2a600;--s4:#ee7fac;--s5:#008a17;--s6:#6a4ce2;--s7:#ec4647}
@media(prefers-color-scheme:dark){:root{--fond:#191919;--fond2:#242629;--texte:#efefef;--doux:#a3a9b3;
 --trait:#3c4046;--dim:#338ced;--dimf:#1c3049;--mes:#0aac23;--mesf:#17351c;--survol:#2a3038;
 --s0:#338ced;--s1:#e76624;--s2:#00a888;--s3:#d28e05;--s4:#e24d8b;--s5:#0aac23;--s6:#9887ef;--s7:#eb6263}}
*{box-sizing:border-box}
body{margin:0;height:100vh;display:flex;flex-direction:column;background:var(--fond);color:var(--texte);
 font:14px/1.35 "Segoe UI",system-ui,sans-serif}
button,select,input{font:inherit;color:inherit}
button,select,input[type=search],input[type=number],input[type=date]{background:var(--fond);
 border:1px solid var(--trait);border-radius:5px;padding:5px 9px}
button{cursor:pointer}button:hover:not(:disabled){background:var(--survol)}button:disabled{opacity:.45;cursor:default}
:focus-visible{outline:2px solid var(--dim);outline-offset:1px}
[hidden]{display:none!important}
header{display:flex;flex-wrap:wrap;gap:10px;align-items:center;padding:9px 14px;
 border-bottom:1px solid var(--trait);background:var(--fond2)}
header h1{font-size:16px;margin:0 8px 0 0}header .fin{margin-left:auto;display:flex;gap:8px}
#nom{color:var(--doux);max-width:260px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
#entete{width:60px}
main{flex:1;display:grid;grid-template-columns:220px minmax(0,1fr);min-height:0}
#champs{border-right:1px solid var(--trait);padding:10px;overflow:auto}
#champs input{width:100%}#champs h2{font-size:13px;margin:14px 0 6px}
#champs .puce{display:flex;margin-bottom:4px}
#droite{display:flex;flex-direction:column;min-width:0;min-height:0;padding:10px 14px;gap:9px}
#zones{display:grid;grid-template-columns:1fr 1fr;gap:7px}
.zone{display:grid;grid-template-columns:78px 1fr;border:1px solid var(--trait);border-radius:6px;min-height:40px;overflow:hidden}
.zone>b{display:flex;align-items:center;padding:0 9px;background:var(--fond2);font-size:13px}
.depot{display:flex;flex-wrap:wrap;gap:5px;align-items:center;padding:5px 8px}
.vide{color:var(--doux)}
.zone.cible{border-color:var(--dim);box-shadow:0 0 0 1px var(--dim)}
.puce{display:inline-flex;align-items:center;gap:5px;padding:3px 8px;border:1px solid var(--dim);
 background:var(--dimf);border-radius:5px;cursor:grab;user-select:none;font-weight:400}
.puce.mes{border-color:var(--mes);background:var(--mesf)}
.puce.avant{box-shadow:-4px 0 0 var(--dim)}
.puce button,.puce select{border:0;background:none;padding:0 2px}
.puce option{background:var(--fond);color:var(--texte)}
.barre{display:flex;flex-wrap:wrap;gap:10px;align-items:center}
.barre [role=tab][aria-selected=true]{background:var(--dimf);border-color:var(--dim)}
#info{color:var(--doux);margin-left:auto}
#message{padding:10px 12px;border:1px solid var(--trait);border-left:4px solid var(--s1);border-radius:5px}
.vue{flex:1;min-height:0;overflow:auto;border:1px solid var(--trait);border-radius:6px}
.vue.attente{opacity:.55}
table{border-collapse:separate;border-spacing:0;font-variant-numeric:tabular-nums}
th,td{border-right:1px solid var(--trait);border-bottom:1px solid var(--trait);padding:4px 9px;white-space:nowrap}
thead{position:sticky;top:0;z-index:3}
thead th{background:var(--fond2);font-weight:600;text-align:center}
thead th.axe{text-align:left;vertical-align:bottom;position:sticky;z-index:4}
thead th.champsc{text-align:left}
tbody th{background:var(--fond);font-weight:400;text-align:left;vertical-align:top;position:sticky;z-index:1}
tbody th>span{position:sticky;top:var(--haut,60px)}
td{text-align:right;cursor:pointer}td:hover{background:var(--survol)}
.sous th.st,.sous td,.repli td{font-weight:600}.sous th.st,.sous td{background:var(--fond2)}
.col-t{font-weight:600}
tr.total th,tr.total td{position:sticky;bottom:0;background:var(--fond2);font-weight:700;border-top:2px solid var(--doux);z-index:2}
tr.total th{z-index:3}
.lib{border:0;background:none;padding:0 2px;font-weight:inherit;text-align:left}
.pli{border:1px solid var(--trait);padding:0;width:17px;height:17px;line-height:14px;margin-right:5px;border-radius:3px}
.tri{border:0;background:none;padding:0 3px;color:var(--doux)}.tri.actif{color:var(--dim)}
.pop{position:fixed;z-index:20;background:var(--fond);border:1px solid var(--trait);border-radius:7px;
 box-shadow:0 8px 28px #0004;padding:10px;width:270px;max-height:400px;display:flex;flex-direction:column;gap:7px}
.pop h3{margin:0;font-size:14px}.pop .liste{overflow:auto;min-height:60px;border:1px solid var(--trait);border-radius:5px;padding:5px}
.pop label{display:flex;gap:7px;padding:2px 0;align-items:center}
.pop .rang{display:flex;gap:7px}.pop .rang>*{flex:1;min-width:0}
#graphe{padding:12px}#graphe text{fill:var(--doux);font-size:12px}#graphe .g{stroke:var(--trait)}
.leg{display:flex;flex-wrap:wrap;gap:6px 14px;margin:8px 0}.leg i{display:inline-block;width:11px;height:11px;border-radius:2px;margin-right:5px}
#detail td{text-align:left;cursor:default}#detail p{margin:9px}
@media(max-width:900px){#zones{grid-template-columns:1fr}main{grid-template-columns:160px minmax(0,1fr)}}
</style></head><body>
<header><h1>Analyse OLAP</h1>
 <button id="ouvrir">Ouvrir un fichier Excel</button><input type="file" id="fichier" accept=".xlsx,.xlsm" hidden>
 <span id="nom">Ventes fictives (exemple)</span>
 <label id="lf" hidden>Feuille <select id="feuille"></select></label>
 <label id="le" hidden>Ligne des en-têtes <input type="number" id="entete" min="1" value="1"></label>
 <div class="fin"><button id="annuler" disabled>↶ Annuler</button><button id="reinit">Réinitialiser</button>
 <button id="exporter">Exporter vers Excel</button></div></header>
<main><aside id="champs"></aside><section id="droite">
 <div id="zones"></div>
 <div class="barre"><span role="tablist">
  <button role="tab" data-vue="tableau">Tableau</button> <button role="tab" data-vue="graphe">Graphique</button>
  <button role="tab" data-vue="detail">Lignes sources</button></span>
  <select id="affichage" aria-label="Affichage"><option>Valeurs</option><option>% du total général</option><option>% de la ligne</option><option>% de la colonne</option></select>
  <label><input type="checkbox" id="sous"> Sous-totaux</label>
  <button id="permuter">⇄ Permuter lignes et colonnes</button><span id="info"></span></div>
 <div id="message" role="alert" hidden></div>
 <div id="tableau" class="vue"></div><div id="graphe" class="vue" hidden></div><div id="detail" class="vue" hidden></div>
</section></main>
<script>
"use strict";
const $ = id => document.getElementById(id);
const el = (tag, props = {}, ...enfants) => {
  const e = Object.assign(document.createElement(tag), props);
  e.append(...enfants); return e;
};
const ZONES = [["filtres","Filtres"],["colonnes","Colonnes"],["valeurs","Valeurs"],["lignes","Lignes"]];
let source = null, infos = {}, etat = null, passe = [], donnees = null, glisse = null;
let vue = "tableau", mesureG = 0, cheminD = {}, numero = 0, recherche = "";
const copie = structuredClone;

async function api(chemin, corps) {
  const forme = corps instanceof FormData;
  const r = await fetch("/api/" + chemin, {method: "POST", body: forme ? corps : JSON.stringify(corps),
    headers: forme ? {} : {"Content-Type": "application/json"}});
  if (!r.ok) {
    let m = "Erreur du serveur (" + r.status + ").";
    try { m = (await r.json()).erreur || m; } catch {}
    throw new Error(m);
  }
  return chemin === "export" ? r.blob() : r.json();
}
const demande = plus => ({jeu: source.jeu, ...etat, ...plus});
const montrer = m => { $("message").textContent = m || ""; $("message").hidden = !m; };

async function charger(forme) {
  try {
    const s = await api("charger", forme);
    source = s; infos = Object.fromEntries(s.champs.map(c => [c.nom, c]));
    passe = []; recherche = ""; cheminD = {}; mesureG = 0;
    etat = {plan: copie(s.plan), tri: null, replis: [], sousTotaux: $("sous").checked, affichage: "Valeurs"};
    $("lf").hidden = $("le").hidden = !s.fichier;
    $("feuille").replaceChildren(...s.feuilles.map(f => new Option(f, f, false, f === s.feuille)));
    dessiner(); await rafraichir();
  } catch (e) { montrer(e.message); }
}
function recharger() {
  const f = new FormData();
  f.append("fichier", source.fichier); f.append("feuille", $("feuille").value); f.append("entete", $("entete").value);
  charger(f);
}
// Toute action passe par ici : elle est donc annulable
function modifier(fn) {
  const avant = copie(etat);
  fn(etat);
  if (JSON.stringify(avant) === JSON.stringify(etat)) return;
  if (JSON.stringify(avant.plan.lignes) !== JSON.stringify(etat.plan.lignes)) etat.replis = [];
  passe.push(avant); if (passe.length > 100) passe.shift();
  cheminD = {}; dessiner(); rafraichir();
}
async function rafraichir() {
  const n = ++numero;
  $("annuler").disabled = !passe.length;
  $("tableau").classList.add("attente");
  try {
    const d = await api("grille", demande());
    if (n !== numero) return;
    donnees = d; montrer("");
    $("affichage").value = d.affichage;
    [...$("affichage").options].forEach((o, i) => o.disabled = i > 0 && !d.pctPossible);
    const nf = x => x.toLocaleString("fr-FR");
    $("info").textContent = nf(d.nbSources) + " lignes sources sur " + nf(d.nbTotal) +
      (d.nbRangees > d.rangees.length ? " · " + nf(d.rangees.length) + " rangées affichées sur " + nf(d.nbRangees) + " (l'export contient tout)" : "");
  } catch (e) { if (n !== numero) return; donnees = null; $("info").textContent = ""; montrer(e.message); }
  $("tableau").classList.remove("attente");
  await afficher();
}
async function afficher() {
  document.querySelectorAll("[role=tab]").forEach(b => b.setAttribute("aria-selected", b.dataset.vue === vue));
  for (const v of ["tableau", "graphe", "detail"]) $(v).hidden = v !== vue;
  $(vue).replaceChildren();
  if (!donnees) return;
  if (vue === "tableau") tableau(); else if (vue === "graphe") graphe(); else await sources();
}

/* ---------- champs, zones, glisser-déposer ---------- */
function deposer(src, zone, index) {
  const champ = src.champ;
  modifier(e => {
    const p = e.plan, liste = p[zone];
    const nomDe = x => typeof x === "string" ? x : x.champ;
    let objet;
    if (zone === "valeurs") {
      if (src.zone === "valeurs") objet = p.valeurs[src.index];
      else {
        const pris = p.valeurs.filter(v => v.champ === champ).map(v => v.agg);
        const agg = infos[champ].aggs.find(a => !pris.includes(a));
        if (!agg) return;
        objet = {champ, agg};
      }
    } else if (zone === "filtres")
      objet = p.filtres.find(f => f.champ === champ) || {champ, sauf: true, valeurs: []};
    else objet = champ;
    if (src.zone) { p[src.zone].splice(src.index, 1); if (src.zone === zone && src.index < index) index--; }
    // Un champ est soit en lignes, soit en colonnes ; il peut aussi servir de filtre
    const exclusives = {filtres: ["filtres"], lignes: ["lignes", "colonnes"], colonnes: ["lignes", "colonnes"], valeurs: []}[zone];
    for (const z of exclusives) {
      const i = p[z].findIndex(x => nomDe(x) === champ);
      if (i >= 0) { p[z].splice(i, 1); if (z === zone && i < index) index--; }
    }
    liste.splice(index, 0, objet);
  });
  if (zone === "filtres" && src.zone !== "filtres") popFiltre(champ);
}
const retirer = (zone, i) => modifier(e => e.plan[zone].splice(i, 1));

function puce(champ, zone, index) {
  const p = el("span", {className: "puce" + (infos[champ].mesure ? " mes" : ""), draggable: true});
  p.dataset.champ = champ;
  p.append(el("span", {textContent: champ, className: "n"}));
  p.addEventListener("dragstart", e => {
    fermer(); glisse = {champ, zone, index};
    e.dataTransfer.setData("text/plain", champ); e.dataTransfer.effectAllowed = "move"; e.stopPropagation();
  });
  p.addEventListener("dragend", () => { glisse = null; nettoyer(); });
  return p;
}
const nettoyer = () => document.querySelectorAll(".cible,.avant").forEach(e => e.classList.remove("cible", "avant"));
function position(depot, e) {
  const puces = [...depot.querySelectorAll(".puce")];
  const i = puces.findIndex(p => { const r = p.getBoundingClientRect(); return e.clientY < r.bottom && e.clientX < r.left + r.width / 2; });
  return {puces, index: i < 0 ? puces.length : i};
}
function dessiner() {
  const liste = $("champs"), defil = liste.scrollTop;
  const q = el("input", {type: "search", placeholder: "Rechercher un champ", value: recherche});
  q.setAttribute("aria-label", "Rechercher un champ");
  liste.replaceChildren(q);
  for (const [titre, mes] of [["Dimensions", false], ["Mesures", true]]) {
    liste.append(el("h2", {textContent: titre}));
    for (const c of source.champs) if (c.mesure === mes) {
      const p = puce(c.nom), ajouter = () => { const z = mes ? "valeurs" : "lignes"; deposer({champ: c.nom}, z, etat.plan[z].length); };
      p.tabIndex = 0; p.title = "Glisser vers une zone, ou double-cliquer pour ajouter";
      p.addEventListener("dblclick", ajouter);
      p.addEventListener("keydown", e => { if (e.key === "Enter") ajouter(); });
      liste.append(p);
    }
  }
  const filtrer = () => { recherche = q.value; liste.querySelectorAll(".puce").forEach(p => p.hidden = !p.dataset.champ.toLowerCase().includes(q.value.toLowerCase())); };
  q.addEventListener("input", filtrer); filtrer(); liste.scrollTop = defil;

  $("zones").replaceChildren(...ZONES.map(([cle, titre]) => {
    const d = el("div", {className: "depot"}), z = el("div", {className: "zone"}, el("b", {textContent: titre}), d);
    z.dataset.zone = cle;
    etat.plan[cle].forEach((v, i) => {
      const champ = typeof v === "string" ? v : v.champ, p = puce(champ, cle, i);
      if (cle === "valeurs") {
        const s = el("select", {}, ...infos[champ].aggs.map(a => new Option(a, a, false, a === v.agg)));
        s.setAttribute("aria-label", "Agrégation de " + champ);
        s.addEventListener("change", () => modifier(e => {
          if (e.plan.valeurs.some((w, j) => j !== i && w.champ === champ && w.agg === s.value)) e.plan.valeurs.splice(i, 1);
          else e.plan.valeurs[i].agg = s.value;
        }));
        p.prepend(s);
      }
      if (cle === "filtres") {
        const actif = !v.sauf || v.valeurs.length || v.de || v.a;
        const b = el("button", {textContent: actif ? (v.valeurs.length ? (v.sauf ? "sauf " : "= ") + (v.valeurs.length > 1 ? v.valeurs.length + " valeurs" : v.valeurs[0]) : v.sauf ? "période" : "aucune") + " ▾" : "tout ▾"});
        b.setAttribute("aria-label", "Choisir les valeurs de " + champ);
        b.addEventListener("click", () => popFiltre(champ)); p.append(b);
      }
      const x = el("button", {textContent: "✕"}); x.setAttribute("aria-label", "Retirer " + champ);
      x.addEventListener("click", () => retirer(cle, i)); p.append(x); d.append(p);
    });
    if (!etat.plan[cle].length) d.append(el("span", {className: "vide", textContent: "Déposez un champ ici"}));
    z.addEventListener("dragover", e => {
      if (!glisse) return;
      e.preventDefault(); nettoyer(); z.classList.add("cible");
      const {puces, index} = position(d, e); if (puces[index]) puces[index].classList.add("avant");
    });
    z.addEventListener("dragleave", e => { if (!z.contains(e.relatedTarget)) nettoyer(); });
    z.addEventListener("drop", e => {
      e.preventDefault(); if (!glisse) return;
      const s = glisse; glisse = null; nettoyer(); deposer(s, cle, position(d, e).index);
    });
    return z;
  }));
}
$("champs").addEventListener("dragover", e => { if (glisse && glisse.zone) e.preventDefault(); });
$("champs").addEventListener("drop", e => { e.preventDefault(); if (glisse && glisse.zone) { const g = glisse; glisse = null; retirer(g.zone, g.index); } });

/* ---------- fenêtres : filtre et menu ---------- */
let pop = null;
const fermer = () => { if (pop) { pop.remove(); pop = null; } };
function ouvrirPop(ancre, titre) {
  fermer(); pop = el("div", {className: "pop"}, el("h3", {textContent: titre})); pop.setAttribute("role", "dialog");
  document.body.append(pop); const r = ancre.getBoundingClientRect();
  pop.placer = () => {
    pop.style.left = Math.max(6, Math.min(r.left, innerWidth - pop.offsetWidth - 8)) + "px";
    pop.style.top = Math.max(6, Math.min(r.bottom + 4, innerHeight - pop.offsetHeight - 8)) + "px";
  };
  pop.placer(); return pop;
}
document.addEventListener("mousedown", e => { if (pop && !pop.contains(e.target)) fermer(); });
document.addEventListener("keydown", e => {
  if (e.key === "Escape") fermer();
  if ((e.ctrlKey || e.metaKey) && e.key === "z" && !/INPUT|SELECT/.test(e.target.tagName)) { e.preventDefault(); annuler(); }
});
async function popFiltre(champ) {
  const ancre = document.querySelector(`.zone[data-zone=filtres] .puce[data-champ="${CSS.escape(champ)}"]`);
  if (!ancre) return;
  const f = copie(etat.plan.filtres.find(x => x.champ === champ)), p = ouvrirPop(ancre, champ);
  const de = el("input", {type: "date", value: f.de || ""}), a = el("input", {type: "date", value: f.a || ""});
  de.setAttribute("aria-label", "Du"); a.setAttribute("aria-label", "Au");
  if (infos[champ].date) p.append(el("div", {className: "rang"}, de, a));
  const q = el("input", {type: "search", placeholder: "Rechercher une valeur"}), liste = el("div", {className: "liste"});
  const bouton = (t, fn) => { const b = el("button", {textContent: t}); b.addEventListener("click", fn); return b; };
  let choix = new Set(f.valeurs), sauf = f.sauf, tour = 0;
  const lister = async () => {
    const n = ++tour;
    try {
      const r = await api("valeurs", {jeu: source.jeu, champ, q: q.value});
      if (n !== tour) return;
      liste.replaceChildren(...r.valeurs.map(v => {
        const c = el("input", {type: "checkbox", checked: sauf !== choix.has(v)});
        c.addEventListener("change", () => choix.has(v) ? choix.delete(v) : choix.add(v));
        return el("label", {}, c, el("span", {textContent: v}));
      }));
      if (r.nb > r.valeurs.length) liste.append(el("p", {className: "vide", textContent: r.valeurs.length + " valeurs sur " + r.nb + " : affinez la recherche."}));
      if (pop === p) p.placer();
    } catch (e) { liste.textContent = e.message; }
  };
  q.addEventListener("input", lister);
  p.append(q, el("div", {className: "rang"}, bouton("Tout cocher", () => { choix = new Set(); sauf = true; lister(); }),
    bouton("Tout décocher", () => { choix = new Set(); sauf = false; lister(); })), liste,
    bouton("Appliquer", () => { fermer(); modifier(e => Object.assign(e.plan.filtres.find(x => x.champ === champ), {sauf, valeurs: [...choix], de: de.value, a: a.value})); }));
  await lister();
}
function fixer(plan, champ, valeur) {
  const f = plan.filtres.find(x => x.champ === champ);
  if (f) Object.assign(f, {sauf: false, valeurs: [valeur]}); else plan.filtres.push({champ, sauf: false, valeurs: [valeur]});
}
// Menu d'un libellé de ligne ou de colonne
function menu(ancre, axe, chemin) {
  const champs = donnees[axe], dernier = chemin.length - 1, valeur = chemin[dernier], champ = champs[dernier];
  const p = ouvrirPop(ancre, champ + " : " + valeur);
  const libres = source.champs.filter(c => !c.mesure && !donnees.lignes.includes(c.nom) && !donnees.colonnes.includes(c.nom));
  if (libres.length) {
    const s = el("select", {}, new Option("Descendre selon…", ""), ...libres.map(c => new Option(c.nom, c.nom)));
    s.setAttribute("aria-label", "Descendre selon");
    s.addEventListener("change", () => { fermer(); modifier(e => { chemin.forEach((v, i) => fixer(e.plan, champs[i], v)); e.plan[axe] = [s.value]; }); });
    p.append(s);
  }
  const b = (t, fn) => { const x = el("button", {textContent: t}); x.addEventListener("click", () => { fermer(); fn(); }); p.append(x); };
  b("Ne garder que « " + valeur + " »", () => modifier(e => chemin.forEach((v, i) => fixer(e.plan, champs[i], v))));
  b("Exclure « " + valeur + " »", () => modifier(e => {
    const f = e.plan.filtres.find(x => x.champ === champ);
    if (!f) e.plan.filtres.push({champ, sauf: true, valeurs: [valeur]});
    else if (f.sauf) f.valeurs.push(valeur); else f.valeurs = f.valeurs.filter(v => v !== valeur);
  }));
  b("Voir les lignes sources", () => voir(axe === "lignes" ? chemin : [], axe === "colonnes" ? chemin : []));
  p.placer();
}
const voir = (cheminL, cheminC) => { cheminD = {cheminL, cheminC}; vue = "detail"; afficher(); };

/* ---------- tableau imbriqué ---------- */
const nombre = (v, f) => v === null ? "" : v.toLocaleString("fr-FR", {minimumFractionDigits: f.decimales, maximumFractionDigits: f.decimales}) + (donnees.affichage !== "Valeurs" ? " %" : "");
function tableau() {
  const d = donnees, n = Math.max(d.lignes.length, 1), tete = el("thead"), corps = el("tbody");
  const champTh = (nom, axe) => puce(nom, axe, etat.plan[axe].indexOf(nom));
  if (d.colonnes.length) tete.append(el("tr", {},
    el("th", {className: "axe", colSpan: n, textContent: d.valeurs.length === 1 ? d.valeurs[0] : ""}),
    el("th", {className: "champsc", colSpan: d.feuilles.length}, ...d.colonnes.flatMap(c => [champTh(c, "colonnes"), " "]))));
  d.niveaux.forEach((niveau, r) => {
    const tr = el("tr");
    if (!r) (d.lignes.length ? d.lignes : [null]).forEach((c, j) => {
      const th = el("th", {className: "axe nom", rowSpan: d.niveaux.length}); th.dataset.col = j; if (c) th.append(champTh(c, "lignes")); tr.append(th);
    });
    for (const x of niveau) {
      const th = el("th", {colSpan: x.larg, rowSpan: x.haut, scope: x.larg > 1 ? "colgroup" : "col"});
      if (x.chemin.length && !(d.valeurs.length > 1 && x.feuille !== null)) {
        const b = el("button", {className: "lib", textContent: x.t}); b.addEventListener("click", () => menu(b, "colonnes", x.chemin)); th.append(b);
      } else th.append(x.t);
      if (x.feuille !== null && d.lignes.length) {
        const cle = d.feuilles[x.feuille].cle, actif = etat.tri && JSON.stringify(etat.tri.cle) === JSON.stringify(cle);
        const b = el("button", {className: "tri" + (actif ? " actif" : ""), textContent: actif ? (etat.tri.desc ? "▼" : "▲") : "⇅", title: "Trier"});
        b.setAttribute("aria-label", "Trier par " + cle.slice(1).join(" "));
        b.addEventListener("click", () => modifier(e => { e.tri = !actif ? {cle, desc: true} : e.tri.desc ? {cle, desc: false} : null; }));
        th.append(b);
      }
      tr.append(th);
    }
    tete.append(tr);
  });
  const nombres = (tr, r, chemin) => r.forEach((v, i) => {
    const f = d.feuilles[i], td = el("td", {textContent: nombre(v, f), className: f.total ? "col-t" : "", title: "Voir les lignes sources"});
    td.addEventListener("click", () => voir(chemin, f.chemin)); tr.append(td);
  });
  for (const r of d.rangees) {
    const tr = el("tr", {className: r.genre});
    for (const c of r.cellules) {
      const th = el("th", {rowSpan: c.haut, colSpan: c.larg, scope: c.haut > 1 ? "rowgroup" : "row"}), s = el("span");
      th.dataset.col = c.col;
      if (r.genre === "sous" && c === r.cellules.at(-1)) { th.className = "st"; s.textContent = c.t; }
      else {
        if (c.groupe) {
          const b = el("button", {className: "pli", textContent: c.replie ? "+" : "−"});
          b.setAttribute("aria-label", (c.replie ? "Déplier " : "Replier ") + c.t);
          b.addEventListener("click", () => modifier(e => {
            const k = JSON.stringify(c.chemin), i = e.replis.findIndex(x => JSON.stringify(x) === k);
            if (i >= 0) e.replis.splice(i, 1); else e.replis.push(c.chemin);
          }));
          s.append(b);
        }
        if (c.chemin.length) { const b = el("button", {className: "lib", textContent: c.t}); b.addEventListener("click", () => menu(b, "lignes", c.chemin)); s.append(b); }
        else s.append(c.t);
      }
      th.append(s); tr.append(th);
    }
    nombres(tr, r.v, r.chemin); corps.append(tr);
  }
  if (d.total) {
    const th = el("th", {colSpan: n, textContent: "Total", scope: "row"}); th.dataset.col = 0;
    const tr = el("tr", {className: "total"}, th); nombres(tr, d.total, []); corps.append(tr);
  }
  const t = el("table", {}, tete, corps); $("tableau").append(t);
  // Libellés figés à gauche et sous l'en-tête pendant le défilement
  const gauche = [...t.querySelectorAll("th.nom")].map(x => x.offsetLeft);
  t.querySelectorAll("th[data-col]").forEach(x => x.style.left = gauche[x.dataset.col] + "px");
  t.querySelectorAll("th.axe:not(.nom)").forEach(x => x.style.left = "0px");
  t.style.setProperty("--haut", tete.offsetHeight + 5 + "px");
}

/* ---------- graphique ---------- */
function graphe() {
  const d = donnees, z = $("graphe"), notes = [];
  if (mesureG >= d.valeurs.length) mesureG = 0;
  if (d.valeurs.length > 1) {   // une mesure à la fois : jamais deux échelles
    const s = el("select", {}, ...d.valeurs.map((v, i) => new Option(v, i, false, i === mesureG)));
    s.setAttribute("aria-label", "Mesure du graphique");
    s.addEventListener("change", () => { mesureG = +s.value; afficher(); }); z.append(s);
  } else z.append(el("b", {textContent: d.valeurs[0]}));
  let rangs = d.rangees.filter(r => r.genre !== "sous");
  let series = d.feuilles.map((f, i) => ({f, i})).filter(x => x.f.mesure === d.valeurs[mesureG] && (!d.colonnes.length || !x.f.total));
  const poids = i => rangs.reduce((s, r) => s + Math.abs(r.v[i] || 0), 0);
  if (series.length > 8) {
    const g = new Set([...series].sort((a, b) => poids(b.i) - poids(a.i)).slice(0, 8).map(x => x.i));
    notes.push("8 plus grandes séries sur " + series.length); series = series.filter(x => g.has(x.i));
  }
  const max1 = r => Math.max(...series.map(s => Math.abs(r.v[s.i] || 0)));
  if (!d.temporel && rangs.length > 30) {
    const g = new Set([...rangs].sort((a, b) => max1(b) - max1(a)).slice(0, 30)); notes.push("30 plus grandes lignes sur " + rangs.length); rangs = rangs.filter(r => g.has(r));
  }
  if (series.length > 1) z.append(el("div", {className: "leg"}, ...series.map((s, k) => {
    const i = el("i"); i.style.background = `var(--s${k})`; return el("span", {}, i, s.f.chemin.join(" › ")); })));
  if (notes.length) z.append(el("p", {className: "vide", textContent: "Affichage limité : " + notes.join(" ; ") + "."}));
  const vals = rangs.flatMap(r => series.map(s => r.v[s.i])).filter(v => v !== null);
  let bas = Math.min(0, ...vals), haut = Math.max(0, ...vals); if (bas === haut) haut = 1;
  const brut = (haut - bas) / 5, p10 = 10 ** Math.floor(Math.log10(brut)), pas = [1, 2, 5, 10].map(k => k * p10).find(k => k >= brut);
  bas = Math.floor(bas / pas) * pas; haut = Math.ceil(haut / pas) * pas;
  const L = Math.max(560, z.clientWidth - 30), svg = (t, a, txt) => { const e = document.createElementNS("http://www.w3.org/2000/svg", t); for (const k in a) e.setAttribute(k, a[k]); if (txt !== undefined) e.textContent = txt; return e; };
  const court = v => v.toLocaleString("fr-FR", {notation: "compact", maximumFractionDigits: 2});
  const nomL = r => r.chemin.join(" › ") || "Total";
  const bulle = (r, s) => svg("title", {}, nomL(r) + (s.f.chemin.length ? " · " + s.f.chemin.join(" › ") : "") + " : " + nombre(r.v[s.i], s.f));
  let g;
  if (d.temporel) {
    const H = 380, mg = 70, mb = 60, x = i => mg + (L - mg - 20) * (i + .5) / rangs.length, y = v => 10 + (H - mb - 10) * (haut - v) / (haut - bas);
    g = svg("svg", {width: L, height: H, role: "img", "aria-label": d.valeurs[mesureG]});
    for (let v = bas; v <= haut + pas / 2; v += pas) g.append(svg("line", {class: "g", x1: mg, x2: L - 20, y1: y(v), y2: y(v)}), svg("text", {x: mg - 8, y: y(v) + 4, "text-anchor": "end"}, court(v)));
    const saut = Math.ceil(rangs.length * 62 / (L - mg));
    rangs.forEach((r, i) => { if (i % saut === 0) g.append(svg("text", {x: x(i), y: H - mb + 20, "text-anchor": "middle"}, nomL(r))); });
    series.forEach((s, k) => {
      let chemin = "", leve = true;
      rangs.forEach((r, i) => { if (r.v[s.i] === null) { leve = true; return; } chemin += (leve ? "M" : "L") + x(i) + " " + y(r.v[s.i]); leve = false; });
      g.append(svg("path", {d: chemin, fill: "none", "stroke-width": 2, style: `stroke:var(--s${k})`}));
      rangs.forEach((r, i) => { if (r.v[s.i] === null) return; const c = svg("circle", {cx: x(i), cy: y(r.v[s.i]), r: 4, "stroke-width": 2, style: `fill:var(--s${k});stroke:var(--fond)`}), zone = svg("circle", {cx: x(i), cy: y(r.v[s.i]), r: 12, fill: "transparent"}); zone.append(bulle(r, s)); g.append(c, zone); });
    });
  } else {
    const e = series.length > 1 ? 14 : 20, pasL = series.length * e + 12, H = rangs.length * pasL + 30;
    const mg = Math.min(260, 20 + 7 * Math.max(...rangs.map(r => nomL(r).length))), x = v => mg + (L - mg - 90) * (v - bas) / (haut - bas);
    g = svg("svg", {width: L, height: H, role: "img", "aria-label": d.valeurs[mesureG]});
    for (let v = bas; v <= haut + pas / 2; v += pas) g.append(svg("line", {class: "g", x1: x(v), x2: x(v), y1: 0, y2: H - 24}), svg("text", {x: x(v), y: H - 8, "text-anchor": "middle"}, court(v)));
    rangs.forEach((r, i) => {
      const nom = nomL(r), t = svg("text", {x: mg - 8, y: i * pasL + (pasL - 12) / 2 + 10, "text-anchor": "end"}, nom.length > 34 ? nom.slice(0, 33) + "…" : nom); t.append(svg("title", {}, nom)); g.append(t);
      series.forEach((s, k) => {
        const v = r.v[s.i]; if (v === null) return;
        const b = svg("rect", {x: Math.min(x(0), x(v)), y: i * pasL + 6 + k * e, width: Math.max(1, Math.abs(x(v) - x(0))), height: e - 2, rx: 2, style: `fill:var(--s${k})`}); b.append(bulle(r, s)); g.append(b);
        if (series.length === 1) g.append(svg("text", {x: Math.max(x(0), x(v)) + 6, y: i * pasL + 6 + e / 2 + 3}, nombre(v, s.f)));
      });
    });
  }
  z.append(g);
}
async function sources() {
  const z = $("detail"), d = donnees, moi = cheminD;
  try {
    const r = await api("detail", demande(cheminD));
    if (vue !== "detail" || moi !== cheminD) return;
    const ou = [...(cheminD.cheminL || []).map((v, i) => d.lignes[i] + " = " + v), ...(cheminD.cheminC || []).map((v, i) => d.colonnes[i] + " = " + v)].join(" · ");
    z.replaceChildren(el("p", {textContent: r.nb.toLocaleString("fr-FR") + " lignes" + (ou ? " pour " + ou : "") + (r.nb > r.lignes.length ? " (" + r.lignes.length + " premières affichées)" : "")}),
      el("table", {}, el("thead", {}, el("tr", {}, ...r.colonnes.map(c => el("th", {textContent: c})))),
        el("tbody", {}, ...r.lignes.map(l => el("tr", {}, ...l.map(v => el("td", {textContent: v})))))));
  } catch (e) { montrer(e.message); }
}

/* ---------- commandes ---------- */
function annuler() { if (!passe.length) return; etat = passe.pop(); $("sous").checked = etat.sousTotaux; cheminD = {}; dessiner(); rafraichir(); }
$("annuler").onclick = annuler;
$("reinit").onclick = () => { $("sous").checked = false; modifier(e => Object.assign(e, {plan: copie(source.plan), tri: null, replis: [], sousTotaux: false, affichage: "Valeurs"})); };
$("ouvrir").onclick = () => $("fichier").click();
$("fichier").onchange = () => { const f = $("fichier").files[0]; if (!f) return; const d = new FormData(); d.append("contenu", f); $("entete").value = 1; $("nom").textContent = f.name; $("fichier").value = ""; charger(d); };
$("feuille").onchange = $("entete").onchange = recharger;
$("affichage").onchange = () => modifier(e => e.affichage = $("affichage").value);
$("sous").onchange = () => modifier(e => e.sousTotaux = $("sous").checked);
$("permuter").onclick = () => modifier(e => { [e.plan.lignes, e.plan.colonnes] = [e.plan.colonnes, e.plan.lignes]; });
document.querySelectorAll("[role=tab]").forEach(b => b.onclick = () => { vue = b.dataset.vue; cheminD = {}; afficher(); });
$("exporter").onclick = async () => {
  try {
    const u = URL.createObjectURL(await api("export", demande())), a = el("a", {href: u, download: "analyse_olap.xlsx"});
    a.click(); setTimeout(() => URL.revokeObjectURL(u), 5000);
  } catch (e) { montrer(e.message); }
};
addEventListener("resize", () => { if (vue === "graphe" && donnees) afficher(); });
charger(new FormData());
</script></body></html>
"""


def main():
    options = argparse.ArgumentParser(description="Analyse OLAP d'un fichier Excel")
    options.add_argument("--port", type=int, default=8050)
    options.add_argument("--sans-navigateur", action="store_true",
                         help="ne pas ouvrir le navigateur au démarrage")
    options = options.parse_args()
    adresse = f"http://127.0.0.1:{options.port}"
    print(f"Application disponible sur {adresse} (Ctrl+C pour arrêter)")
    if not options.sans_navigateur:
        threading.Timer(1, webbrowser.open, [adresse]).start()
    app.run(host="127.0.0.1", port=options.port, threaded=True)


if __name__ == "__main__":
    main()
